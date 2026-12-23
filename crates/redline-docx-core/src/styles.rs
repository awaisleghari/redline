use crate::package::{resolve_target, DocxPackage};
use crate::xml_tree::{insert_rpr_child, XmlElement, XmlNode};
use std::collections::{HashMap, HashSet};

pub const FMT_BOLD: u16 = 1;
pub const FMT_ITALIC: u16 = 2;
pub const FMT_UNDERLINE: u16 = 4;
pub const FMT_CAPS: u16 = 8;
pub const FMT_SMALL_CAPS: u16 = 16;
pub const FMT_HIDDEN: u16 = 32;
pub const FMT_STRIKE: u16 = 64;
pub const FMT_DSTRIKE: u16 = 128;

#[derive(Debug, Clone, Default, PartialEq, Eq)]
struct Stated {
    mask: u16,
    value: u16,
    has_color: bool,
    color: Option<String>,
    has_u_val: bool,
    u_val: Option<String>,
    has_sz: bool,
    sz: Option<String>,
    has_highlight: bool,
    highlight: Option<String>,
    has_fonts: bool,
    fonts_sig: Option<String>,
}

fn is_on(el: &XmlElement) -> bool {
    let val = el.get_w_attr("val");
    if el.local() == "u" {
        return val != Some("none");
    }
    match val {
        None => true,
        Some(v) => !matches!(v.to_ascii_lowercase().as_str(), "0" | "false" | "off"),
    }
}

fn parse_stated(rpr: Option<&XmlElement>) -> Stated {
    let mut s = Stated::default();
    let Some(rpr) = rpr else { return s };
    for prop in rpr.child_elements() {
        let local = prop.local();
        let bit = match local {
            "b" => FMT_BOLD,
            "i" => FMT_ITALIC,
            "u" => {
                s.has_u_val = true;
                s.u_val = prop.get_w_attr("val").map(String::from);
                FMT_UNDERLINE
            }
            "caps" => FMT_CAPS,
            "smallCaps" => FMT_SMALL_CAPS,
            "vanish" => FMT_HIDDEN,
            "strike" => FMT_STRIKE,
            "dstrike" => FMT_DSTRIKE,
            "color" => {
                s.has_color = true;
                let themed = prop.get_w_attr("themeColor").is_some();
                s.color = if themed {
                    None
                } else {
                    prop.get_w_attr("val").map(|v| v.to_ascii_uppercase())
                };
                0
            }
            "sz" => {
                s.has_sz = true;
                s.sz = prop.get_w_attr("val").map(String::from);
                0
            }
            "highlight" => {
                s.has_highlight = true;
                s.highlight = prop.get_w_attr("val").map(String::from);
                0
            }
            "rFonts" => {
                s.has_fonts = true;
                s.fonts_sig = prop.get_w_attr("ascii").map(String::from);
                0
            }
            _ => 0,
        };
        if bit != 0 {
            s.mask |= bit;
            if is_on(prop) {
                s.value |= bit;
            } else {
                s.value &= !bit;
            }
        }
    }
    s
}

#[derive(Debug, Clone)]
struct StyleEntry {
    based_on: Option<String>,
    stated: Stated,
    num_id: Option<String>,
    ilvl: Option<String>,
}

#[derive(Debug, Clone, Default)]
pub struct StyleSheet {
    styles: HashMap<String, StyleEntry>,
    defaults: Stated,
    default_para_style: Option<String>,
}

impl StyleSheet {
    pub fn from_package(pkg: &DocxPackage, main_part: &str) -> Self {
        let mut sheet = Self::default();
        let Some(rel) = pkg.relationships_of_type(main_part, "styles").into_iter().next() else {
            return sheet;
        };
        let styles_part = resolve_target(main_part, &rel.target);
        let Ok(doc) = pkg.parse_xml(&styles_part) else {
            return sheet;
        };
        for node in doc.root.child_elements() {
            match node.local() {
                "docDefaults" => {
                    let rpr = node
                        .first_child("rPrDefault")
                        .and_then(|d| d.first_child("rPr"));
                    sheet.defaults = parse_stated(rpr);
                }
                "style" => {
                    let id = node.get_w_attr("styleId").unwrap_or("").to_string();
                    let sty_type = node.get_w_attr("type").unwrap_or("paragraph");
                    let based_on = node
                        .first_child("basedOn")
                        .and_then(|b| b.get_w_attr("val"))
                        .map(String::from);
                    let rpr = node.first_child("rPr");
                    let num_pr = node.first_child("pPr").and_then(|p| p.first_child("numPr"));
                    let num_id = num_pr
                        .and_then(|n| n.first_child("numId"))
                        .and_then(|e| e.get_w_attr("val"))
                        .map(String::from);
                    let ilvl = num_pr
                        .and_then(|n| n.first_child("ilvl"))
                        .and_then(|e| e.get_w_attr("val"))
                        .map(String::from);
                    if sty_type == "paragraph" {
                        if let Some(def) = node.get_w_attr("default") {
                            if !matches!(def.to_ascii_lowercase().as_str(), "0" | "false" | "off") {
                                sheet.default_para_style = Some(id.clone());
                            }
                        }
                    }
                    sheet.styles.insert(
                        id,
                        StyleEntry {
                            based_on,
                            stated: parse_stated(rpr),
                            num_id,
                            ilvl,
                        },
                    );
                }
                _ => {}
            }
        }
        sheet
    }

    fn chain(&self, start: Option<&str>) -> Vec<&StyleEntry> {
        let mut out = Vec::new();
        let mut seen = HashSet::new();
        let mut cur = start;
        while let Some(id) = cur {
            if !seen.insert(id) {
                break;
            }
            if let Some(entry) = self.styles.get(id) {
                out.push(entry);
                cur = entry.based_on.as_deref();
            } else {
                break;
            }
        }
        out
    }

    /// Resolve effective character format bitmask (`FMT_*`) matching Checker's `Styles.formatOf`.
    pub fn format_bits(&self, rpr: Option<&XmlElement>, para_style: Option<&str>) -> u16 {
        let char_style = rpr
            .and_then(|r| r.first_child("rStyle"))
            .and_then(|e| e.get_w_attr("val"));
        let mut decided = 0u16;
        let mut bits = 0u16;
        let direct = parse_stated(rpr);
        let mut apply = |s: &Stated| {
            let fresh = s.mask & !decided;
            bits |= s.value & fresh;
            decided |= s.mask;
        };
        apply(&direct);
        for st in self.chain(char_style) {
            apply(&st.stated);
        }
        for st in self.chain(para_style.or(self.default_para_style.as_deref())) {
            apply(&st.stated);
        }
        apply(&self.defaults);
        bits
    }

    pub fn effective_num_pr(&self, ppr: Option<&XmlElement>) -> Option<(String, String)> {
        if let Some(num_pr) = ppr.and_then(|p| p.first_child("numPr")) {
            let nid = num_pr
                .first_child("numId")
                .and_then(|e| e.get_w_attr("val"))?
                .to_string();
            let ilvl = num_pr
                .first_child("ilvl")
                .and_then(|e| e.get_w_attr("val"))
                .unwrap_or("0")
                .to_string();
            return Some((nid, ilvl));
        }
        let pstyle = ppr
            .and_then(|p| p.first_child("pStyle"))
            .and_then(|e| e.get_w_attr("val"));
        for st in self.chain(pstyle.or(self.default_para_style.as_deref())) {
            if let Some(nid) = &st.num_id {
                return Some((nid.clone(), st.ilvl.clone().unwrap_or_else(|| "0".to_string())));
            }
        }
        None
    }
}

/// All toggle formatting elements tracked for Reject-All accuracy and style-collision overrides.
const TOGGLE_PROPS: &[(u16, &str)] = &[
    (FMT_BOLD, "b"),
    (FMT_ITALIC, "i"),
    (FMT_UNDERLINE, "u"),
    (FMT_CAPS, "caps"),
    (FMT_SMALL_CAPS, "smallCaps"),
    (FMT_HIDDEN, "vanish"),
    (FMT_STRIKE, "strike"),
    (FMT_DSTRIKE, "dstrike"),
];

/// Ensure `rpr` explicitly matches `desired_bits` when rendered under `target_styles` and
/// `target_para_style` (materializing explicit `val="0"` / `val="none"` when the target
/// style would otherwise turn a property on).
pub fn materialize_format_overrides(
    prefix: &str,
    base_rpr: Option<&XmlElement>,
    desired_bits: u16,
    target_styles: &StyleSheet,
    target_para_style: Option<&str>,
) -> Option<XmlElement> {
    let mut rpr = base_rpr
        .cloned()
        .unwrap_or_else(|| XmlElement::w(prefix, "rPr"));
    let current_bits = target_styles.format_bits(Some(&rpr), target_para_style);
    let diff = current_bits ^ desired_bits;
    if diff != 0 {
        for &(bit, name) in TOGGLE_PROPS {
            if diff & bit == 0 {
                continue;
            }
            let want_on = (desired_bits & bit) != 0;
            rpr.remove_child_elements(|c| c.local() == name);
            let mut prop = XmlElement::w(prefix, name);
            if name == "u" {
                prop.set_attr(format!("{prefix}:val"), if want_on { "single" } else { "none" });
            } else if !want_on {
                prop.set_attr(format!("{prefix}:val"), "0");
            }
            insert_rpr_child(&mut rpr, prop);
        }
    }
    if rpr.children.is_empty() {
        None
    } else {
        Some(rpr)
    }
}

/// Build an `rPr` snapshot representing `orig_rpr` + explicit toggle bits from `orig_bits`
/// suitable for embedding inside `<w:rPrChange w:id="..." w:author="..." w:date="..."><w:rPr>...</w:rPr></w:rPrChange>`.
pub fn build_old_rpr_snapshot(
    prefix: &str,
    orig_rpr: Option<&XmlElement>,
    orig_bits: u16,
    mod_bits: u16,
) -> XmlElement {
    let mut snap = orig_rpr
        .cloned()
        .unwrap_or_else(|| XmlElement::w(prefix, "rPr"));
    // Never nest rPrChange inside rPrChange/rPr.
    snap.remove_child_elements(|c| c.local() == "rPrChange");
    let diff = orig_bits ^ mod_bits;
    for &(bit, name) in TOGGLE_PROPS {
        if diff & bit != 0 && snap.first_child(name).is_none() {
            let want_on = (orig_bits & bit) != 0;
            let mut prop = XmlElement::w(prefix, name);
            if name == "u" {
                prop.set_attr(format!("{prefix}:val"), if want_on { "single" } else { "none" });
            } else if !want_on {
                prop.set_attr(format!("{prefix}:val"), "0");
            }
            insert_rpr_child(&mut snap, prop);
        }
    }
    snap
}

/// Strip `rPr`, `sectPr`, `pPrChange`, and `rPrChange` from a `w:pPr` clone for comparison
/// or `w:pPrChange/w:pPr` snapshot.
pub fn layout_ppr_snapshot(prefix: &str, ppr: Option<&XmlElement>) -> XmlElement {
    let mut snap = XmlElement::w(prefix, "pPr");
    if let Some(src) = ppr {
        for n in &src.children {
            if let XmlNode::Element(el) = n {
                if matches!(el.local(), "rPr" | "sectPr" | "pPrChange") {
                    continue;
                }
                snap.children.push(XmlNode::Element(el.clone()));
            }
        }
    }
    snap
}

pub fn ppr_layout_equal(a: Option<&XmlElement>, b: Option<&XmlElement>) -> bool {
    let sa = layout_ppr_snapshot("w", a);
    let sb = layout_ppr_snapshot("w", b);
    sa.children == sb.children
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml_tree::XmlDoc;

    #[test]
    fn resolves_style_inheritance_and_overrides_on_collision() {
        let orig_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:style w:type="paragraph" w:styleId="Clause"><w:rPr><w:b/></w:rPr></w:style>
        </w:styles>"#;
        let mod_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:style w:type="paragraph" w:styleId="Clause"><w:rPr><w:i/></w:rPr></w:style>
        </w:styles>"#;
        let mut orig_sheet = StyleSheet::default();
        let mut mod_sheet = StyleSheet::default();
        for (doc, sheet) in [
            (XmlDoc::parse(orig_xml).unwrap(), &mut orig_sheet),
            (XmlDoc::parse(mod_xml).unwrap(), &mut mod_sheet),
        ] {
            for st in doc.root.child_elements() {
                sheet.styles.insert(
                    st.get_w_attr("styleId").unwrap().to_string(),
                    StyleEntry {
                        based_on: None,
                        stated: parse_stated(st.first_child("rPr")),
                        num_id: None,
                        ilvl: None,
                    },
                );
            }
        }

        let orig_bits = orig_sheet.format_bits(None, Some("Clause"));
        assert_eq!(orig_bits, FMT_BOLD);
        let mod_bits = mod_sheet.format_bits(None, Some("Clause"));
        assert_eq!(mod_bits, FMT_ITALIC);

        let fixed = materialize_format_overrides("w", None, orig_bits, &mod_sheet, Some("Clause")).unwrap();
        assert_eq!(mod_sheet.format_bits(Some(&fixed), Some("Clause")), FMT_BOLD);
    }
}
