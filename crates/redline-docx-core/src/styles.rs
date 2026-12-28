use crate::package::{resolve_target, DocxPackage};
use crate::xml_tree::{carry_over_namespaces, element_ns_map, insert_rpr_child, remap_conflicting_prefixes, XmlDoc, XmlElement, XmlNode, W_NS};
use std::collections::{BTreeMap, BTreeSet};

pub const FMT_BOLD: u16 = 1;
pub const FMT_ITALIC: u16 = 2;
pub const FMT_UNDERLINE: u16 = 4;
pub const FMT_CAPS: u16 = 8;
pub const FMT_SMALL_CAPS: u16 = 16;
pub const FMT_HIDDEN: u16 = 32;
pub const FMT_STRIKE: u16 = 64;
pub const FMT_DSTRIKE: u16 = 128;

pub const XFMT_OUTLINE: u16 = 1;
pub const XFMT_SHADOW: u16 = 2;
pub const XFMT_EMBOSS: u16 = 4;
pub const XFMT_IMPRINT: u16 = 8;

/// Normalized canonical representation of an XML element's attributes (sorted, ignoring `w:rsid*`).
fn canonical_attrs(el: &XmlElement) -> Vec<(String, String)> {
    let mut attrs: Vec<(String, String)> = el
        .attrs
        .iter()
        .filter(|(k, _)| {
            let l = crate::xml_tree::local_name(k);
            !l.starts_with("rsid")
        })
        .map(|(k, v)| (crate::xml_tree::local_name(k).to_string(), v.clone()))
        .collect();
    attrs.sort();
    attrs
}

fn canonical_prop_sig(el: &XmlElement) -> String {
    let attrs = canonical_attrs(el);
    attrs
        .into_iter()
        .map(|(k, v)| format!("{k}={v}"))
        .collect::<Vec<_>>()
        .join(";")
}

/// Complete effective character formatting resolved across direct `rPr` -> `rStyle` -> `pStyle` -> `docDefaults`.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct EffectiveRunFormat {
    pub bits: u16,
    pub extra_bits: u16,
    pub u_val: Option<String>,
    pub color: Option<String>,
    pub highlight: Option<String>,
    pub sz: Option<String>,
    pub sz_cs: Option<String>,
    pub r_fonts: Option<String>,
    pub vert_align: Option<String>,
    pub shd: Option<String>,
    pub spacing: Option<String>,
    pub position: Option<String>,
    pub bdr: Option<String>,
    pub em: Option<String>,
    pub effect: Option<String>,
}

fn has_complex_script_char(text: &str) -> bool {
    text.chars().any(|c| {
        matches!(
            c as u32,
            0x0590..=0x08FF // Hebrew, Arabic, Syriac, Thaana, NKo, etc.
                | 0x0900..=0x109F // Indic, Thai, Lao, Tibetan, Myanmar
                | 0x1780..=0x17FF // Khmer
                | 0xFB1D..=0xFDFF // Hebrew/Arabic presentation forms
                | 0xFE70..=0xFEFF
        )
    })
}

fn has_east_asian_char(text: &str) -> bool {
    text.chars().any(|c| {
        matches!(
            c as u32,
            0x2E80..=0x9FFF // CJK Radicals, Ideographs, Hiragana, Katakana, Bopomofo
                | 0xAC00..=0xD7AF // Hangul Syllables
                | 0xF900..=0xFAFF // CJK Compatibility
                | 0xFF00..=0xFFEF // Halfwidth/Fullwidth Forms
                | 0x20000..=0x2FFFF
        )
    })
}

fn filter_fonts_sig(sig: Option<&str>, check_cs: bool, check_ea: bool) -> String {
    let Some(s) = sig else {
        return String::new();
    };
    s.split(';')
        .filter(|kv| {
            let k = kv.split('=').next().unwrap_or("");
            if !check_cs && matches!(k, "cs" | "cstheme") {
                return false;
            }
            if !check_ea && matches!(k, "eastAsia" | "eastAsiaTheme") {
                return false;
            }
            true
        })
        .collect::<Vec<_>>()
        .join(";")
}

impl EffectiveRunFormat {
    /// Compare only formatting attributes that are visibly active for `text`.
    /// Avoids false formatting balloons when `szCs` or `cs`/`eastAsia` fonts differ
    /// on pure Latin text.
    pub fn visible_eq(&self, other: &Self, text: &str) -> bool {
        let check_cs = has_complex_script_char(text);
        let check_ea = has_east_asian_char(text);
        self.bits == other.bits
            && self.extra_bits == other.extra_bits
            && self.u_val == other.u_val
            && self.color == other.color
            && self.highlight == other.highlight
            && self.sz == other.sz
            && (!check_cs || self.sz_cs == other.sz_cs)
            && (self.r_fonts == other.r_fonts
                || filter_fonts_sig(self.r_fonts.as_deref(), check_cs, check_ea)
                    == filter_fonts_sig(other.r_fonts.as_deref(), check_cs, check_ea))
            && self.vert_align == other.vert_align
            && self.shd == other.shd
            && self.spacing == other.spacing
            && self.position == other.position
            && self.bdr == other.bdr
            && self.em == other.em
            && self.effect == other.effect
    }
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
struct Stated {
    mask: u16,
    value: u16,
    extra_mask: u16,
    extra_value: u16,
    has_u_val: bool,
    u_val: Option<String>,
    has_color: bool,
    color: Option<String>,
    has_sz: bool,
    sz: Option<String>,
    has_sz_cs: bool,
    sz_cs: Option<String>,
    has_highlight: bool,
    highlight: Option<String>,
    has_fonts: bool,
    fonts_sig: Option<String>,
    has_vert_align: bool,
    vert_align: Option<String>,
    has_shd: bool,
    shd: Option<String>,
    has_spacing: bool,
    spacing: Option<String>,
    has_position: bool,
    position: Option<String>,
    has_bdr: bool,
    bdr: Option<String>,
    has_em: bool,
    em: Option<String>,
    has_effect: bool,
    effect: Option<String>,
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
                let v = prop.get_w_attr("val").map(|x| x.to_ascii_lowercase());
                s.u_val = match v.as_deref() {
                    Some("none") => None,
                    Some(other) => Some(other.to_string()),
                    None => Some("single".to_string()),
                };
                FMT_UNDERLINE
            }
            "caps" => FMT_CAPS,
            "smallCaps" => FMT_SMALL_CAPS,
            "vanish" => FMT_HIDDEN,
            "strike" => FMT_STRIKE,
            "dstrike" => FMT_DSTRIKE,
            "outline" => {
                s.extra_mask |= XFMT_OUTLINE;
                if is_on(prop) { s.extra_value |= XFMT_OUTLINE; } else { s.extra_value &= !XFMT_OUTLINE; }
                0
            }
            "shadow" => {
                s.extra_mask |= XFMT_SHADOW;
                if is_on(prop) { s.extra_value |= XFMT_SHADOW; } else { s.extra_value &= !XFMT_SHADOW; }
                0
            }
            "emboss" => {
                s.extra_mask |= XFMT_EMBOSS;
                if is_on(prop) { s.extra_value |= XFMT_EMBOSS; } else { s.extra_value &= !XFMT_EMBOSS; }
                0
            }
            "imprint" => {
                s.extra_mask |= XFMT_IMPRINT;
                if is_on(prop) { s.extra_value |= XFMT_IMPRINT; } else { s.extra_value &= !XFMT_IMPRINT; }
                0
            }
            "color" => {
                s.has_color = true;
                let val = prop.get_w_attr("val").map(|v| v.to_ascii_uppercase());
                let theme = prop.get_w_attr("themeColor").map(String::from);
                if theme.is_none() && matches!(val.as_deref(), None | Some("AUTO")) {
                    s.color = None;
                } else {
                    s.color = Some(format!(
                        "{}|{}|{}|{}",
                        val.unwrap_or_default(),
                        theme.unwrap_or_default(),
                        prop.get_w_attr("themeTint").unwrap_or(""),
                        prop.get_w_attr("themeShade").unwrap_or("")
                    ));
                }
                0
            }
            "sz" => {
                s.has_sz = true;
                s.sz = prop.get_w_attr("val").map(String::from);
                0
            }
            "szCs" => {
                s.has_sz_cs = true;
                s.sz_cs = prop.get_w_attr("val").map(String::from);
                0
            }
            "highlight" => {
                s.has_highlight = true;
                let v = prop.get_w_attr("val").map(|x| x.to_ascii_lowercase());
                s.highlight = if v.as_deref() == Some("none") { None } else { v };
                0
            }
            "rFonts" => {
                s.has_fonts = true;
                let sig = canonical_prop_sig(prop);
                s.fonts_sig = if sig.is_empty() { None } else { Some(sig) };
                0
            }
            "vertAlign" => {
                s.has_vert_align = true;
                let v = prop.get_w_attr("val").map(|x| x.to_ascii_lowercase());
                s.vert_align = if matches!(v.as_deref(), None | Some("baseline")) { None } else { v };
                0
            }
            "shd" => {
                s.has_shd = true;
                let sig = canonical_prop_sig(prop);
                let fill = prop.get_w_attr("fill").map(|v| v.to_ascii_uppercase());
                let val = prop.get_w_attr("val").map(|v| v.to_ascii_lowercase());
                if (val.as_deref() == Some("clear") || val.is_none())
                    && matches!(fill.as_deref(), None | Some("AUTO"))
                    && prop.get_w_attr("themeFill").is_none()
                {
                    s.shd = None;
                } else {
                    s.shd = Some(sig);
                }
                0
            }
            "spacing" => {
                s.has_spacing = true;
                let v = prop.get_w_attr("val").map(String::from);
                s.spacing = if v.as_deref() == Some("0") { None } else { v };
                0
            }
            "position" => {
                s.has_position = true;
                let v = prop.get_w_attr("val").map(String::from);
                s.position = if v.as_deref() == Some("0") { None } else { v };
                0
            }
            "bdr" => {
                s.has_bdr = true;
                let v = prop.get_w_attr("val").map(|x| x.to_ascii_lowercase());
                s.bdr = if matches!(v.as_deref(), None | Some("none") | Some("nil")) {
                    None
                } else {
                    Some(canonical_prop_sig(prop))
                };
                0
            }
            "em" => {
                s.has_em = true;
                let v = prop.get_w_attr("val").map(|x| x.to_ascii_lowercase());
                s.em = if matches!(v.as_deref(), None | Some("none")) { None } else { v };
                0
            }
            "effect" => {
                s.has_effect = true;
                let v = prop.get_w_attr("val").map(|x| x.to_ascii_lowercase());
                s.effect = if matches!(v.as_deref(), None | Some("none")) { None } else { v };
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
    styles: BTreeMap<String, StyleEntry>,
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
        let mut seen = BTreeSet::new();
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

    /// Resolve full effective visible character formatting across direct `rPr` -> `rStyle` -> `pStyle` -> `docDefaults`.
    pub fn effective_format(&self, rpr: Option<&XmlElement>, para_style: Option<&str>) -> EffectiveRunFormat {
        let char_style = rpr
            .and_then(|r| r.first_child("rStyle"))
            .and_then(|e| e.get_w_attr("val"));
        let direct = parse_stated(rpr);
        let mut out = EffectiveRunFormat::default();
        let mut decided = 0u16;
        let mut x_decided = 0u16;
        let (mut d_u, mut d_col, mut d_hl, mut d_sz, mut d_szcs) = (false, false, false, false, false);
        let (mut d_fonts, mut d_va, mut d_shd, mut d_sp, mut d_pos) = (false, false, false, false, false);
        let (mut d_bdr, mut d_em, mut d_eff) = (false, false, false);

        let mut apply = |s: &Stated| {
            let fresh = s.mask & !decided;
            out.bits |= s.value & fresh;
            decided |= s.mask;
            let xfresh = s.extra_mask & !x_decided;
            out.extra_bits |= s.extra_value & xfresh;
            x_decided |= s.extra_mask;
            if !d_u && s.has_u_val { d_u = true; out.u_val = s.u_val.clone(); }
            if !d_col && s.has_color { d_col = true; out.color = s.color.clone(); }
            if !d_hl && s.has_highlight { d_hl = true; out.highlight = s.highlight.clone(); }
            if !d_sz && s.has_sz { d_sz = true; out.sz = s.sz.clone(); }
            if !d_szcs && s.has_sz_cs { d_szcs = true; out.sz_cs = s.sz_cs.clone(); }
            if !d_fonts && s.has_fonts { d_fonts = true; out.r_fonts = s.fonts_sig.clone(); }
            if !d_va && s.has_vert_align { d_va = true; out.vert_align = s.vert_align.clone(); }
            if !d_shd && s.has_shd { d_shd = true; out.shd = s.shd.clone(); }
            if !d_sp && s.has_spacing { d_sp = true; out.spacing = s.spacing.clone(); }
            if !d_pos && s.has_position { d_pos = true; out.position = s.position.clone(); }
            if !d_bdr && s.has_bdr { d_bdr = true; out.bdr = s.bdr.clone(); }
            if !d_em && s.has_em { d_em = true; out.em = s.em.clone(); }
            if !d_eff && s.has_effect { d_eff = true; out.effect = s.effect.clone(); }
        };

        apply(&direct);
        for st in self.chain(char_style) {
            apply(&st.stated);
        }
        for st in self.chain(para_style.or(self.default_para_style.as_deref())) {
            apply(&st.stated);
        }
        apply(&self.defaults);
        out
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

const EXTRA_TOGGLE_PROPS: &[(u16, &str)] = &[
    (XFMT_OUTLINE, "outline"),
    (XFMT_SHADOW, "shadow"),
    (XFMT_EMBOSS, "emboss"),
    (XFMT_IMPRINT, "imprint"),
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

/// Build an `rPr` snapshot representing `orig_rpr` + explicit overrides from `orig_fmt`
/// suitable for embedding inside `<w:rPrChange w:id="..." w:author="..." w:date="..."><w:rPr>...</w:rPr></w:rPrChange>`.
pub fn build_old_rpr_snapshot(
    prefix: &str,
    orig_rpr: Option<&XmlElement>,
    orig_fmt: &EffectiveRunFormat,
    mod_fmt: &EffectiveRunFormat,
) -> XmlElement {
    let mut snap = orig_rpr
        .cloned()
        .unwrap_or_else(|| XmlElement::w(prefix, "rPr"));
    // Never nest rPrChange inside rPrChange/rPr.
    snap.remove_child_elements(|c| c.local() == "rPrChange");
    let diff = orig_fmt.bits ^ mod_fmt.bits;
    for &(bit, name) in TOGGLE_PROPS {
        if diff & bit != 0 && snap.first_child(name).is_none() {
            let want_on = (orig_fmt.bits & bit) != 0;
            let mut prop = XmlElement::w(prefix, name);
            if name == "u" {
                prop.set_attr(format!("{prefix}:val"), if want_on { orig_fmt.u_val.as_deref().unwrap_or("single") } else { "none" });
            } else if !want_on {
                prop.set_attr(format!("{prefix}:val"), "0");
            }
            insert_rpr_child(&mut snap, prop);
        }
    }
    let xdiff = orig_fmt.extra_bits ^ mod_fmt.extra_bits;
    for &(bit, name) in EXTRA_TOGGLE_PROPS {
        if xdiff & bit != 0 && snap.first_child(name).is_none() {
            let mut prop = XmlElement::w(prefix, name);
            if (orig_fmt.extra_bits & bit) == 0 {
                prop.set_attr(format!("{prefix}:val"), "0");
            }
            insert_rpr_child(&mut snap, prop);
        }
    }
    // Materialize explicit reset values for non-toggle properties added in `modified` so Reject All clears them.
    if orig_fmt.vert_align != mod_fmt.vert_align && snap.first_child("vertAlign").is_none() {
        let mut el = XmlElement::w(prefix, "vertAlign");
        el.set_attr(format!("{prefix}:val"), orig_fmt.vert_align.as_deref().unwrap_or("baseline"));
        insert_rpr_child(&mut snap, el);
    }
    if orig_fmt.highlight != mod_fmt.highlight && snap.first_child("highlight").is_none() {
        let mut el = XmlElement::w(prefix, "highlight");
        el.set_attr(format!("{prefix}:val"), orig_fmt.highlight.as_deref().unwrap_or("none"));
        insert_rpr_child(&mut snap, el);
    }
    if orig_fmt.color != mod_fmt.color && snap.first_child("color").is_none() {
        let mut el = XmlElement::w(prefix, "color");
        if let Some(ref c) = orig_fmt.color {
            let mut parts = c.split('|');
            let val = parts.next().unwrap_or("auto");
            let theme_color = parts.next().unwrap_or("");
            let theme_tint = parts.next().unwrap_or("");
            let theme_shade = parts.next().unwrap_or("");
            el.set_attr(format!("{prefix}:val"), if val.is_empty() { "auto" } else { val });
            if !theme_color.is_empty() {
                el.set_attr(format!("{prefix}:themeColor"), theme_color);
            }
            if !theme_tint.is_empty() {
                el.set_attr(format!("{prefix}:themeTint"), theme_tint);
            }
            if !theme_shade.is_empty() {
                el.set_attr(format!("{prefix}:themeShade"), theme_shade);
            }
        } else {
            el.set_attr(format!("{prefix}:val"), "auto");
        }
        insert_rpr_child(&mut snap, el);
    }
    if orig_fmt.sz != mod_fmt.sz && snap.first_child("sz").is_none() {
        if let Some(ref sz) = orig_fmt.sz {
            let mut el = XmlElement::w(prefix, "sz");
            el.set_attr(format!("{prefix}:val"), sz);
            insert_rpr_child(&mut snap, el);
        }
    }
    if orig_fmt.sz_cs != mod_fmt.sz_cs && snap.first_child("szCs").is_none() {
        if let Some(ref sz) = orig_fmt.sz_cs {
            let mut el = XmlElement::w(prefix, "szCs");
            el.set_attr(format!("{prefix}:val"), sz);
            insert_rpr_child(&mut snap, el);
        }
    }
    crate::xml_tree::canonicalize_rpr(&mut snap, false);
    snap
}

/// Strip `rPr`, `sectPr`, and `pPrChange` from a `w:pPr` clone for layout comparison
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

/// Snapshot a `w:pPr` including `w:sectPr` (without nested `sectPrChange` / `pPrChange` / `rPr`).
pub fn ppr_snapshot_with_sect(prefix: &str, ppr: Option<&XmlElement>) -> XmlElement {
    let mut snap = layout_ppr_snapshot(prefix, ppr);
    if let Some(sp) = ppr.and_then(|p| p.first_child("sectPr")) {
        let mut clean = clean_sect_pr(sp);
        clean.remove_child_elements(|c| c.local() == "sectPrChange");
        crate::xml_tree::insert_ppr_child(&mut snap, clean);
    }
    snap
}

pub fn ppr_layout_equal(a: Option<&XmlElement>, b: Option<&XmlElement>) -> bool {
    let sa = layout_ppr_snapshot("w", a);
    let sb = layout_ppr_snapshot("w", b);
    sa.children == sb.children
}

pub fn clean_sect_pr(sect: &XmlElement) -> XmlElement {
    let mut out = sect.clone();
    out.attrs.retain(|(k, _)| !crate::xml_tree::local_name(k).starts_with("rsid"));
    out.remove_child_elements(|c| matches!(c.local(), "sectPrChange" | "headerReference" | "footerReference"));
    out
}

const STYLES_REL_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const STYLES_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";

fn collect_referenced_style_ids(el: &XmlElement, out: &mut BTreeSet<String>) {
    let local = el.local();
    if matches!(local, "pStyle" | "rStyle" | "tblStyle" | "cnfStyle") {
        if let Some(val) = el.get_w_attr("val") {
            if !val.is_empty() {
                out.insert(val.to_string());
            }
        }
    }
    for c in el.child_elements() {
        collect_referenced_style_ids(c, out);
    }
}

/// Copy any `<w:style>` definitions referenced in `out_parts` (including deleted paragraphs
/// imported from `orig`) that are missing from `out`'s `word/styles.xml`, along with their
/// transitive `basedOn` / `link` / `next` dependencies. Never overwrites existing `out` styles.
pub fn merge_missing_styles_from_original(
    orig: &DocxPackage,
    orig_main: &str,
    out: &mut DocxPackage,
    out_main: &str,
    out_parts: &[String],
    num_id_map: &mut BTreeMap<String, String>,
) -> Result<(), String> {
    let Some(orig_rel) = orig.relationships_of_type(orig_main, "styles").into_iter().next() else {
        return Ok(());
    };
    let orig_styles_part = resolve_target(orig_main, &orig_rel.target);
    let Some(orig_resolved) = orig.resolve_name(&orig_styles_part) else {
        return Ok(());
    };
    let orig_doc = orig.parse_xml(&orig_resolved)?;

    let mut orig_map: BTreeMap<String, XmlElement> = BTreeMap::new();
    for el in orig_doc.root.child_elements() {
        if el.local() == "style" {
            if let Some(sid) = el.get_w_attr("styleId") {
                orig_map.insert(sid.to_string(), el.clone());
            }
        }
    }
    if orig_map.is_empty() {
        return Ok(());
    }

    let mut referenced: BTreeSet<String> = BTreeSet::new();
    for part in out_parts {
        if let Ok(doc) = out.parse_xml(part) {
            collect_referenced_style_ids(&doc.root, &mut referenced);
        }
    }
    if referenced.is_empty() {
        return Ok(());
    }

    let (out_styles_part, mut out_doc) = match out
        .relationships_of_type(out_main, "styles")
        .into_iter()
        .next()
        .and_then(|r| out.resolve_name(&resolve_target(out_main, &r.target)))
    {
        Some(p) => {
            let d = out.parse_xml(&p)?;
            (p, d)
        }
        None => {
            // Only create styles.xml if at least one referenced style exists in original.
            if !referenced.iter().any(|id| orig_map.contains_key(id)) {
                return Ok(());
            }
            let dest = "word/styles.xml".to_string();
            let mut root = XmlElement::w("w", "styles");
            root.set_attr("xmlns:w", W_NS);
            let doc = XmlDoc {
                decl: Some(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#.to_string()),
                prologue: Vec::new(),
                root,
                epilogue: Vec::new(),
            };
            out.write_xml(&dest, &doc);
            out.set_content_type_override(&dest, STYLES_CONTENT_TYPE)?;
            let mut rels = out.relationships(out_main);
            let rid = out.allocate_rel_id(out_main);
            rels.push(crate::package::Relationship {
                id: rid,
                rel_type: STYLES_REL_TYPE.to_string(),
                target: "styles.xml".to_string(),
                external: false,
            });
            out.set_relationships(out_main, &rels);
            (dest, doc)
        }
    };

    let existing: BTreeSet<String> = out_doc
        .root
        .child_elements()
        .filter(|e| e.local() == "style")
        .filter_map(|e| e.get_w_attr("styleId").map(String::from))
        .collect();

    let mut queue: Vec<String> = referenced
        .into_iter()
        .filter(|id| !existing.contains(id) && orig_map.contains_key(id))
        .collect();
    let mut to_add: BTreeSet<String> = BTreeSet::new();
    while let Some(id) = queue.pop() {
        if existing.contains(&id) || !to_add.insert(id.clone()) {
            continue;
        }
        if let Some(st) = orig_map.get(&id) {
            for dep_tag in ["basedOn", "link", "next"] {
                if let Some(dep) = st.first_child(dep_tag).and_then(|d| d.get_w_attr("val")) {
                    if !existing.contains(dep) && !to_add.contains(dep) && orig_map.contains_key(dep) {
                        queue.push(dep.to_string());
                    }
                }
            }
        }
    }
    if to_add.is_empty() {
        return Ok(());
    }

    let orig_ns = element_ns_map(&orig_doc.root);
    for id in to_add {
        if let Some(mut st) = orig_map.get(&id).cloned() {
            // Never copy w:default="1" from orig onto an already-populated styles.xml.
            st.attrs.retain(|(k, _)| crate::xml_tree::local_name(k) != "default");
            if let Some(ppr) = st.first_child_mut("pPr") {
                if let Some(orig_num_id) = ppr
                    .first_child("numPr")
                    .and_then(|np| np.first_child("numId"))
                    .and_then(|ni| ni.get_w_attr("val"))
                    .map(String::from)
                {
                    let _ = crate::numbering::ensure_orig_num_id(
                        orig,
                        orig_main,
                        out,
                        out_main,
                        num_id_map,
                        &orig_num_id,
                    )?;
                    crate::numbering::remap_ppr_num_id(ppr, num_id_map);
                }
            }
            remap_conflicting_prefixes(&mut st, &orig_ns, &mut out_doc.root);
            out_doc.root.children.push(XmlNode::Element(st));
        }
    }
    carry_over_namespaces(&orig_doc.root, &mut out_doc.root);
    out.write_xml(&out_styles_part, &out_doc);
    Ok(())
}

/// Compare two `w:sectPr` elements for visible section property changes (page size, orientation,
/// margins, columns, section break type, titlePg, etc.), ignoring `headerReference`, `footerReference`,
/// `sectPrChange`, and `w:rsid*` attributes.
pub fn sect_pr_equal(a: &XmlElement, b: &XmlElement) -> bool {
    fn sig(sect: &XmlElement) -> Vec<(String, Vec<(String, String)>)> {
        let mut items: Vec<(String, Vec<(String, String)>)> = sect
            .child_elements()
            .filter(|c| !matches!(c.local(), "headerReference" | "footerReference" | "sectPrChange"))
            .map(|c| (c.local().to_string(), canonical_attrs(c)))
            .collect();
        items.sort();
        items
    }
    sig(a) == sig(b)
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
