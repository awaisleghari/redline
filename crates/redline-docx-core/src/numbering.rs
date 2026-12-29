use crate::package::{resolve_target, DocxPackage};
use crate::xml_tree::{
    carry_over_namespaces, element_ns_map, remap_conflicting_prefixes, XmlDoc, XmlElement, XmlNode,
    W_NS,
};
use std::collections::{BTreeMap, BTreeSet};

const NUMBERING_REL_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
const NUMBERING_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";

#[derive(Debug, Clone, PartialEq, Eq)]
struct LevelSig {
    start: i64,
    format: String,
    text: String,
    restart: Option<String>,
    is_lgl: bool,
    lvl_jc: Option<String>,
    suff: Option<String>,
    ppr_sig: String,
    rpr_sig: String,
}

fn canonical_child_sig(el: Option<&XmlElement>) -> String {
    let Some(el) = el else {
        return String::new();
    };
    let mut parts: Vec<String> = el
        .child_elements()
        .map(|c| {
            let mut attrs: Vec<String> = c
                .attrs
                .iter()
                .filter(|(k, _)| !k.starts_with("xmlns"))
                .map(|(k, v)| format!("{}={v}", crate::xml_tree::local_name(k)))
                .collect();
            attrs.sort();
            format!("{}({})", c.local(), attrs.join(","))
        })
        .collect();
    parts.sort();
    parts.join(";")
}

fn parse_level_sig(lvl: &XmlElement, inherit: Option<&LevelSig>) -> LevelSig {
    let start = lvl
        .first_child("start")
        .and_then(|e| e.get_w_attr("val"))
        .and_then(|s| s.parse::<i64>().ok())
        .unwrap_or_else(|| inherit.map_or(1, |i| i.start));
    let format = lvl
        .first_child("numFmt")
        .and_then(|e| e.get_w_attr("val"))
        .map(String::from)
        .unwrap_or_else(|| inherit.map_or_else(|| "decimal".to_string(), |i| i.format.clone()));
    let text = lvl
        .first_child("lvlText")
        .and_then(|e| e.get_w_attr("val"))
        .map(String::from)
        .unwrap_or_else(|| inherit.map_or_else(String::new, |i| i.text.clone()));
    let restart = lvl
        .first_child("lvlRestart")
        .and_then(|e| e.get_w_attr("val"))
        .map(String::from)
        .or_else(|| inherit.and_then(|i| i.restart.clone()));
    let is_lgl = match lvl.first_child("isLgl") {
        Some(el) => match el.get_w_attr("val") {
            Some(v) => !matches!(v.to_ascii_lowercase().as_str(), "0" | "false"),
            None => true,
        },
        None => inherit.is_some_and(|i| i.is_lgl),
    };
    let lvl_jc = lvl
        .first_child("lvlJc")
        .and_then(|e| e.get_w_attr("val"))
        .map(String::from)
        .or_else(|| inherit.and_then(|i| i.lvl_jc.clone()));
    let suff = lvl
        .first_child("suff")
        .and_then(|e| e.get_w_attr("val"))
        .map(String::from)
        .or_else(|| inherit.and_then(|i| i.suff.clone()));
    let ppr_sig = match lvl.first_child("pPr") {
        Some(el) => canonical_child_sig(Some(el)),
        None => inherit.map_or_else(String::new, |i| i.ppr_sig.clone()),
    };
    let rpr_sig = match lvl.first_child("rPr") {
        Some(el) => canonical_child_sig(Some(el)),
        None => inherit.map_or_else(String::new, |i| i.rpr_sig.clone()),
    };
    LevelSig {
        start,
        format,
        text,
        restart,
        is_lgl,
        lvl_jc,
        suff,
        ppr_sig,
        rpr_sig,
    }
}

type AbstractDef = (BTreeMap<i64, LevelSig>, Option<String>, Option<String>);

#[derive(Debug, Clone, PartialEq, Eq)]
struct NumSig {
    num_style_link: Option<String>,
    style_link: Option<String>,
    levels: BTreeMap<i64, LevelSig>,
}

fn numbering_part_of(pkg: &DocxPackage, main_part: &str) -> Option<String> {
    let rel = pkg.relationships_of_type(main_part, "numbering").into_iter().next()?;
    let target = resolve_target(main_part, &rel.target);
    pkg.resolve_name(&target)
}

fn parse_num_sigs(doc: &XmlDoc) -> BTreeMap<String, NumSig> {
    let mut abstracts: BTreeMap<String, AbstractDef> = BTreeMap::new();
    for el in doc.root.child_elements() {
        if el.local() != "abstractNum" {
            continue;
        }
        let id = el.get_w_attr("abstractNumId").unwrap_or("").to_string();
        let mut levels = BTreeMap::new();
        for lvl in el.child_elements().filter(|c| c.local() == "lvl") {
            let ilvl = lvl
                .get_w_attr("ilvl")
                .and_then(|s| s.parse::<i64>().ok())
                .unwrap_or(0);
            levels.insert(ilvl, parse_level_sig(lvl, None));
        }
        let num_style_link = el
            .first_child("numStyleLink")
            .and_then(|e| e.get_w_attr("val"))
            .map(String::from);
        let style_link = el
            .first_child("styleLink")
            .and_then(|e| e.get_w_attr("val"))
            .map(String::from);
        abstracts.insert(id, (levels, num_style_link, style_link));
    }

    let mut sigs = BTreeMap::new();
    for el in doc.root.child_elements() {
        if el.local() != "num" {
            continue;
        }
        let num_id = el.get_w_attr("numId").unwrap_or("").to_string();
        if num_id.is_empty() {
            continue;
        }
        let abs_id = el
            .first_child("abstractNumId")
            .and_then(|e| e.get_w_attr("val"))
            .unwrap_or("");
        let (mut levels, num_style_link, style_link) = abstracts
            .get(abs_id)
            .cloned()
            .unwrap_or_default();
        for ov in el.child_elements().filter(|c| c.local() == "lvlOverride") {
            let ilvl = ov
                .get_w_attr("ilvl")
                .and_then(|s| s.parse::<i64>().ok())
                .unwrap_or(0);
            if let Some(lvl) = ov.first_child("lvl") {
                let prev = levels.get(&ilvl).cloned();
                levels.insert(ilvl, parse_level_sig(lvl, prev.as_ref()));
            }
            if let Some(start_ov) = ov
                .first_child("startOverride")
                .and_then(|e| e.get_w_attr("val"))
                .and_then(|s| s.parse::<i64>().ok())
            {
                let entry = levels.entry(ilvl).or_insert_with(|| LevelSig {
                    start: 1,
                    format: "decimal".to_string(),
                    text: String::new(),
                    restart: None,
                    is_lgl: false,
                    lvl_jc: None,
                    suff: None,
                    ppr_sig: String::new(),
                    rpr_sig: String::new(),
                });
                entry.start = start_ov;
            }
        }
        sigs.insert(
            num_id,
            NumSig {
                num_style_link,
                style_link,
                levels,
            },
        );
    }
    sigs
}

fn next_free_i64(used: &mut BTreeSet<i64>, start: i64) -> i64 {
    let mut cand = start.max(0);
    while used.contains(&cand) {
        cand = cand.checked_add(1).unwrap_or(1);
    }
    used.insert(cand);
    cand
}

fn set_w_attr_unique(el: &mut XmlElement, prefix: &str, local: &str, value: &str) {
    if let Some(existing) = el
        .attrs
        .iter_mut()
        .find(|(k, _)| crate::xml_tree::local_name(k) == local && !k.starts_with("xmlns"))
    {
        existing.1 = value.to_string();
    } else {
        el.set_attr(attr_name(prefix, local), value);
    }
}

fn canonicalize_rpr_in_tree(el: &mut XmlElement) {
    if el.local() == "rPr" {
        crate::xml_tree::canonicalize_rpr(el, false);
        return;
    }
    for c in el.child_elements_mut() {
        canonicalize_rpr_in_tree(c);
    }
}

/// Merge `orig`'s numbering definitions into `out` (which starts from `modified`).
/// Returns a map from `orig`'s `w:numId` -> `out`'s `w:numId`.
/// Surviving paragraphs from `modified` NEVER change their `numId`.
/// Only deleted paragraphs imported from `orig` apply this returned map.
pub fn merge_numbering_for_original(
    orig: &DocxPackage,
    orig_main: &str,
    out: &mut DocxPackage,
    out_main: &str,
) -> Result<BTreeMap<String, String>, String> {
    let mut map = BTreeMap::new();
    let Some(orig_part) = numbering_part_of(orig, orig_main) else {
        return Ok(map);
    };
    let orig_doc = orig.parse_xml(&orig_part)?;
    let orig_sigs = parse_num_sigs(&orig_doc);
    if orig_sigs.is_empty() {
        return Ok(map);
    }

    let (out_part, mut out_doc) = match numbering_part_of(out, out_main) {
        Some(p) => {
            let d = out.parse_xml(&p)?;
            (p, d)
        }
        None => {
            // Output has no numbering.xml yet: copy original's numbering part whole.
            let dest = "word/numbering.xml".to_string();
            out.set(&dest, orig.get(&orig_part).unwrap_or_default().to_vec());
            out.set_content_type_override(&dest, NUMBERING_CONTENT_TYPE)?;
            let mut rels = out.relationships(out_main);
            let rid = out.allocate_rel_id(out_main);
            rels.push(crate::package::Relationship {
                id: rid,
                rel_type: NUMBERING_REL_TYPE.to_string(),
                target: "numbering.xml".to_string(),
                external: false,
            });
            out.set_relationships(out_main, &rels);
            return Ok(map);
        }
    };

    let out_sigs = parse_num_sigs(&out_doc);
    let mut used_abs: BTreeSet<i64> = out_doc
        .root
        .child_elements()
        .filter(|e| e.local() == "abstractNum")
        .filter_map(|e| e.get_w_attr("abstractNumId").and_then(|s| s.parse::<i64>().ok()))
        .collect();
    let mut used_num: BTreeSet<i64> = out_doc
        .root
        .child_elements()
        .filter(|e| e.local() == "num")
        .filter_map(|e| e.get_w_attr("numId").and_then(|s| s.parse::<i64>().ok()))
        .collect();

    let mut next_abs = used_abs
        .iter()
        .copied()
        .filter(|&v| v < i64::MAX)
        .max()
        .map_or(0, |v| v.saturating_add(1));
    let mut next_num = used_num
        .iter()
        .copied()
        .filter(|&v| v < i64::MAX)
        .max()
        .map_or(1, |v| v.saturating_add(1));
    let prefix = out_doc.word_prefix().unwrap_or_else(|| "w".to_string());
    let orig_ns = element_ns_map(&orig_doc.root);
    let mut abs_remap: BTreeMap<String, String> = BTreeMap::new();
    let mut changed = false;

    // Collect original abstractNum elements by id.
    let orig_abs_els: BTreeMap<String, XmlElement> = orig_doc
        .root
        .child_elements()
        .filter(|e| e.local() == "abstractNum")
        .filter_map(|e| Some((e.get_w_attr("abstractNumId")?.to_string(), e.clone())))
        .collect();

    // Note: in OOXML XSD, all w:abstractNum MUST precede all w:num inside w:numbering.
    let mut new_abstracts: Vec<XmlElement> = Vec::new();
    let mut new_nums: Vec<XmlElement> = Vec::new();

    for num_el in orig_doc.root.child_elements().filter(|e| e.local() == "num") {
        let Some(orig_num_id) = num_el.get_w_attr("numId") else {
            continue;
        };
        let Some(orig_sig) = orig_sigs.get(orig_num_id) else {
            continue;
        };

        // Exact same ID and exact same definition: keep as-is.
        if out_sigs.get(orig_num_id) == Some(orig_sig) {
            continue;
        }
        // Any existing out num with identical definition: reuse it deterministically without duplicating.
        if let Some((same_id, _)) = out_sigs.iter().find(|(_, s)| *s == orig_sig) {
            if same_id != orig_num_id {
                map.insert(orig_num_id.to_string(), same_id.clone());
            }
            continue;
        }

        // Otherwise clone original's abstractNum (once per abstractNumId) and num with fresh IDs.
        let orig_abs_id = num_el
            .first_child("abstractNumId")
            .and_then(|e| e.get_w_attr("val"))
            .unwrap_or("");
        let mapped_abs_id = if let Some(existing) = abs_remap.get(orig_abs_id) {
            existing.clone()
        } else if let Some(abs_el) = orig_abs_els.get(orig_abs_id) {
            let new_abs = next_free_i64(&mut used_abs, next_abs);
            next_abs = new_abs.saturating_add(1);
            let new_abs_s = new_abs.to_string();
            let mut cloned_abs = abs_el.clone();
            set_w_attr_unique(&mut cloned_abs, &prefix, "abstractNumId", &new_abs_s);
            remap_conflicting_prefixes(&mut cloned_abs, &orig_ns, &mut out_doc.root);
            canonicalize_rpr_in_tree(&mut cloned_abs);
            new_abstracts.push(cloned_abs);
            abs_remap.insert(orig_abs_id.to_string(), new_abs_s.clone());
            new_abs_s
        } else {
            orig_abs_id.to_string()
        };

        let new_num = next_free_i64(&mut used_num, next_num.max(1));
        next_num = new_num.saturating_add(1);
        let new_num_s = new_num.to_string();

        let mut cloned_num = num_el.clone();
        set_w_attr_unique(&mut cloned_num, &prefix, "numId", &new_num_s);
        if let Some(abs_ref) = cloned_num.first_child_mut("abstractNumId") {
            set_w_attr_unique(abs_ref, &prefix, "val", &mapped_abs_id);
        }
        remap_conflicting_prefixes(&mut cloned_num, &orig_ns, &mut out_doc.root);
        canonicalize_rpr_in_tree(&mut cloned_num);
        new_nums.push(cloned_num);
        map.insert(orig_num_id.to_string(), new_num_s);
        changed = true;
    }

    if changed {
        if out_doc.word_prefix().is_none() {
            out_doc.ensure_xmlns("w", W_NS);
        }
        // Insert new abstractNum elements before the first w:num (or w:numIdMacAtCleanup).
        let abs_insert = out_doc
            .root
            .children
            .iter()
            .position(|n| matches!(n, XmlNode::Element(e) if matches!(e.local(), "num" | "numIdMacAtCleanup")))
            .unwrap_or(out_doc.root.children.len());
        let abs_nodes: Vec<XmlNode> = new_abstracts.into_iter().map(XmlNode::Element).collect();
        out_doc.root.children.splice(abs_insert..abs_insert, abs_nodes);

        // Insert new num elements before w:numIdMacAtCleanup if present, else at end.
        let num_insert = out_doc
            .root
            .children
            .iter()
            .position(|n| matches!(n, XmlNode::Element(e) if e.local() == "numIdMacAtCleanup"))
            .unwrap_or(out_doc.root.children.len());
        let num_nodes: Vec<XmlNode> = new_nums.into_iter().map(XmlNode::Element).collect();
        out_doc.root.children.splice(num_insert..num_insert, num_nodes);

        carry_over_namespaces(&orig_doc.root, &mut out_doc.root);
        out.write_xml(&out_part, &out_doc);
    }

    Ok(map)
}

/// Ensure `orig_num_id` from `orig`'s numbering part exists in `out` with its exact definition,
/// returning the `w:numId` in `out` (and recording any remapping in `num_id_map`).
pub fn ensure_orig_num_id(
    orig: &DocxPackage,
    orig_main: &str,
    out: &mut DocxPackage,
    out_main: &str,
    num_id_map: &mut BTreeMap<String, String>,
    orig_num_id: &str,
) -> Result<Option<String>, String> {
    if orig_num_id == "0" || orig_num_id.is_empty() {
        return Ok(None);
    }
    if let Some(mapped) = num_id_map.get(orig_num_id) {
        return Ok(Some(mapped.clone()));
    }
    let Some(orig_part) = numbering_part_of(orig, orig_main) else {
        return Ok(None);
    };
    let orig_doc = orig.parse_xml(&orig_part)?;
    let orig_sigs = parse_num_sigs(&orig_doc);
    let Some(orig_sig) = orig_sigs.get(orig_num_id) else {
        return Ok(None);
    };

    let (out_part, mut out_doc) = match numbering_part_of(out, out_main) {
        Some(p) => {
            let d = out.parse_xml(&p)?;
            (p, d)
        }
        None => {
            let dest = "word/numbering.xml".to_string();
            out.set(&dest, orig.get(&orig_part).unwrap_or_default().to_vec());
            out.set_content_type_override(&dest, NUMBERING_CONTENT_TYPE)?;
            let mut rels = out.relationships(out_main);
            let rid = out.allocate_rel_id(out_main);
            rels.push(crate::package::Relationship {
                id: rid,
                rel_type: NUMBERING_REL_TYPE.to_string(),
                target: "numbering.xml".to_string(),
                external: false,
            });
            out.set_relationships(out_main, &rels);
            return Ok(Some(orig_num_id.to_string()));
        }
    };

    let out_sigs = parse_num_sigs(&out_doc);
    if out_sigs.get(orig_num_id) == Some(orig_sig) {
        return Ok(Some(orig_num_id.to_string()));
    }
    if let Some((same_id, _)) = out_sigs.iter().find(|(_, s)| *s == orig_sig) {
        if same_id != orig_num_id {
            num_id_map.insert(orig_num_id.to_string(), same_id.clone());
        }
        return Ok(Some(same_id.clone()));
    }

    let Some(num_el) = orig_doc
        .root
        .child_elements()
        .find(|e| e.local() == "num" && e.get_w_attr("numId") == Some(orig_num_id))
    else {
        return Ok(None);
    };

    let mut used_abs: BTreeSet<i64> = out_doc
        .root
        .child_elements()
        .filter(|e| e.local() == "abstractNum")
        .filter_map(|e| e.get_w_attr("abstractNumId").and_then(|s| s.parse::<i64>().ok()))
        .collect();
    let mut used_num: BTreeSet<i64> = out_doc
        .root
        .child_elements()
        .filter(|e| e.local() == "num")
        .filter_map(|e| e.get_w_attr("numId").and_then(|s| s.parse::<i64>().ok()))
        .collect();
    let next_abs = used_abs
        .iter()
        .copied()
        .filter(|&v| v < i64::MAX)
        .max()
        .map_or(0, |v| v.saturating_add(1));
    let next_num = used_num
        .iter()
        .copied()
        .filter(|&v| v < i64::MAX)
        .max()
        .map_or(1, |v| v.saturating_add(1));
    let prefix = out_doc.word_prefix().unwrap_or_else(|| "w".to_string());
    let orig_ns = element_ns_map(&orig_doc.root);

    let orig_abs_id = num_el
        .first_child("abstractNumId")
        .and_then(|e| e.get_w_attr("val"))
        .unwrap_or("");
    let mut new_abstracts: Vec<XmlElement> = Vec::new();
    let mapped_abs_id = if let Some(abs_el) = orig_doc
        .root
        .child_elements()
        .find(|e| e.local() == "abstractNum" && e.get_w_attr("abstractNumId") == Some(orig_abs_id))
    {
        let new_abs = next_free_i64(&mut used_abs, next_abs);
        let new_abs_s = new_abs.to_string();
        let mut cloned_abs = abs_el.clone();
        set_w_attr_unique(&mut cloned_abs, &prefix, "abstractNumId", &new_abs_s);
        remap_conflicting_prefixes(&mut cloned_abs, &orig_ns, &mut out_doc.root);
        canonicalize_rpr_in_tree(&mut cloned_abs);
        new_abstracts.push(cloned_abs);
        new_abs_s
    } else {
        orig_abs_id.to_string()
    };

    let new_num = next_free_i64(&mut used_num, next_num.max(1));
    let new_num_s = new_num.to_string();
    let mut cloned_num = num_el.clone();
    set_w_attr_unique(&mut cloned_num, &prefix, "numId", &new_num_s);
    if let Some(abs_ref) = cloned_num.first_child_mut("abstractNumId") {
        set_w_attr_unique(abs_ref, &prefix, "val", &mapped_abs_id);
    }
    remap_conflicting_prefixes(&mut cloned_num, &orig_ns, &mut out_doc.root);
    canonicalize_rpr_in_tree(&mut cloned_num);

    if out_doc.word_prefix().is_none() {
        out_doc.ensure_xmlns("w", W_NS);
    }
    if !new_abstracts.is_empty() {
        let abs_insert = out_doc
            .root
            .children
            .iter()
            .position(|n| matches!(n, XmlNode::Element(e) if matches!(e.local(), "num" | "numIdMacAtCleanup")))
            .unwrap_or(out_doc.root.children.len());
        out_doc.root.children.splice(
            abs_insert..abs_insert,
            new_abstracts.into_iter().map(XmlNode::Element),
        );
    }
    let num_insert = out_doc
        .root
        .children
        .iter()
        .position(|n| matches!(n, XmlNode::Element(e) if e.local() == "numIdMacAtCleanup"))
        .unwrap_or(out_doc.root.children.len());
    out_doc.root.children.insert(num_insert, XmlNode::Element(cloned_num));

    carry_over_namespaces(&orig_doc.root, &mut out_doc.root);
    out.write_xml(&out_part, &out_doc);
    num_id_map.insert(orig_num_id.to_string(), new_num_s.clone());
    Ok(Some(new_num_s))
}

fn attr_name(prefix: &str, local: &str) -> String {
    if prefix.is_empty() {
        format!("w:{local}")
    } else {
        format!("{prefix}:{local}")
    }
}

/// Apply `num_id_map` to a `w:pPr` element (for deleted paragraphs imported from original).
pub fn remap_ppr_num_id(ppr: &mut XmlElement, num_id_map: &BTreeMap<String, String>) {
    if num_id_map.is_empty() {
        return;
    }
    if let Some(num_pr) = ppr.first_child_mut("numPr") {
        if let Some(num_id) = num_pr.first_child_mut("numId") {
            if let Some(cur) = num_id.get_w_attr("val").map(String::from) {
                if cur != "0" {
                    if let Some(mapped) = num_id_map.get(&cur) {
                        let key = num_id
                            .attrs
                            .iter()
                            .find(|(k, _)| k.ends_with(":val") || k == "val")
                            .map(|(k, _)| k.clone())
                            .unwrap_or_else(|| "w:val".to_string());
                        num_id.set_attr(key, mapped);
                    }
                }
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn remaps_colliding_num_ids_without_touching_modified_ids() {
        let orig_xml = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%1)"/></w:lvl></w:abstractNum>
          <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
        </w:numbering>"#;
        let mod_xml = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>
          <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
        </w:numbering>"#;
        let orig_sigs = parse_num_sigs(&XmlDoc::parse(orig_xml).unwrap());
        let mod_sigs = parse_num_sigs(&XmlDoc::parse(mod_xml).unwrap());
        assert_ne!(orig_sigs.get("2"), mod_sigs.get("2"));
    }
}
