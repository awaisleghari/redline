use crate::accept::accept_tracked_changes_in_package;
use crate::diff::blocks::{diff_blocks, mark_whole_paragraph, mark_whole_sdt};
use crate::diff::ids::IdGen;
use crate::diff::inline::{ChangeMode, DiffContext, RelInfo};
use crate::numbering::merge_numbering_for_original;
use crate::package::{relative_target, resolve_target, DocxPackage, Relationship};
use crate::styles::StyleSheet;
use crate::xml_tree::{
    carry_over_namespaces, element_ns_map, insert_sectpr_child, remap_conflicting_prefixes,
    XmlDoc, XmlElement, XmlNode, R_NS, W_NS,
};
use crate::CompareOptions;
use std::collections::{BTreeMap, HashMap, HashSet};

fn rel_info_map(pkg: &DocxPackage, part: &str) -> HashMap<String, RelInfo> {
    pkg.relationships(part)
        .into_iter()
        .map(|r| {
            let target = if r.external {
                r.target
            } else {
                resolve_target(part, &r.target)
            };
            (
                r.id,
                RelInfo {
                    target,
                    rel_type: r.rel_type,
                    external: r.external,
                },
            )
        })
        .collect()
}

fn add_new_link_rels(out: &mut DocxPackage, part: &str, additions: &[(String, String, String, bool)]) {
    if additions.is_empty() {
        return;
    }
    let mut rels = out.relationships(part);
    let existing: HashSet<String> = rels.iter().map(|r| r.id.clone()).collect();
    for (rid, target, rel_type, external) in additions {
        if existing.contains(rid) {
            continue;
        }
        let target_val = if *external {
            target.clone()
        } else {
            relative_target(part, target)
        };
        rels.push(Relationship {
            id: rid.clone(),
            rel_type: rel_type.clone(),
            target: target_val,
            external: *external,
        });
    }
    out.set_relationships(part, &rels);
}

#[derive(Debug, Clone, PartialEq, Eq, PartialOrd, Ord, Hash)]
struct HfSlot {
    kind: String, // "header" or "footer"
    hf_type: String, // "default", "first", "even"
}

fn collect_sect_hf_parts(doc: &XmlDoc, pkg: &DocxPackage, main_part: &str) -> Vec<BTreeMap<HfSlot, String>> {
    let rels = rel_info_map(pkg, main_part);
    let mut sections = Vec::new();
    let mut current: BTreeMap<HfSlot, String> = BTreeMap::new();
    let Some(body) = doc.root.first_child("body") else {
        return sections;
    };

    let mut visit_sect = |sect: &XmlElement| {
        for c in sect.child_elements() {
            let kind = match c.local() {
                "headerReference" => "header",
                "footerReference" => "footer",
                _ => continue,
            };
            let hf_type = c.get_w_attr("type").unwrap_or("default").to_string();
            if let Some(rid) = c.get_r_attr("id") {
                if let Some(info) = rels.get(rid) {
                    if !info.external {
                        if let Some(resolved) = pkg.resolve_name(&info.target) {
                            current.insert(
                                HfSlot {
                                    kind: kind.to_string(),
                                    hf_type,
                                },
                                resolved,
                            );
                        }
                    }
                }
            }
        }
        sections.push(current.clone());
    };

    for el in body.child_elements() {
        if el.local() == "p" {
            if let Some(sect) = el.first_child("pPr").and_then(|p| p.first_child("sectPr")) {
                visit_sect(sect);
            }
        } else if el.local() == "sectPr" {
            visit_sect(el);
        }
    }
    sections
}

fn collect_referenced_hf_parts(doc: &XmlDoc, pkg: &DocxPackage, main_part: &str) -> HashSet<String> {
    let mut used = HashSet::new();
    for map in collect_sect_hf_parts(doc, pkg, main_part) {
        for p in map.into_values() {
            used.insert(p);
        }
    }
    used
}

fn drop_unused_hf_parts(out: &mut DocxPackage, main_part: &str) -> Result<(), String> {
    let doc = out.parse_xml(main_part)?;
    let used = collect_referenced_hf_parts(&doc, out, main_part);
    let mut rels = out.relationships(main_part);
    let mut dropped_parts = Vec::new();
    rels.retain(|r| {
        let is_hf = r.rel_type.ends_with("/header") || r.rel_type.ends_with("/footer");
        if !is_hf || r.external {
            return true;
        }
        let resolved = resolve_target(main_part, &r.target);
        let actual = out.resolve_name(&resolved).unwrap_or(resolved);
        if used.contains(&actual) {
            true
        } else {
            dropped_parts.push(actual);
            false
        }
    });
    if !dropped_parts.is_empty() {
        out.set_relationships(main_part, &rels);
        for part in dropped_parts {
            // Only remove if no other rel points to this part.
            let still_ref = rels.iter().any(|r| {
                !r.external && resolve_target(main_part, &r.target).eq_ignore_ascii_case(&part)
            });
            if !still_ref {
                out.remove(&part);
                let _ = out.remove_content_type_override(&part);
                let part_rels = crate::package::rels_path_for(&part);
                out.remove(&part_rels);
            }
        }
    }
    Ok(())
}

fn is_special_note(el: &XmlElement) -> bool {
    matches!(
        el.get_w_attr("type"),
        Some("separator" | "continuationSeparator" | "continuationNotice")
    )
}

fn note_part_of(pkg: &DocxPackage, main_part: &str, rel_suffix: &str) -> Option<String> {
    let rel = pkg
        .relationships_of_type(main_part, rel_suffix)
        .into_iter()
        .next()?;
    let target = resolve_target(main_part, &rel.target);
    pkg.resolve_name(&target)
}

fn collect_note_map(doc: &XmlDoc, tag_local: &str) -> BTreeMap<String, XmlElement> {
    let mut map = BTreeMap::new();
    for el in doc.root.child_elements() {
        if el.local() != tag_local {
            continue;
        }
        if let Some(id) = el.get_w_attr("id") {
            map.insert(id.to_string(), el.clone());
        }
    }
    map
}

fn import_deleted_resources(
    out_pkg: &mut DocxPackage,
    dst_part: &str,
    orig_pkg: &DocxPackage,
    orig_part: &str,
    el: &mut XmlElement,
    in_deleted: bool,
) -> Result<(), String> {
    let local = el.local();
    let is_del_sect = local == "sectPr" && in_deleted;
    let next_del = in_deleted || matches!(local, "del" | "moveFrom");
    // Skip rewriting w:hyperlink's own r:id (handled by ensure_orig_link_rid), but DO recurse into children for clickable images!
    if local != "hyperlink"
        && (next_del || is_del_sect)
        && el.attrs.iter().any(|(k, v)| k.starts_with("r:") && !v.is_empty())
    {
        out_pkg.import_subtree_resources(dst_part, orig_pkg, orig_part, el)?;
        return Ok(());
    }
    for child in el.child_elements_mut() {
        import_deleted_resources(out_pkg, dst_part, orig_pkg, orig_part, child, next_del)?;
    }
    Ok(())
}

/// Ensure every `wp:docPr/@id` inside a story part is unique (ECMA-376 requirement).
/// Keeps all non-deleted IDs untouched and renumbers colliding IDs inside `w:del`/`w:moveFrom`.
fn dedup_doc_pr_ids(root: &mut XmlElement) {
    fn collect_live_ids(el: &XmlElement, in_del: bool, used: &mut HashSet<u64>) {
        let local = el.local();
        let next_del = in_del || matches!(local, "del" | "moveFrom");
        if !next_del && local == "docPr" {
            if let Some(id) = el.get_attr("id").and_then(|s| s.parse::<u64>().ok()) {
                used.insert(id);
            }
        }
        for c in el.child_elements() {
            collect_live_ids(c, next_del, used);
        }
    }
    fn rewrite_colliding_ids(
        el: &mut XmlElement,
        in_del: bool,
        used: &mut HashSet<u64>,
        next_free: &mut u64,
    ) {
        let local = el.local();
        let next_del = in_del || matches!(local, "del" | "moveFrom");
        if next_del && local == "docPr" {
            if let Some(id_str) = el.get_attr("id") {
                let parsed = id_str.parse::<u64>().ok();
                if parsed.is_some_and(|n| used.contains(&n)) {
                    while used.contains(next_free) {
                        *next_free = next_free.saturating_add(1);
                    }
                    let assigned = *next_free;
                    used.insert(assigned);
                    el.set_attr("id", assigned.to_string());
                    *next_free = next_free.saturating_add(1);
                } else if let Some(n) = parsed {
                    used.insert(n);
                }
            }
        }
        for c in el.child_elements_mut() {
            rewrite_colliding_ids(c, next_del, used, next_free);
        }
    }
    let mut used = HashSet::new();
    collect_live_ids(root, false, &mut used);
    let mut next_free = used.iter().copied().max().unwrap_or(0).saturating_add(1).max(1);
    rewrite_colliding_ids(root, false, &mut used, &mut next_free);
}

fn rewrite_deleted_note_refs_in_el(
    el: &mut XmlElement,
    ref_local: &str,
    remap: &HashMap<String, String>,
    in_deleted: bool,
) -> bool {
    let mut changed = false;
    let local = el.local();
    let next_del = if matches!(local, "del" | "moveFrom") {
        true
    } else if matches!(local, "txbxContent" | "ins" | "moveTo") {
        false
    } else {
        in_deleted
    };
    if next_del && local == ref_local {
        if let Some(old_id) = el.get_w_attr("id").map(String::from) {
            if let Some(new_id) = remap.get(&old_id) {
                let key = el
                    .attrs
                    .iter()
                    .find(|(k, _)| k.ends_with(":id") || k == "id")
                    .map(|(k, _)| k.clone())
                    .unwrap_or_else(|| "w:id".to_string());
                el.set_attr(key, new_id);
                changed = true;
            }
        }
    }
    for child in el.child_elements_mut() {
        if rewrite_deleted_note_refs_in_el(child, ref_local, remap, next_del) {
            changed = true;
        }
    }
    changed
}

fn rewrite_deleted_note_refs(
    out_pkg: &mut DocxPackage,
    parts: &[String],
    ref_local: &str,
    remap: &HashMap<String, String>,
) -> Result<(), String> {
    if remap.is_empty() {
        return Ok(());
    }
    for part in parts {
        let Ok(mut doc) = out_pkg.parse_xml(part) else {
            continue;
        };
        if rewrite_deleted_note_refs_in_el(&mut doc.root, ref_local, remap, false) {
            out_pkg.write_xml(part, &doc);
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn diff_notes_part(
    is_footnote: bool,
    orig_pkg: &DocxPackage,
    orig_main: &str,
    out_pkg: &mut DocxPackage,
    out_main: &str,
    orig_styles: &StyleSheet,
    mod_styles: &StyleSheet,
    num_id_map: &HashMap<String, String>,
    pairs: &[(Option<String>, Option<String>)],
    date: Option<&str>,
) -> Result<HashMap<String, String>, String> {
    let rel_suffix = if is_footnote { "footnotes" } else { "endnotes" };
    let note_tag = if is_footnote { "footnote" } else { "endnote" };
    let orig_part = note_part_of(orig_pkg, orig_main, rel_suffix);
    let mod_part = note_part_of(out_pkg, out_main, rel_suffix);

    let (orig_part, mod_part) = match (orig_part, mod_part) {
        (None, None) => return Ok(HashMap::new()),
        (None, Some(mod_part)) => {
            // Modified added an entire notes part that original did not have: mark all non-special notes inserted.
            let mut mod_doc = out_pkg.parse_xml(&mod_part)?;
            let prefix = mod_doc.word_prefix().unwrap_or_else(|| "w".to_string());
            let mut ids = IdGen::new(date, &prefix);
            ids.seed_from_doc(&mod_doc);
            let empty_rels = HashMap::new();
            let mod_rels = rel_info_map(out_pkg, &mod_part);
            let empty_hashes = HashMap::new();
            let mod_hashes = out_pkg.media_hash_map(&mod_part);
            let used_rel_ids: HashSet<String> = mod_rels.keys().cloned().collect();
            let mut ctx = DiffContext::new(
                orig_styles,
                mod_styles,
                &empty_rels,
                &mod_rels,
                &empty_hashes,
                &mod_hashes,
                num_id_map,
                used_rel_ids,
                String::new(),
            );
            let mut new_children = Vec::new();
            for node in &mod_doc.root.children {
                match node {
                    XmlNode::Element(el) if el.local() == note_tag && !is_special_note(el) => {
                        let mut ins_note = XmlElement::new(el.tag.clone());
                        ins_note.attrs = el.attrs.clone();
                        let mut kids = Vec::new();
                        for c in el.child_elements() {
                            match c.local() {
                                "p" => kids.push(XmlNode::Element(mark_whole_paragraph(
                                    c,
                                    ChangeMode::Insert,
                                    &mut ctx,
                                    &mut ids,
                                    false,
                                ))),
                                "tbl" => kids.push(XmlNode::Element(
                                    crate::diff::table::mark_whole_table(
                                        c,
                                        ChangeMode::Insert,
                                        &mut ctx,
                                        &mut ids,
                                        false,
                                    )?,
                                )),
                                "sdt" => kids.push(XmlNode::Element(mark_whole_sdt(
                                    c,
                                    ChangeMode::Insert,
                                    &mut ctx,
                                    &mut ids,
                                    false,
                                )?)),
                                _ => kids.push(XmlNode::Element(c.clone())),
                            }
                        }
                        ins_note.children = kids;
                        new_children.push(XmlNode::Element(ins_note));
                    }
                    other => new_children.push(other.clone()),
                }
            }
            mod_doc.root.children = new_children;
            mod_doc.normalize_xml_space();
            out_pkg.write_xml(&mod_part, &mod_doc);
            return Ok(HashMap::new());
        }
        (Some(o), m) => (o, m),
    };

    // If original had notes but modified dropped the entire notes part, copy it with all non-special notes marked deleted.
    let Some(mod_part) = mod_part else {
        let mut orig_doc = orig_pkg.parse_xml(&orig_part)?;
        let prefix = orig_doc.word_prefix().unwrap_or_else(|| "w".to_string());
        let mut ids = IdGen::new(date, &prefix);
        ids.seed_from_doc(&orig_doc);
        let orig_rels = rel_info_map(orig_pkg, &orig_part);
        let empty_rels = HashMap::new();
        let orig_hashes = orig_pkg.media_hash_map(&orig_part);
        let empty_hashes = HashMap::new();
        let mut ctx = DiffContext::new(
            orig_styles,
            mod_styles,
            &orig_rels,
            &empty_rels,
            &orig_hashes,
            &empty_hashes,
            num_id_map,
            HashSet::new(),
            orig_part.clone(),
        );
        let mut new_children = Vec::new();
        for node in &orig_doc.root.children {
            match node {
                XmlNode::Element(el) if el.local() == note_tag && !is_special_note(el) => {
                    let mut del_note = XmlElement::new(el.tag.clone());
                    del_note.attrs = el.attrs.clone();
                    let mut kids = Vec::new();
                    for c in el.child_elements() {
                        match c.local() {
                            "p" => kids.push(XmlNode::Element(mark_whole_paragraph(
                                c,
                                ChangeMode::Delete,
                                &mut ctx,
                                &mut ids,
                                true,
                            ))),
                            "tbl" => kids.push(XmlNode::Element(
                                crate::diff::table::mark_whole_table(
                                    c,
                                    ChangeMode::Delete,
                                    &mut ctx,
                                    &mut ids,
                                    true,
                                )?,
                            )),
                            "sdt" => kids.push(XmlNode::Element(mark_whole_sdt(
                                c,
                                ChangeMode::Delete,
                                &mut ctx,
                                &mut ids,
                                true,
                            )?)),
                            _ => kids.push(XmlNode::Element(c.clone())),
                        }
                    }
                    del_note.children = kids;
                    new_children.push(XmlNode::Element(del_note));
                }
                other => new_children.push(other.clone()),
            }
        }
        orig_doc.root.children = new_children;
        orig_doc.normalize_xml_space();
        let ct = if is_footnote {
            "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
        } else {
            "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"
        };
        let rel_type = if is_footnote {
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
        } else {
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"
        };
        out_pkg.write_xml(&orig_part, &orig_doc);
        out_pkg.set_content_type_override(&orig_part, ct)?;
        let mut rels = out_pkg.relationships(out_main);
        let rid = out_pkg.allocate_rel_id(out_main);
        rels.push(Relationship {
            id: rid,
            rel_type: rel_type.to_string(),
            target: relative_target(out_main, &orig_part),
            external: false,
        });
        out_pkg.set_relationships(out_main, &rels);
        let new_link_rels = std::mem::take(&mut ctx.new_link_rels_to_add);
        add_new_link_rels(out_pkg, &orig_part, &new_link_rels);
        return Ok(HashMap::new());
    };

    let mut orig_doc = orig_pkg.parse_xml(&orig_part)?;
    let mut mod_doc = out_pkg.parse_xml(&mod_part)?;
    let orig_ns = element_ns_map(&orig_doc.root);
    remap_conflicting_prefixes(&mut orig_doc.root, &orig_ns, &mut mod_doc.root);
    let prefix = mod_doc.word_prefix().unwrap_or_else(|| "w".to_string());
    let mut ids = IdGen::new(date, &prefix);
    ids.seed_from_doc(&mod_doc);

    let orig_notes = collect_note_map(&orig_doc, note_tag);
    let mod_notes = collect_note_map(&mod_doc, note_tag);
    let orig_rels = rel_info_map(orig_pkg, &orig_part);
    let mod_rels = rel_info_map(out_pkg, &mod_part);
    let orig_hashes = orig_pkg.media_hash_map(&orig_part);
    let mod_hashes = out_pkg.media_hash_map(&mod_part);
    let used_rel_ids: HashSet<String> = mod_rels.keys().cloned().collect();

    let mut ctx = DiffContext::new(
        orig_styles,
        mod_styles,
        &orig_rels,
        &mod_rels,
        &orig_hashes,
        &mod_hashes,
        num_id_map,
        used_rel_ids,
        orig_part.clone(),
    );

    // Build matched/inserted/deleted note actions from reference pairs collected during body/hf diff.
    let mut matched_mod_to_orig: HashMap<String, String> = HashMap::new();
    let mut inserted_mod: HashSet<String> = HashSet::new();
    let mut deleted_orig: Vec<String> = Vec::new();
    for (oid, mid) in pairs {
        match (oid, mid) {
            (Some(o), Some(m)) => {
                matched_mod_to_orig.entry(m.clone()).or_insert_with(|| o.clone());
            }
            (None, Some(m)) => {
                inserted_mod.insert(m.clone());
            }
            (Some(o), None) => {
                if !deleted_orig.contains(o) {
                    deleted_orig.push(o.clone());
                }
            }
            (None, None) => {}
        }
    }

    let matched_orig_ids: HashSet<String> = matched_mod_to_orig.values().cloned().collect();
    deleted_orig.retain(|oid| !matched_orig_ids.contains(oid));

    // Fallback for notes matched by identical id when no body pair was seen.
    for (mid, mel) in &mod_notes {
        if is_special_note(mel) || matched_mod_to_orig.contains_key(mid) || inserted_mod.contains(mid) {
            continue;
        }
        if orig_notes.contains_key(mid) {
            matched_mod_to_orig.insert(mid.clone(), mid.clone());
        }
    }

    let mut new_children: Vec<XmlNode> = Vec::new();
    let mut used_ids: HashSet<i64> = mod_notes
        .keys()
        .filter_map(|k| k.parse::<i64>().ok())
        .collect();

    for node in &mod_doc.root.children {
        let XmlNode::Element(el) = node else {
            new_children.push(node.clone());
            continue;
        };
        if el.local() != note_tag {
            new_children.push(node.clone());
            continue;
        }
        let nid = el.get_w_attr("id").unwrap_or("").to_string();
        if is_special_note(el) {
            // Diff separator / continuationSeparator / continuationNotice by w:type!
            let ntype = el.get_w_attr("type").unwrap_or("");
            if let Some(o_sep) = orig_notes.values().find(|on| on.get_w_attr("type") == Some(ntype)) {
                let mut updated = el.clone();
                updated.children = diff_blocks(&o_sep.children, &el.children, &mut ctx, &mut ids)?;
                new_children.push(XmlNode::Element(updated));
            } else {
                new_children.push(XmlNode::Element(el.clone()));
            }
            continue;
        }

        if let Some(oid) = matched_mod_to_orig.get(&nid) {
            if let Some(o_note) = orig_notes.get(oid) {
                let mut updated = el.clone();
                updated.children = diff_blocks(&o_note.children, &el.children, &mut ctx, &mut ids)?;
                new_children.push(XmlNode::Element(updated));
                continue;
            }
        }
        if inserted_mod.contains(&nid) {
            let mut updated = el.clone();
            let mut kids = Vec::new();
            for c in el.child_elements() {
                match c.local() {
                    "p" => kids.push(XmlNode::Element(mark_whole_paragraph(
                        c,
                        ChangeMode::Insert,
                        &mut ctx,
                        &mut ids,
                        false,
                    ))),
                    "tbl" => kids.push(XmlNode::Element(crate::diff::table::mark_whole_table(
                        c,
                        ChangeMode::Insert,
                        &mut ctx,
                        &mut ids,
                        false,
                    )?)),
                    "sdt" => kids.push(XmlNode::Element(mark_whole_sdt(
                        c,
                        ChangeMode::Insert,
                        &mut ctx,
                        &mut ids,
                        false,
                    )?)),
                    _ => kids.push(XmlNode::Element(c.clone())),
                }
            }
            updated.children = kids;
            new_children.push(XmlNode::Element(updated));
            continue;
        }
        new_children.push(XmlNode::Element(el.clone()));
    }

    // Append any truly deleted notes (with deleted content so Accept All drops them and Reject All restores them).
    for oid in deleted_orig {
        let Some(o_note) = orig_notes.get(&oid) else {
            continue;
        };
        if is_special_note(o_note) {
            continue;
        }
        let target_id = if mod_notes.contains_key(&oid) {
            ctx.next_free_note_id(is_footnote, &mut used_ids, &oid)
        } else {
            if let Ok(n) = oid.parse::<i64>() {
                used_ids.insert(n);
            }
            oid.clone()
        };
        let mut del_note = XmlElement::new(o_note.tag.clone());
        del_note.attrs = o_note.attrs.clone();
        del_note.set_attr(ids.qn("id"), target_id);
        let mut kids = Vec::new();
        for c in o_note.child_elements() {
            match c.local() {
                "p" => kids.push(XmlNode::Element(mark_whole_paragraph(
                    c,
                    ChangeMode::Delete,
                    &mut ctx,
                    &mut ids,
                    true,
                ))),
                "tbl" => kids.push(XmlNode::Element(crate::diff::table::mark_whole_table(
                    c,
                    ChangeMode::Delete,
                    &mut ctx,
                    &mut ids,
                    true,
                )?)),
                "sdt" => kids.push(XmlNode::Element(mark_whole_sdt(
                    c,
                    ChangeMode::Delete,
                    &mut ctx,
                    &mut ids,
                    true,
                )?)),
                _ => kids.push(XmlNode::Element(c.clone())),
            }
        }
        del_note.children = kids;
        new_children.push(XmlNode::Element(del_note));
    }

    mod_doc.root.children = new_children;
    mod_doc.normalize_xml_space();
    carry_over_namespaces(&orig_doc.root, &mut mod_doc.root);
    let new_link_rels = std::mem::take(&mut ctx.new_link_rels_to_add);
    let remap = if is_footnote {
        std::mem::take(&mut ctx.orig_footnote_remap)
    } else {
        std::mem::take(&mut ctx.orig_endnote_remap)
    };
    out_pkg.write_xml(&mod_part, &mod_doc);
    add_new_link_rels(out_pkg, &mod_part, &new_link_rels);
    import_deleted_resources(out_pkg, &mod_part, orig_pkg, &orig_part, &mut mod_doc.root, false)?;
    carry_over_namespaces(&orig_doc.root, &mut mod_doc.root);
    dedup_doc_pr_ids(&mut mod_doc.root);
    out_pkg.write_xml(&mod_part, &mod_doc);

    Ok(remap)
}

fn find_sect_pr_mut(doc: &mut XmlDoc, target_idx: usize) -> Option<&mut XmlElement> {
    let body = doc.root.first_child_mut("body")?;
    let mut cur = 0usize;
    for node in &mut body.children {
        if let XmlNode::Element(el) = node {
            if el.local() == "p" {
                let has_sp = el
                    .first_child("pPr")
                    .and_then(|p| p.first_child("sectPr"))
                    .is_some();
                if has_sp {
                    if cur == target_idx {
                        return el
                            .first_child_mut("pPr")
                            .and_then(|p| p.first_child_mut("sectPr"));
                    }
                    cur += 1;
                }
            } else if el.local() == "sectPr" {
                if cur == target_idx {
                    return Some(el);
                }
                cur += 1;
            }
        }
    }
    None
}

/// Main multi-story comparison entry point.
pub fn compare_docx(
    original: &[u8],
    modified: &[u8],
    options: Option<&CompareOptions>,
) -> Result<Vec<u8>, String> {
    let mut orig_pkg = DocxPackage::from_bytes(original)?;
    let mut mod_pkg = DocxPackage::from_bytes(modified)?;

    // 1. Accept any pre-existing tracked changes in both uploads.
    accept_tracked_changes_in_package(&mut orig_pkg)?;
    accept_tracked_changes_in_package(&mut mod_pkg)?;

    // 2. Normalize inherited xml:space="preserve" on all Word XML parts (trimming unmarked boundary spaces).
    orig_pkg.normalize_all_xml_space()?;
    mod_pkg.normalize_all_xml_space()?;

    let orig_main = orig_pkg.main_document_part()?;
    let mod_main = mod_pkg.main_document_part()?;

    // 3. Base output package on accepted modified document (preserves all themes/media/fonts/etc.).
    let mut out_pkg = mod_pkg.clone();
    let orig_styles = StyleSheet::from_package(&orig_pkg, &orig_main);
    let mod_styles = StyleSheet::from_package(&mod_pkg, &mod_main);
    let date = options.and_then(|o| o.date.as_deref());

    // 4. Merge numbering definitions so cross-document numId collisions never corrupt surviving lists.
    let num_id_map = merge_numbering_for_original(&orig_pkg, &orig_main, &mut out_pkg, &mod_main)?;

    // 5. Diff main document body.
    let mut orig_doc = orig_pkg.parse_xml(&orig_main)?;
    let mut mod_doc = out_pkg.parse_xml(&mod_main)?;
    let orig_doc_ns = element_ns_map(&orig_doc.root);
    if let Some(orig_body_mut) = orig_doc.root.first_child_mut("body") {
        remap_conflicting_prefixes(orig_body_mut, &orig_doc_ns, &mut mod_doc.root);
    }
    let prefix = mod_doc.word_prefix().unwrap_or_else(|| "w".to_string());
    if mod_doc.word_prefix().is_none() {
        mod_doc.ensure_xmlns("w", W_NS);
    }

    let mut body_ids = IdGen::new(date, &prefix);
    body_ids.seed_from_doc(&mod_doc);

    let orig_body_rels = rel_info_map(&orig_pkg, &orig_main);
    let mod_body_rels = rel_info_map(&mod_pkg, &mod_main);
    let orig_body_hashes = orig_pkg.media_hash_map(&orig_main);
    let mod_body_hashes = mod_pkg.media_hash_map(&mod_main);
    let body_used_rels: HashSet<String> = mod_body_rels.keys().cloned().collect();

    let mut body_ctx = DiffContext::new(
        &orig_styles,
        &mod_styles,
        &orig_body_rels,
        &mod_body_rels,
        &orig_body_hashes,
        &mod_body_hashes,
        &num_id_map,
        body_used_rels,
        orig_main.clone(),
    );

    if let (Some(orig_body), Some(mod_body)) = (
        orig_doc.root.first_child("body"),
        mod_doc.root.first_child("body").cloned(),
    ) {
        let diffed_body_children =
            diff_blocks(&orig_body.children, &mod_body.children, &mut body_ctx, &mut body_ids)?;
        if let Some(target_body) = mod_doc.root.first_child_mut("body") {
            target_body.children = diffed_body_children;
        }
    }

    mod_doc.normalize_xml_space();
    carry_over_namespaces(&orig_doc.root, &mut mod_doc.root);
    let mut footnote_pairs = std::mem::take(&mut body_ctx.footnote_pairs);
    let mut endnote_pairs = std::mem::take(&mut body_ctx.endnote_pairs);
    let body_new_links = std::mem::take(&mut body_ctx.new_link_rels_to_add);
    out_pkg.write_xml(&mod_main, &mod_doc);
    add_new_link_rels(&mut out_pkg, &mod_main, &body_new_links);
    import_deleted_resources(&mut out_pkg, &mod_main, &orig_pkg, &orig_main, &mut mod_doc.root, false)?;
    carry_over_namespaces(&orig_doc.root, &mut mod_doc.root);
    dedup_doc_pr_ids(&mut mod_doc.root);
    out_pkg.write_xml(&mod_main, &mod_doc);

    // 6. Section-aware header & footer diffing (visits BOTH modified and removed original slots).
    let orig_sections = collect_sect_hf_parts(&orig_doc, &orig_pkg, &orig_main);
    let mod_sections = collect_sect_hf_parts(&mod_doc, &out_pkg, &mod_main);
    let mut diffed_hf: HashSet<String> = HashSet::new();
    let mut ref_parts: Vec<String> = vec![mod_main.clone()];

    for (sec_idx, m_map) in mod_sections.iter().enumerate() {
        let o_map = orig_sections.get(sec_idx).or_else(|| orig_sections.last());
        for (slot, m_part) in m_map {
            if !diffed_hf.insert(m_part.clone()) {
                continue;
            }
            ref_parts.push(m_part.clone());
            let Ok(mut m_hf) = out_pkg.parse_xml(m_part) else {
                continue;
            };
            let hf_prefix = m_hf.word_prefix().unwrap_or_else(|| "w".to_string());
            let mut hf_ids = IdGen::new(date, &hf_prefix);
            hf_ids.seed_from_doc(&m_hf);
            let m_hf_rels = rel_info_map(&out_pkg, m_part);
            let m_hf_hashes = out_pkg.media_hash_map(m_part);
            let hf_used_rels: HashSet<String> = m_hf_rels.keys().cloned().collect();

            if let Some(o_part) = o_map.and_then(|m| m.get(slot)) {
                let Ok(mut o_hf) = orig_pkg.parse_xml(o_part) else {
                    continue;
                };
                let o_hf_ns = element_ns_map(&o_hf.root);
                remap_conflicting_prefixes(&mut o_hf.root, &o_hf_ns, &mut m_hf.root);
                let o_hf_rels = rel_info_map(&orig_pkg, o_part);
                let o_hf_hashes = orig_pkg.media_hash_map(o_part);
                let mut hf_ctx = DiffContext::new(
                    &orig_styles,
                    &mod_styles,
                    &o_hf_rels,
                    &m_hf_rels,
                    &o_hf_hashes,
                    &m_hf_hashes,
                    &num_id_map,
                    hf_used_rels,
                    o_part.clone(),
                );
                m_hf.root.children =
                    diff_blocks(&o_hf.root.children, &m_hf.root.children, &mut hf_ctx, &mut hf_ids)?;
                m_hf.normalize_xml_space();
                carry_over_namespaces(&o_hf.root, &mut m_hf.root);
                footnote_pairs.extend(hf_ctx.footnote_pairs);
                endnote_pairs.extend(hf_ctx.endnote_pairs);
                let hf_new_links = std::mem::take(&mut hf_ctx.new_link_rels_to_add);
                out_pkg.write_xml(m_part, &m_hf);
                add_new_link_rels(&mut out_pkg, m_part, &hf_new_links);
                import_deleted_resources(&mut out_pkg, m_part, &orig_pkg, o_part, &mut m_hf.root, false)?;
                carry_over_namespaces(&o_hf.root, &mut m_hf.root);
                dedup_doc_pr_ids(&mut m_hf.root);
                out_pkg.write_xml(m_part, &m_hf);
            } else {
                // Header/footer slot exists only in modified: mark all blocks as inserted.
                let empty_rels = HashMap::new();
                let empty_hashes = HashMap::new();
                let mut hf_ctx = DiffContext::new(
                    &orig_styles,
                    &mod_styles,
                    &empty_rels,
                    &m_hf_rels,
                    &empty_hashes,
                    &m_hf_hashes,
                    &num_id_map,
                    hf_used_rels,
                    String::new(),
                );
                let mut kids = Vec::new();
                for node in &m_hf.root.children {
                    match node {
                        XmlNode::Element(el) if el.local() == "p" => {
                            kids.push(XmlNode::Element(mark_whole_paragraph(
                                el,
                                ChangeMode::Insert,
                                &mut hf_ctx,
                                &mut hf_ids,
                                false,
                            )));
                        }
                        XmlNode::Element(el) if el.local() == "tbl" => {
                            kids.push(XmlNode::Element(crate::diff::table::mark_whole_table(
                                el,
                                ChangeMode::Insert,
                                &mut hf_ctx,
                                &mut hf_ids,
                                false,
                            )?));
                        }
                        XmlNode::Element(el) if el.local() == "sdt" => {
                            kids.push(XmlNode::Element(mark_whole_sdt(
                                el,
                                ChangeMode::Insert,
                                &mut hf_ctx,
                                &mut hf_ids,
                                false,
                            )?));
                        }
                        other => kids.push(other.clone()),
                    }
                }
                m_hf.root.children = kids;
                m_hf.normalize_xml_space();
                out_pkg.write_xml(m_part, &m_hf);
            }
        }
    }

    // 6b. Visit headers/footers present ONLY in original (removed in modified): copy with all content marked deleted.
    let mut deleted_hf_rid_by_orig_part: HashMap<String, String> = HashMap::new();
    let mut mod_doc_changed = false;
    for (sec_idx, o_map) in orig_sections.iter().enumerate() {
        let Some(m_idx) = (if sec_idx < mod_sections.len() {
            Some(sec_idx)
        } else {
            mod_sections.len().checked_sub(1)
        }) else {
            continue;
        };
        let m_map = &mod_sections[m_idx];
        for (slot, o_part) in o_map {
            if m_map.contains_key(slot) {
                continue;
            }
            let ref_tag = if slot.kind == "header" {
                "headerReference"
            } else {
                "footerReference"
            };
            let slot_already_present = match find_sect_pr_mut(&mut mod_doc, m_idx) {
                None => true,
                Some(sect_pr) => sect_pr.child_elements().any(|c| {
                    c.local() == ref_tag
                        && c.get_w_attr("type").unwrap_or("default") == slot.hf_type
                }),
            };
            if slot_already_present {
                continue;
            }
            let new_rid = if let Some(existing_rid) = deleted_hf_rid_by_orig_part.get(o_part) {
                existing_rid.clone()
            } else {
                let Ok(mut o_hf) = orig_pkg.parse_xml(o_part) else {
                    continue;
                };
                let hf_prefix = o_hf.word_prefix().unwrap_or_else(|| "w".to_string());
                let mut hf_ids = IdGen::new(date, &hf_prefix);
                hf_ids.seed_from_doc(&o_hf);
                let o_hf_rels = rel_info_map(&orig_pkg, o_part);
                let o_hf_hashes = orig_pkg.media_hash_map(o_part);
                let empty_rels = HashMap::new();
                let empty_hashes = HashMap::new();
                let mut hf_ctx = DiffContext::new(
                    &orig_styles,
                    &mod_styles,
                    &o_hf_rels,
                    &empty_rels,
                    &o_hf_hashes,
                    &empty_hashes,
                    &num_id_map,
                    HashSet::new(),
                    o_part.clone(),
                );
                let mut kids = Vec::new();
                for node in &o_hf.root.children {
                    match node {
                        XmlNode::Element(el) if el.local() == "p" => {
                            kids.push(XmlNode::Element(mark_whole_paragraph(
                                el,
                                ChangeMode::Delete,
                                &mut hf_ctx,
                                &mut hf_ids,
                                true,
                            )));
                        }
                        XmlNode::Element(el) if el.local() == "tbl" => {
                            kids.push(XmlNode::Element(crate::diff::table::mark_whole_table(
                                el,
                                ChangeMode::Delete,
                                &mut hf_ctx,
                                &mut hf_ids,
                                true,
                            )?));
                        }
                        XmlNode::Element(el) if el.local() == "sdt" => {
                            kids.push(XmlNode::Element(mark_whole_sdt(
                                el,
                                ChangeMode::Delete,
                                &mut hf_ctx,
                                &mut hf_ids,
                                true,
                            )?));
                        }
                        other => kids.push(other.clone()),
                    }
                }
                o_hf.root.children = kids;
                o_hf.normalize_xml_space();
                let dest_part = out_pkg.unique_part_name(o_part);
                let ct = if slot.kind == "header" {
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
                } else {
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
                };
                let rel_type = if slot.kind == "header" {
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
                } else {
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
                };
                out_pkg.write_xml(&dest_part, &o_hf);
                out_pkg.set_content_type_override(&dest_part, ct)?;
                let hf_new_links = std::mem::take(&mut hf_ctx.new_link_rels_to_add);
                add_new_link_rels(&mut out_pkg, &dest_part, &hf_new_links);
                import_deleted_resources(&mut out_pkg, &dest_part, &orig_pkg, o_part, &mut o_hf.root, false)?;
                out_pkg.write_xml(&dest_part, &o_hf);
                ref_parts.push(dest_part.clone());
                footnote_pairs.extend(hf_ctx.footnote_pairs);
                endnote_pairs.extend(hf_ctx.endnote_pairs);

                let mut main_rels = out_pkg.relationships(&mod_main);
                let rid = out_pkg.allocate_rel_id(&mod_main);
                main_rels.push(Relationship {
                    id: rid.clone(),
                    rel_type: rel_type.to_string(),
                    target: relative_target(&mod_main, &dest_part),
                    external: false,
                });
                out_pkg.set_relationships(&mod_main, &main_rels);
                deleted_hf_rid_by_orig_part.insert(o_part.clone(), rid.clone());
                rid
            };

            mod_doc.ensure_xmlns("r", R_NS);
            if let Some(sect_pr) = find_sect_pr_mut(&mut mod_doc, m_idx) {
                let mut ref_el = XmlElement::w(&prefix, ref_tag);
                ref_el.set_attr(format!("{prefix}:type"), &slot.hf_type);
                ref_el.set_attr("r:id", &new_rid);
                insert_sectpr_child(sect_pr, ref_el);
                mod_doc_changed = true;
            }
        }
    }
    if mod_doc_changed {
        out_pkg.write_xml(&mod_main, &mod_doc);
    }

    // 7. Footnotes & endnotes (including separator / continuationSeparator / continuationNotice).
    let fn_remap = diff_notes_part(
        true,
        &orig_pkg,
        &orig_main,
        &mut out_pkg,
        &mod_main,
        &orig_styles,
        &mod_styles,
        &num_id_map,
        &footnote_pairs,
        date,
    )?;
    rewrite_deleted_note_refs(&mut out_pkg, &ref_parts, "footnoteReference", &fn_remap)?;

    let en_remap = diff_notes_part(
        false,
        &orig_pkg,
        &orig_main,
        &mut out_pkg,
        &mod_main,
        &orig_styles,
        &mod_styles,
        &num_id_map,
        &endnote_pairs,
        date,
    )?;
    rewrite_deleted_note_refs(&mut out_pkg, &ref_parts, "endnoteReference", &en_remap)?;

    // 8. Drop any unreferenced header/footer parts cleanly.
    drop_unused_hf_parts(&mut out_pkg, &mod_main)?;

    out_pkg.to_bytes()
}
