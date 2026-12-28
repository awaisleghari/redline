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
use std::collections::{BTreeMap, BTreeSet};

fn rel_info_map(pkg: &DocxPackage, part: &str) -> BTreeMap<String, RelInfo> {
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
    let existing: BTreeSet<String> = rels.iter().map(|r| r.id.clone()).collect();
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
            let expected_suffix = format!("/{kind}");
            if let Some(rid) = c.get_r_attr("id") {
                if let Some(info) = rels.get(rid) {
                    if !info.external && info.rel_type.ends_with(&expected_suffix) {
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

fn collect_referenced_hf_parts(doc: &XmlDoc, pkg: &DocxPackage, main_part: &str) -> BTreeSet<String> {
    let mut used = BTreeSet::new();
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
    fn collect_live_ids(el: &XmlElement, in_del: bool, used: &mut BTreeSet<u64>) {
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
        used: &mut BTreeSet<u64>,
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
    let mut used = BTreeSet::new();
    collect_live_ids(root, false, &mut used);
    let mut next_free = used.iter().copied().max().unwrap_or(0).saturating_add(1).max(1);
    rewrite_colliding_ids(root, false, &mut used, &mut next_free);
    dedup_vml_shape_ids(root);
    dedup_bookmark_ids(root);
}

fn is_vml_id_element(el: &XmlElement) -> bool {
    el.prefix() == "v"
        && matches!(
            el.local(),
            "shape"
                | "group"
                | "rect"
                | "oval"
                | "line"
                | "polyline"
                | "roundrect"
                | "arc"
                | "curve"
                | "image"
        )
}

/// Keep VML `v:shapetype` definitions available in BOTH Accept All and Reject All views,
/// rename colliding VML shape `id` attributes inside `w:del`/`w:moveFrom`/`w:moveTo` (syncing
/// `o:OLEObject/@ShapeID`), and prune redundant duplicate `v:shapetype` definitions inside
/// tracked changes when an unchanged copy exists (so cross-pict `v:shape/@type="#..."`
/// references stay valid without duplicate IDs).
fn dedup_vml_shape_ids(root: &mut XmlElement) {
    struct VmlState {
        all_defs: BTreeMap<String, XmlElement>,
        unchanged_defs: BTreeSet<String>,
        acc_defs: BTreeSet<String>,
        rej_defs: BTreeSet<String>,
        acc_used: BTreeSet<String>,
        rej_used: BTreeSet<String>,
        used_shapes: BTreeSet<String>,
    }

    fn view_flags(el: &XmlElement, in_acc: bool, in_rej: bool) -> (bool, bool) {
        let local = el.local();
        let mut na = in_acc;
        let mut nr = in_rej;
        match local {
            "ins" | "moveTo" => nr = false,
            "del" | "moveFrom" => na = false,
            "tr" => {
                if let Some(trpr) = el.first_child("trPr") {
                    if trpr.first_child("ins").is_some() {
                        nr = false;
                    }
                    if trpr.first_child("del").is_some() {
                        na = false;
                    }
                }
            }
            "tc" => {
                if let Some(tcpr) = el.first_child("tcPr") {
                    if tcpr.first_child("cellIns").is_some() {
                        nr = false;
                    }
                    if tcpr.first_child("cellDel").is_some() {
                        na = false;
                    }
                }
            }
            _ => {}
        }
        (na, nr)
    }

    fn collect_vml(
        el: &XmlElement,
        in_chg: bool,
        in_acc: bool,
        in_rej: bool,
        st: &mut VmlState,
    ) {
        let local = el.local();
        let next_chg = in_chg || matches!(local, "del" | "moveFrom" | "moveTo");
        let (next_acc, next_rej) = view_flags(el, in_acc, in_rej);
        if !next_chg && is_vml_id_element(el) {
            if let Some(id) = el.get_attr("id").filter(|s| !s.is_empty()) {
                st.used_shapes.insert(id.to_string());
            }
        }
        if local == "shapetype" {
            if let Some(id) = el.get_attr("id").filter(|s| !s.is_empty()) {
                st.all_defs.entry(id.to_string()).or_insert_with(|| el.clone());
                if next_acc {
                    st.acc_defs.insert(id.to_string());
                }
                if next_rej {
                    st.rej_defs.insert(id.to_string());
                }
                if next_acc && next_rej {
                    st.unchanged_defs.insert(id.to_string());
                }
            }
        }
        if el.prefix() == "v" {
            if let Some(ty) = el.get_attr("type").and_then(|s| s.strip_prefix('#')).filter(|s| !s.is_empty()) {
                if next_acc {
                    st.acc_used.insert(ty.to_string());
                }
                if next_rej {
                    st.rej_used.insert(ty.to_string());
                }
            }
        }
        for c in el.child_elements() {
            collect_vml(c, next_chg, next_acc, next_rej, st);
        }
    }

    fn insert_into_holder(holder: &mut XmlElement, defs: &[XmlElement]) {
        let existing: BTreeSet<String> = holder
            .child_elements()
            .filter(|c| c.local() == "shapetype")
            .filter_map(|c| c.get_attr("id").map(String::from))
            .collect();
        let insert_at = holder
            .children
            .iter()
            .position(|n| matches!(n, XmlNode::Element(e) if e.prefix() == "v"))
            .unwrap_or(0);
        let mut offset = 0usize;
        for def in defs {
            let Some(id) = def.get_attr("id") else {
                continue;
            };
            if existing.contains(id) {
                continue;
            }
            holder
                .children
                .insert(insert_at + offset, XmlNode::Element(def.clone()));
            offset += 1;
        }
    }

    fn insert_first_matching(
        el: &mut XmlElement,
        in_acc: bool,
        in_rej: bool,
        want_tag: &str,
        require_acc: bool,
        require_rej: bool,
        defs: &[XmlElement],
    ) -> bool {
        let (next_acc, next_rej) = view_flags(el, in_acc, in_rej);
        if el.local() == want_tag
            && (!require_acc || next_acc)
            && (!require_rej || next_rej)
        {
            insert_into_holder(el, defs);
            return true;
        }
        for c in el.child_elements_mut() {
            if insert_first_matching(c, next_acc, next_rej, want_tag, require_acc, require_rej, defs) {
                return true;
            }
        }
        false
    }

    fn alloc_unique(base: &str, used: &mut BTreeSet<String>) -> String {
        let mut n = 1usize;
        loop {
            let cand = format!("{base}_r{n}");
            if used.insert(cand.clone()) {
                return cand;
            }
            n += 1;
        }
    }

    fn update_shape_refs(el: &mut XmlElement, shape_renames: &BTreeMap<String, String>) {
        if el.local() == "OLEObject" {
            if let Some(sid) = el.get_attr("ShapeID").map(String::from) {
                if let Some(new_id) = shape_renames.get(&sid) {
                    el.set_attr("ShapeID", new_id);
                }
            }
        }
        for c in el.child_elements_mut() {
            update_shape_refs(c, shape_renames);
        }
    }

    fn visit_pict(
        node: &mut XmlElement,
        rename_shapes: bool,
        prune_shapetypes: bool,
        used: &mut BTreeSet<String>,
        unchanged_defs: &BTreeSet<String>,
        shape_renames: &mut BTreeMap<String, String>,
    ) {
        if rename_shapes && is_vml_id_element(node) {
            if let Some(id) = node.get_attr("id").map(String::from).filter(|s| !s.is_empty()) {
                if !used.insert(id.clone()) {
                    let new_id = alloc_unique(&id, used);
                    shape_renames.insert(id, new_id.clone());
                    node.set_attr("id", new_id);
                }
            }
        }
        let old = std::mem::take(&mut node.children);
        for mut child in old {
            if let XmlNode::Element(ref mut cel) = child {
                if prune_shapetypes && cel.local() == "shapetype" {
                    if let Some(id) = cel.get_attr("id").filter(|s| !s.is_empty()) {
                        if unchanged_defs.contains(id) {
                            continue;
                        }
                    }
                }
                visit_pict(
                    cel,
                    rename_shapes,
                    prune_shapetypes,
                    used,
                    unchanged_defs,
                    shape_renames,
                );
            }
            node.children.push(child);
        }
    }

    fn rewrite_vml(
        el: &mut XmlElement,
        in_chg: bool,
        in_acc: bool,
        in_rej: bool,
        used: &mut BTreeSet<String>,
        unchanged_defs: &BTreeSet<String>,
    ) {
        let local = el.local();
        let next_chg = in_chg || matches!(local, "del" | "moveFrom" | "moveTo");
        let (next_acc, next_rej) = view_flags(el, in_acc, in_rej);
        if matches!(local, "pict" | "object") {
            let prune = !(next_acc && next_rej);
            if next_chg || prune {
                let mut shape_renames: BTreeMap<String, String> = BTreeMap::new();
                visit_pict(el, next_chg, prune, used, unchanged_defs, &mut shape_renames);
                if !shape_renames.is_empty() {
                    update_shape_refs(el, &shape_renames);
                }
                return;
            }
        }
        for c in el.child_elements_mut() {
            rewrite_vml(c, next_chg, next_acc, next_rej, used, unchanged_defs);
        }
    }

    // Pass 1: collect all shapetype defs/uses across Accept All and Reject All views.
    let mut st = VmlState {
        all_defs: BTreeMap::new(),
        unchanged_defs: BTreeSet::new(),
        acc_defs: BTreeSet::new(),
        rej_defs: BTreeSet::new(),
        acc_used: BTreeSet::new(),
        rej_used: BTreeSet::new(),
        used_shapes: BTreeSet::new(),
    };
    collect_vml(root, false, true, true, &mut st);

    // Pass 2: ensure every used shapetype exists in both views (prefer an unchanged holder).
    let mut missing_union: BTreeSet<String> = BTreeSet::new();
    for id in st.rej_used.difference(&st.rej_defs) {
        if st.all_defs.contains_key(id) {
            missing_union.insert(id.clone());
        }
    }
    for id in st.acc_used.difference(&st.acc_defs) {
        if st.all_defs.contains_key(id) {
            missing_union.insert(id.clone());
        }
    }
    if !missing_union.is_empty() {
        let defs_both: Vec<XmlElement> = missing_union
            .iter()
            .filter_map(|id| st.all_defs.get(id).cloned())
            .collect();
        let inserted_both = insert_first_matching(root, true, true, "pict", true, true, &defs_both)
            || insert_first_matching(root, true, true, "object", true, true, &defs_both);
        if inserted_both {
            for id in &missing_union {
                st.unchanged_defs.insert(id.clone());
                st.acc_defs.insert(id.clone());
                st.rej_defs.insert(id.clone());
            }
        } else {
            let still_rej: Vec<XmlElement> = st
                .rej_used
                .difference(&st.rej_defs)
                .filter_map(|id| st.all_defs.get(id).cloned())
                .collect();
            if !still_rej.is_empty() {
                let _ = insert_first_matching(root, true, true, "pict", false, true, &still_rej)
                    || insert_first_matching(root, true, true, "object", false, true, &still_rej);
            }
            let still_acc: Vec<XmlElement> = st
                .acc_used
                .difference(&st.acc_defs)
                .filter_map(|id| st.all_defs.get(id).cloned())
                .collect();
            if !still_acc.is_empty() {
                let _ = insert_first_matching(root, true, true, "pict", true, false, &still_acc)
                    || insert_first_matching(root, true, true, "object", true, false, &still_acc);
            }
        }
    }

    // Pass 3: rename colliding deleted/moved shape IDs and prune redundant tracked-change shapetypes.
    rewrite_vml(root, false, true, true, &mut st.used_shapes, &st.unchanged_defs);
}

/// Renumber colliding `w:bookmarkStart`/`w:bookmarkEnd` `w:id` pairs inside `w:del`/`w:moveFrom`
/// (e.g. inside deleted text boxes) so they never duplicate live modified bookmark IDs.
fn dedup_bookmark_ids(root: &mut XmlElement) {
    fn collect_live_bm(el: &XmlElement, in_del: bool, used: &mut BTreeSet<u64>) {
        let local = el.local();
        let next_del = in_del || matches!(local, "del" | "moveFrom");
        if !next_del && matches!(local, "bookmarkStart" | "bookmarkEnd") {
            if let Some(id) = el.get_w_attr("id").and_then(|s| s.parse::<u64>().ok()) {
                used.insert(id);
            }
        }
        for c in el.child_elements() {
            collect_live_bm(c, next_del, used);
        }
    }
    fn rewrite_bm(
        el: &mut XmlElement,
        in_del: bool,
        used: &mut BTreeSet<u64>,
        next_free: &mut u64,
        remap: &mut BTreeMap<String, String>,
    ) {
        let local = el.local();
        let next_del = in_del || matches!(local, "del" | "moveFrom");
        if next_del && matches!(local, "bookmarkStart" | "bookmarkEnd") {
            if let Some(id_str) = el.get_w_attr("id").map(String::from) {
                let new_id = if let Some(existing) = remap.get(&id_str) {
                    existing.clone()
                } else if id_str.parse::<u64>().is_ok_and(|n| used.contains(&n)) {
                    while used.contains(next_free) {
                        *next_free = next_free.saturating_add(1);
                    }
                    let assigned = *next_free;
                    used.insert(assigned);
                    *next_free = next_free.saturating_add(1);
                    let s = assigned.to_string();
                    remap.insert(id_str, s.clone());
                    s
                } else {
                    if let Ok(n) = id_str.parse::<u64>() {
                        used.insert(n);
                    }
                    id_str
                };
                if let Some((k, _)) = el.attrs.iter().find(|(k, _)| k.ends_with(":id") || k == "id").cloned() {
                    el.set_attr(k, new_id);
                }
            }
        }
        for c in el.child_elements_mut() {
            rewrite_bm(c, next_del, used, next_free, remap);
        }
    }
    let mut used = BTreeSet::new();
    collect_live_bm(root, false, &mut used);
    let mut next_free = used.iter().copied().max().unwrap_or(0).saturating_add(1).max(1);
    let mut remap = BTreeMap::new();
    rewrite_bm(root, false, &mut used, &mut next_free, &mut remap);
}

fn rewrite_deleted_note_refs_in_el(
    el: &mut XmlElement,
    ref_local: &str,
    remap: &BTreeMap<String, String>,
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
    remap: &BTreeMap<String, String>,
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

fn note_has_content(el: &XmlElement) -> bool {
    if !el.word_text().is_empty() {
        return true;
    }
    fn has_rich_content(e: &XmlElement) -> bool {
        if matches!(e.local(), "tbl" | "drawing" | "pict" | "object" | "txbxContent") {
            return true;
        }
        e.child_elements().any(has_rich_content)
    }
    el.child_elements().any(has_rich_content)
}

#[allow(clippy::too_many_arguments)]
fn mark_note_children(
    el: &XmlElement,
    mode: ChangeMode,
    is_orig: bool,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Result<Vec<XmlNode>, String> {
    let mut kids = Vec::new();
    for c in el.child_elements() {
        match c.local() {
            "p" => kids.push(XmlNode::Element(mark_whole_paragraph(
                c, mode, ctx, ids, is_orig,
            ))),
            "tbl" => kids.push(XmlNode::Element(crate::diff::table::mark_whole_table(
                c, mode, ctx, ids, is_orig,
            )?)),
            "sdt" => {
                let marked = mark_whole_sdt(c, mode, ctx, ids, is_orig)?;
                kids.extend(crate::diff::inline::emit_tracked_sdt(marked, mode, ids));
            }
            _ => kids.push(XmlNode::Element(c.clone())),
        }
    }
    Ok(kids)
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
    num_id_map: &BTreeMap<String, String>,
    pairs: &[(Option<String>, Option<String>)],
    move_from_ids: &BTreeSet<String>,
    date: Option<&str>,
) -> Result<BTreeMap<String, String>, String> {
    let rel_suffix = if is_footnote { "footnotes" } else { "endnotes" };
    let note_tag = if is_footnote { "footnote" } else { "endnote" };
    let orig_part = note_part_of(orig_pkg, orig_main, rel_suffix);
    let mod_part = note_part_of(out_pkg, out_main, rel_suffix);

    let (orig_part, mod_part) = match (orig_part, mod_part) {
        (None, None) => return Ok(BTreeMap::new()),
        (None, Some(mod_part)) => {
            // Modified added an entire notes part that original did not have: mark ALL notes
            // (including special notes with content) inserted so rejected view stays empty.
            let mut mod_doc = out_pkg.parse_xml(&mod_part)?;
            let prefix = mod_doc.word_prefix().unwrap_or_else(|| "w".to_string());
            let mut ids = IdGen::new(date, &prefix);
            ids.seed_from_doc(&mod_doc);
            let empty_rels = BTreeMap::new();
            let mod_rels = rel_info_map(out_pkg, &mod_part);
            let empty_hashes = BTreeMap::new();
            let mod_hashes = out_pkg.media_hash_map(&mod_part);
            let used_rel_ids: BTreeSet<String> = mod_rels.keys().cloned().collect();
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
                    XmlNode::Element(el) if el.local() == note_tag => {
                        let mut ins_note = XmlElement::new(el.tag.clone());
                        ins_note.attrs = el.attrs.clone();
                        ins_note.children =
                            mark_note_children(el, ChangeMode::Insert, false, &mut ctx, &mut ids)?;
                        new_children.push(XmlNode::Element(ins_note));
                    }
                    other => new_children.push(other.clone()),
                }
            }
            mod_doc.root.children = new_children;
            mod_doc.normalize_xml_space();
            out_pkg.write_xml(&mod_part, &mod_doc);
            return Ok(BTreeMap::new());
        }
        (Some(o), m) => (o, m),
    };

    // If original had notes but modified dropped the entire notes part:
    // - If original has NO real note AND no special note with content, don't copy it.
    // - Otherwise copy it with ALL notes (real AND special) marked deleted so Accept All matches modified
    //   and Reject All restores original's exact notes and separators.
    let Some(mod_part) = mod_part else {
        let mut orig_doc = orig_pkg.parse_xml(&orig_part)?;
        let has_any_content = orig_doc.root.child_elements().any(|el| {
            el.local() == note_tag && (!is_special_note(el) || note_has_content(el))
        });
        if !has_any_content {
            return Ok(BTreeMap::new());
        }
        let prefix = orig_doc.word_prefix().unwrap_or_else(|| "w".to_string());
        let mut ids = IdGen::new(date, &prefix);
        ids.seed_from_doc(&orig_doc);
        let orig_rels = rel_info_map(orig_pkg, &orig_part);
        let empty_rels = BTreeMap::new();
        let orig_hashes = orig_pkg.media_hash_map(&orig_part);
        let empty_hashes = BTreeMap::new();
        let mut ctx = DiffContext::new(
            orig_styles,
            mod_styles,
            &orig_rels,
            &empty_rels,
            &orig_hashes,
            &empty_hashes,
            num_id_map,
            BTreeSet::new(),
            orig_part.clone(),
        );
        let mut new_children = Vec::new();
        for node in &orig_doc.root.children {
            match node {
                XmlNode::Element(el) if el.local() == note_tag => {
                    let mut del_note = XmlElement::new(el.tag.clone());
                    del_note.attrs = el.attrs.clone();
                    del_note.children =
                        mark_note_children(el, ChangeMode::Delete, true, &mut ctx, &mut ids)?;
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
        return Ok(BTreeMap::new());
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
    let used_rel_ids: BTreeSet<String> = mod_rels.keys().cloned().collect();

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
    let mut matched_mod_to_orig: BTreeMap<String, String> = BTreeMap::new();
    let mut inserted_mod: BTreeSet<String> = BTreeSet::new();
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

    let matched_orig_ids: BTreeSet<String> = matched_mod_to_orig.values().cloned().collect();
    deleted_orig.retain(|oid| !matched_orig_ids.contains(oid) || move_from_ids.contains(oid));
    for mf_id in move_from_ids {
        if !deleted_orig.contains(mf_id) {
            deleted_orig.push(mf_id.clone());
        }
    }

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
    let mut seen_special_types: BTreeSet<String> = BTreeSet::new();
    let mut used_ids: BTreeSet<i64> = mod_notes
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
            let ntype = el.get_w_attr("type").unwrap_or("").to_string();
            seen_special_types.insert(ntype.clone());
            if let Some(o_sep) = orig_notes.values().find(|on| on.get_w_attr("type") == Some(ntype.as_str())) {
                let mut updated = el.clone();
                updated.children = diff_blocks(&o_sep.children, &el.children, &mut ctx, &mut ids)?;
                new_children.push(XmlNode::Element(updated));
            } else {
                // Special note exists only in modified: mark children inserted so rejected view stays empty.
                let mut updated = el.clone();
                updated.children =
                    mark_note_children(el, ChangeMode::Insert, false, &mut ctx, &mut ids)?;
                new_children.push(XmlNode::Element(updated));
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
            updated.children =
                mark_note_children(el, ChangeMode::Insert, false, &mut ctx, &mut ids)?;
            new_children.push(XmlNode::Element(updated));
            continue;
        }
        new_children.push(XmlNode::Element(el.clone()));
    }

    // Clone any special note with content from original whose w:type is absent from modified,
    // marked deleted so Accept All omits it and Reject All restores it.
    for o_note in orig_notes.values() {
        if !is_special_note(o_note) || !note_has_content(o_note) {
            continue;
        }
        let ntype = o_note.get_w_attr("type").unwrap_or("");
        if seen_special_types.contains(ntype) {
            continue;
        }
        let mut next_id = used_ids
            .iter()
            .copied()
            .filter(|&v| v < i64::MAX)
            .max()
            .map_or(1, |v| v.saturating_add(1));
        if used_ids.contains(&next_id) {
            next_id = (1i64..).find(|cand| !used_ids.contains(cand)).unwrap_or(1);
        }
        used_ids.insert(next_id);
        let mut del_note = XmlElement::new(o_note.tag.clone());
        del_note.attrs = o_note.attrs.clone();
        del_note.set_attr(ids.qn("id"), next_id.to_string());
        del_note.children =
            mark_note_children(o_note, ChangeMode::Delete, true, &mut ctx, &mut ids)?;
        new_children.push(XmlNode::Element(del_note));
    }

    // Append any truly deleted notes (with deleted content so Accept All drops them and Reject All restores them).
    for oid in deleted_orig {
        let Some(o_note) = orig_notes.get(&oid) else {
            continue;
        };
        if is_special_note(o_note) {
            continue;
        }
        let needs_fresh = mod_notes.contains_key(&oid)
            || matched_orig_ids.contains(&oid)
            || move_from_ids.contains(&oid)
            || oid.parse::<i64>().is_ok_and(|n| used_ids.contains(&n));
        let target_id = if needs_fresh {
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
        del_note.children =
            mark_note_children(o_note, ChangeMode::Delete, true, &mut ctx, &mut ids)?;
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

fn is_deleted_para(el: &XmlElement) -> bool {
    el.local() == "p"
        && el
            .first_child("pPr")
            .and_then(|p| p.first_child("rPr"))
            .is_some_and(|r| r.child_elements().any(|c| matches!(c.local(), "del" | "moveFrom")))
}

fn is_inserted_para(el: &XmlElement) -> bool {
    el.local() == "p"
        && el
            .first_child("pPr")
            .and_then(|p| p.first_child("rPr"))
            .is_some_and(|r| r.child_elements().any(|c| matches!(c.local(), "ins" | "moveTo")))
}

fn ensure_hf_rel(out_pkg: &mut DocxPackage, mod_main: &str, kind: &str, part: &str) -> String {
    let rel_type = if kind == "header" {
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
    } else {
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
    };
    let expected_suffix = format!("/{kind}");
    let mut main_rels = out_pkg.relationships(mod_main);
    for r in &main_rels {
        if !r.external && r.rel_type.ends_with(&expected_suffix) {
            let resolved = resolve_target(mod_main, &r.target);
            let actual = out_pkg.resolve_name(&resolved).unwrap_or(resolved);
            if actual.eq_ignore_ascii_case(part) {
                return r.id.clone();
            }
        }
    }
    let rid = out_pkg.allocate_rel_id(mod_main);
    main_rels.push(Relationship {
        id: rid.clone(),
        rel_type: rel_type.to_string(),
        target: relative_target(mod_main, part),
        external: false,
    });
    out_pkg.set_relationships(mod_main, &main_rels);
    rid
}

fn create_blank_hf_part(
    kind: &str,
    out_pkg: &mut DocxPackage,
    mod_main: &str,
) -> Result<(String, String), String> {
    let (base, root_tag, ct) = if kind == "header" {
        (
            "word/header1.xml",
            "hdr",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
        )
    } else {
        (
            "word/footer1.xml",
            "ftr",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
        )
    };
    let dest_part = out_pkg.unique_part_name(base);
    let xml = format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:{root_tag} xmlns:w="{W_NS}"><w:p/></w:{root_tag}>"#);
    let doc = XmlDoc::parse(&xml)?;
    out_pkg.write_xml(&dest_part, &doc);
    out_pkg.set_content_type_override(&dest_part, ct)?;
    let rid = ensure_hf_rel(out_pkg, mod_main, kind, &dest_part);
    Ok((dest_part, rid))
}

fn copy_part_and_rels(out_pkg: &mut DocxPackage, src_pkg: &DocxPackage, src_part: &str, dst_part: &str) {
    if let Some(bytes) = src_pkg.get(src_part) {
        out_pkg.set(dst_part, bytes.to_vec());
    }
    let src_rels = crate::package::rels_path_for(src_part);
    if let Some(rbytes) = src_pkg.get(&src_rels) {
        let dst_rels = crate::package::rels_path_for(dst_part);
        out_pkg.set(dst_rels, rbytes.to_vec());
    }
}

#[allow(clippy::too_many_arguments)]
fn clone_orig_hf_as_deleted(
    kind: &str,
    o_part: &str,
    orig_pkg: &DocxPackage,
    out_pkg: &mut DocxPackage,
    mod_main: &str,
    orig_styles: &StyleSheet,
    mod_styles: &StyleSheet,
    num_id_map: &BTreeMap<String, String>,
    date: Option<&str>,
    ref_parts: &mut Vec<String>,
    footnote_pairs: &mut Vec<(Option<String>, Option<String>)>,
    endnote_pairs: &mut Vec<(Option<String>, Option<String>)>,
    move_from_footnote_ids: &mut BTreeSet<String>,
    move_from_endnote_ids: &mut BTreeSet<String>,
) -> Result<Option<(String, String)>, String> {
    let Ok(mut o_hf) = orig_pkg.parse_xml(o_part) else {
        return Ok(None);
    };
    let hf_prefix = o_hf.word_prefix().unwrap_or_else(|| "w".to_string());
    let mut hf_ids = IdGen::new(date, &hf_prefix);
    hf_ids.seed_from_doc(&o_hf);
    let o_hf_rels = rel_info_map(orig_pkg, o_part);
    let o_hf_hashes = orig_pkg.media_hash_map(o_part);
    let empty_rels = BTreeMap::new();
    let empty_hashes = BTreeMap::new();
    let mut hf_ctx = DiffContext::new(
        orig_styles,
        mod_styles,
        &o_hf_rels,
        &empty_rels,
        &o_hf_hashes,
        &empty_hashes,
        num_id_map,
        BTreeSet::new(),
        o_part.to_string(),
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
                let marked = mark_whole_sdt(
                    el,
                    ChangeMode::Delete,
                    &mut hf_ctx,
                    &mut hf_ids,
                    true,
                )?;
                kids.extend(crate::diff::inline::emit_tracked_sdt(
                    marked,
                    ChangeMode::Delete,
                    &mut hf_ids,
                ));
            }
            other => kids.push(other.clone()),
        }
    }
    o_hf.root.children = kids;
    o_hf.normalize_xml_space();
    let dest_part = out_pkg.unique_part_name(o_part);
    let ct = if kind == "header" {
        "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
    } else {
        "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
    };
    out_pkg.write_xml(&dest_part, &o_hf);
    out_pkg.set_content_type_override(&dest_part, ct)?;
    let hf_new_links = std::mem::take(&mut hf_ctx.new_link_rels_to_add);
    add_new_link_rels(out_pkg, &dest_part, &hf_new_links);
    import_deleted_resources(out_pkg, &dest_part, orig_pkg, o_part, &mut o_hf.root, false)?;
    out_pkg.write_xml(&dest_part, &o_hf);
    ref_parts.push(dest_part.clone());
    footnote_pairs.extend(hf_ctx.footnote_pairs);
    endnote_pairs.extend(hf_ctx.endnote_pairs);
    move_from_footnote_ids.extend(hf_ctx.move_from_footnote_ids);
    move_from_endnote_ids.extend(hf_ctx.move_from_endnote_ids);
    let rid = ensure_hf_rel(out_pkg, mod_main, kind, &dest_part);
    Ok(Some((dest_part, rid)))
}

type HfPairKey = (String, Option<String>, Option<String>);
type HfPairCache = BTreeMap<HfPairKey, (String, String)>;

#[allow(clippy::too_many_arguments)]
fn get_or_build_hf_pair(
    kind: &str,
    want_acc: Option<&str>,
    want_rej: Option<&str>,
    orig_pkg: &DocxPackage,
    mod_pkg: &DocxPackage,
    out_pkg: &mut DocxPackage,
    mod_main: &str,
    orig_styles: &StyleSheet,
    mod_styles: &StyleSheet,
    num_id_map: &BTreeMap<String, String>,
    date: Option<&str>,
    hf_pair_cache: &mut HfPairCache,
    used_mod_hf_parts: &mut BTreeSet<String>,
    ref_parts: &mut Vec<String>,
    footnote_pairs: &mut Vec<(Option<String>, Option<String>)>,
    endnote_pairs: &mut Vec<(Option<String>, Option<String>)>,
    move_from_footnote_ids: &mut BTreeSet<String>,
    move_from_endnote_ids: &mut BTreeSet<String>,
) -> Result<Option<(String, String)>, String> {
    let key = (
        kind.to_string(),
        want_acc.map(String::from),
        want_rej.map(String::from),
    );
    if let Some(hit) = hf_pair_cache.get(&key) {
        return Ok(Some(hit.clone()));
    }
    let ct = if kind == "header" {
        "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
    } else {
        "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
    };

    let result: (String, String) = match (want_acc, want_rej) {
        (None, None) => {
            let (p, rid) = create_blank_hf_part(kind, out_pkg, mod_main)?;
            ref_parts.push(p.clone());
            (p, rid)
        }
        (None, Some(o_part)) => {
            let Some(res) = clone_orig_hf_as_deleted(
                kind,
                o_part,
                orig_pkg,
                out_pkg,
                mod_main,
                orig_styles,
                mod_styles,
                num_id_map,
                date,
                ref_parts,
                footnote_pairs,
                endnote_pairs,
                move_from_footnote_ids,
                move_from_endnote_ids,
            )?
            else {
                return Ok(None);
            };
            res
        }
        (Some(m_part), None) => {
            // Read unmodified mod part from mod_pkg (never from mutated out_pkg).
            let Ok(mut m_hf) = mod_pkg.parse_xml(m_part) else {
                return Ok(None);
            };
            let dest_part = if used_mod_hf_parts.insert(m_part.to_string()) {
                m_part.to_string()
            } else {
                let d = out_pkg.unique_part_name(m_part);
                copy_part_and_rels(out_pkg, mod_pkg, m_part, &d);
                d
            };
            let hf_prefix = m_hf.word_prefix().unwrap_or_else(|| "w".to_string());
            let mut hf_ids = IdGen::new(date, &hf_prefix);
            hf_ids.seed_from_doc(&m_hf);
            let m_hf_rels = rel_info_map(mod_pkg, m_part);
            let m_hf_hashes = mod_pkg.media_hash_map(m_part);
            let hf_used_rels: BTreeSet<String> = m_hf_rels.keys().cloned().collect();
            let empty_rels = BTreeMap::new();
            let empty_hashes = BTreeMap::new();
            let mut hf_ctx = DiffContext::new(
                orig_styles,
                mod_styles,
                &empty_rels,
                &m_hf_rels,
                &empty_hashes,
                &m_hf_hashes,
                num_id_map,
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
                        let marked = mark_whole_sdt(
                            el,
                            ChangeMode::Insert,
                            &mut hf_ctx,
                            &mut hf_ids,
                            false,
                        )?;
                        kids.extend(crate::diff::inline::emit_tracked_sdt(
                            marked,
                            ChangeMode::Insert,
                            &mut hf_ids,
                        ));
                    }
                    other => kids.push(other.clone()),
                }
            }
            m_hf.root.children = kids;
            m_hf.normalize_xml_space();
            out_pkg.write_xml(&dest_part, &m_hf);
            out_pkg.set_content_type_override(&dest_part, ct)?;
            let rid = ensure_hf_rel(out_pkg, mod_main, kind, &dest_part);
            ref_parts.push(dest_part.clone());
            footnote_pairs.extend(hf_ctx.footnote_pairs);
            endnote_pairs.extend(hf_ctx.endnote_pairs);
            move_from_footnote_ids.extend(hf_ctx.move_from_footnote_ids);
            move_from_endnote_ids.extend(hf_ctx.move_from_endnote_ids);
            (dest_part, rid)
        }
        (Some(m_part), Some(o_part)) => {
            // Read unmodified mod part from mod_pkg (never from mutated out_pkg).
            let Ok(mut m_hf) = mod_pkg.parse_xml(m_part) else {
                return Ok(None);
            };
            let Ok(mut o_hf) = orig_pkg.parse_xml(o_part) else {
                return Ok(None);
            };
            let dest_part = if used_mod_hf_parts.insert(m_part.to_string()) {
                m_part.to_string()
            } else {
                let d = out_pkg.unique_part_name(m_part);
                copy_part_and_rels(out_pkg, mod_pkg, m_part, &d);
                d
            };
            let o_hf_ns = element_ns_map(&o_hf.root);
            remap_conflicting_prefixes(&mut o_hf.root, &o_hf_ns, &mut m_hf.root);
            let hf_prefix = m_hf.word_prefix().unwrap_or_else(|| "w".to_string());
            let mut hf_ids = IdGen::new(date, &hf_prefix);
            hf_ids.seed_from_doc(&m_hf);
            let o_hf_rels = rel_info_map(orig_pkg, o_part);
            let m_hf_rels = rel_info_map(mod_pkg, m_part);
            let o_hf_hashes = orig_pkg.media_hash_map(o_part);
            let m_hf_hashes = mod_pkg.media_hash_map(m_part);
            let hf_used_rels: BTreeSet<String> = m_hf_rels.keys().cloned().collect();
            let mut hf_ctx = DiffContext::new(
                orig_styles,
                mod_styles,
                &o_hf_rels,
                &m_hf_rels,
                &o_hf_hashes,
                &m_hf_hashes,
                num_id_map,
                hf_used_rels,
                o_part.to_string(),
            );
            m_hf.root.children =
                diff_blocks(&o_hf.root.children, &m_hf.root.children, &mut hf_ctx, &mut hf_ids)?;
            m_hf.normalize_xml_space();
            carry_over_namespaces(&o_hf.root, &mut m_hf.root);
            footnote_pairs.extend(hf_ctx.footnote_pairs);
            endnote_pairs.extend(hf_ctx.endnote_pairs);
            move_from_footnote_ids.extend(hf_ctx.move_from_footnote_ids);
            move_from_endnote_ids.extend(hf_ctx.move_from_endnote_ids);
            let hf_new_links = std::mem::take(&mut hf_ctx.new_link_rels_to_add);
            out_pkg.write_xml(&dest_part, &m_hf);
            out_pkg.set_content_type_override(&dest_part, ct)?;
            add_new_link_rels(out_pkg, &dest_part, &hf_new_links);
            import_deleted_resources(out_pkg, &dest_part, orig_pkg, o_part, &mut m_hf.root, false)?;
            carry_over_namespaces(&o_hf.root, &mut m_hf.root);
            dedup_doc_pr_ids(&mut m_hf.root);
            out_pkg.write_xml(&dest_part, &m_hf);
            let rid = ensure_hf_rel(out_pkg, mod_main, kind, &dest_part);
            ref_parts.push(dest_part.clone());
            (dest_part, rid)
        }
    };
    hf_pair_cache.insert(key, result.clone());
    Ok(Some(result))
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
    let mut num_id_map = merge_numbering_for_original(&orig_pkg, &orig_main, &mut out_pkg, &mod_main)?;

    // 5. Diff main document body.
    let mut orig_doc = orig_pkg.parse_xml(&orig_main)?;
    let mut mod_doc = out_pkg.parse_xml(&mod_main)?;

    // Collect section header/footer maps BEFORE diff_blocks mutates mod_doc with deleted orig paragraphs.
    let orig_sections = collect_sect_hf_parts(&orig_doc, &orig_pkg, &orig_main);
    let mod_sections = collect_sect_hf_parts(&mod_doc, &mod_pkg, &mod_main);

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
    let body_used_rels: BTreeSet<String> = mod_body_rels.keys().cloned().collect();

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
    let mut move_from_footnote_ids = std::mem::take(&mut body_ctx.move_from_footnote_ids);
    let mut move_from_endnote_ids = std::mem::take(&mut body_ctx.move_from_endnote_ids);
    let body_new_links = std::mem::take(&mut body_ctx.new_link_rels_to_add);
    out_pkg.write_xml(&mod_main, &mod_doc);
    add_new_link_rels(&mut out_pkg, &mod_main, &body_new_links);
    import_deleted_resources(&mut out_pkg, &mod_main, &orig_pkg, &orig_main, &mut mod_doc.root, false)?;
    carry_over_namespaces(&orig_doc.root, &mut mod_doc.root);
    dedup_doc_pr_ids(&mut mod_doc.root);

    // 6. Unified two-view section header/footer reconciliation.
    // Walks every sectPr in mod_doc's body tracking which sections exist in the accepted view
    // (!is_deleted_para) and rejected view (!is_inserted_para), matching Checker inheritance exactly.
    let mut ref_parts: Vec<String> = vec![mod_main.clone()];
    let mut hf_pair_cache: HfPairCache = BTreeMap::new();
    let mut used_mod_hf_parts: BTreeSet<String> = BTreeSet::new();
    let mut out_acc_want: BTreeMap<HfSlot, Option<String>> = BTreeMap::new();
    let mut out_rej_want: BTreeMap<HfSlot, Option<String>> = BTreeMap::new();
    let mut out_phys_want: BTreeMap<HfSlot, (Option<String>, Option<String>)> = BTreeMap::new();
    let mut acc_idx = 0usize;
    let mut rej_idx = 0usize;
    let mut needs_r_ns = false;

    if let Some(body) = mod_doc.root.first_child_mut("body") {
        for node in &mut body.children {
            let XmlNode::Element(el) = node else {
                continue;
            };
            let (in_acc, in_rej, sect_opt) = if el.local() == "p" {
                let is_del = is_deleted_para(el);
                let is_ins = is_inserted_para(el);
                let sp = el
                    .first_child_mut("pPr")
                    .and_then(|ppr| ppr.first_child_mut("sectPr"));
                (!is_del, !is_ins, sp)
            } else if el.local() == "sectPr" {
                (true, true, Some(el))
            } else {
                continue;
            };
            let Some(sect_pr) = sect_opt else {
                continue;
            };

            let acc_map = if in_acc {
                let m = mod_sections.get(acc_idx);
                acc_idx += 1;
                m
            } else {
                None
            };
            let rej_map = if in_rej {
                let m = orig_sections.get(rej_idx);
                rej_idx += 1;
                m
            } else {
                None
            };

            // Strip existing headerReference/footerReference and re-emit the exact reconciled set.
            sect_pr.remove_child_elements(|c| {
                matches!(c.local(), "headerReference" | "footerReference")
            });

            let mut slots: BTreeSet<HfSlot> = BTreeSet::new();
            if in_acc {
                if let Some(m) = acc_map {
                    slots.extend(m.keys().cloned());
                }
                slots.extend(out_acc_want.keys().cloned());
            }
            if in_rej {
                if let Some(m) = rej_map {
                    slots.extend(m.keys().cloned());
                }
                slots.extend(out_rej_want.keys().cloned());
            }
            slots.extend(out_phys_want.keys().cloned());

            for slot in slots {
                let wa = if in_acc {
                    acc_map.and_then(|m| m.get(&slot)).cloned()
                } else {
                    None
                };
                let wr = if in_rej {
                    rej_map.and_then(|m| m.get(&slot)).cloned()
                } else {
                    None
                };
                let cur_a = out_acc_want.get(&slot).cloned().flatten();
                let cur_r = out_rej_want.get(&slot).cloned().flatten();
                let (phys_a, phys_r) = out_phys_want.get(&slot).cloned().unwrap_or((None, None));

                let need_emit = match (in_acc, in_rej) {
                    (true, true) => cur_a != wa || cur_r != wr || phys_a != wa || phys_r != wr,
                    (false, true) => cur_r != wr || phys_r != wr,
                    (true, false) => cur_a != wa || phys_a != wa,
                    (false, false) => false,
                };
                if !need_emit {
                    continue;
                }

                let (pair_a, pair_r) = match (in_acc, in_rej) {
                    (true, true) => (wa.as_deref(), wr.as_deref()),
                    (false, true) => (None, wr.as_deref()),
                    (true, false) => (wa.as_deref(), None),
                    (false, false) => continue,
                };
                let Some((_part, rid)) = get_or_build_hf_pair(
                    &slot.kind,
                    pair_a,
                    pair_r,
                    &orig_pkg,
                    &mod_pkg,
                    &mut out_pkg,
                    &mod_main,
                    &orig_styles,
                    &mod_styles,
                    &num_id_map,
                    date,
                    &mut hf_pair_cache,
                    &mut used_mod_hf_parts,
                    &mut ref_parts,
                    &mut footnote_pairs,
                    &mut endnote_pairs,
                    &mut move_from_footnote_ids,
                    &mut move_from_endnote_ids,
                )?
                else {
                    continue;
                };
                let ref_tag = if slot.kind == "header" {
                    "headerReference"
                } else {
                    "footerReference"
                };
                let mut ref_el = XmlElement::w(&prefix, ref_tag);
                ref_el.set_attr(format!("{prefix}:type"), &slot.hf_type);
                ref_el.set_attr("r:id", &rid);
                insert_sectpr_child(sect_pr, ref_el);
                needs_r_ns = true;

                out_phys_want.insert(
                    slot.clone(),
                    (pair_a.map(str::to_string), pair_r.map(str::to_string)),
                );
                if in_acc {
                    out_acc_want.insert(slot.clone(), wa);
                }
                if in_rej {
                    out_rej_want.insert(slot, wr);
                }
            }
        }
    }
    if needs_r_ns {
        mod_doc.ensure_xmlns("r", R_NS);
    }
    out_pkg.write_xml(&mod_main, &mod_doc);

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
        &move_from_footnote_ids,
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
        &move_from_endnote_ids,
        date,
    )?;
    rewrite_deleted_note_refs(&mut out_pkg, &ref_parts, "endnoteReference", &en_remap)?;

    // 8. Copy any missing styles referenced by deleted original content across all story parts.
    let mut all_story_parts = ref_parts.clone();
    for suffix in ["footnotes", "endnotes"] {
        if let Some(np) = note_part_of(&out_pkg, &mod_main, suffix) {
            if !all_story_parts.contains(&np) {
                all_story_parts.push(np);
            }
        }
    }
    crate::styles::merge_missing_styles_from_original(
        &orig_pkg,
        &orig_main,
        &mut out_pkg,
        &mod_main,
        &all_story_parts,
        &mut num_id_map,
    )?;

    // 9. Drop any unreferenced header/footer parts cleanly.
    drop_unused_hf_parts(&mut out_pkg, &mod_main)?;

    out_pkg.to_bytes()
}
