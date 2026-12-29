use crate::package::{is_word_xml_part, DocxPackage};
use crate::xml_tree::{is_word_ns, NsScope, XmlDoc, XmlElement, XmlNode, W_NS, W_STRICT_NS};
use std::collections::BTreeSet;

fn is_kept_wrapper(name: &str) -> bool {
    matches!(name, "ins" | "moveTo")
}

fn is_removed_wrapper(name: &str) -> bool {
    matches!(name, "del" | "moveFrom")
}

fn is_change_record(name: &str) -> bool {
    matches!(
        name,
        "rPrChange"
            | "pPrChange"
            | "sectPrChange"
            | "tblPrChange"
            | "tblPrExChange"
            | "tcPrChange"
            | "trPrChange"
            | "tblGridChange"
            | "numberingChange"
    )
}

fn is_range_marker(name: &str) -> bool {
    matches!(
        name,
        "moveFromRangeStart"
            | "moveFromRangeEnd"
            | "moveToRangeStart"
            | "moveToRangeEnd"
            | "customXmlInsRangeStart"
            | "customXmlInsRangeEnd"
            | "customXmlDelRangeStart"
            | "customXmlDelRangeEnd"
            | "customXmlMoveFromRangeStart"
            | "customXmlMoveFromRangeEnd"
            | "customXmlMoveToRangeStart"
            | "customXmlMoveToRangeEnd"
    )
}

fn is_flag_parent(name: &str) -> bool {
    matches!(name, "rPr" | "trPr" | "tcPr" | "numPr" | "tblPrEx")
}

fn is_between_paragraphs(name: &str) -> bool {
    matches!(
        name,
        "bookmarkStart" | "bookmarkEnd" | "proofErr" | "permStart" | "permEnd" | "commentRangeStart" | "commentRangeEnd"
    ) || is_range_marker(name)
}

fn is_tracked_element_name(name: &str) -> bool {
    is_kept_wrapper(name)
        || is_removed_wrapper(name)
        || matches!(name, "delText" | "delInstrText" | "cellIns" | "cellDel" | "cellMerge")
        || is_change_record(name)
        || is_range_marker(name)
}

/// Returns true if the XML part contains any WordprocessingML tracked-change markup
/// (Transitional or Strict namespace, ignoring comments/CDATA and DrawingML `<a:moveTo>`).
pub fn part_has_tracked_changes(xml: &str) -> bool {
    if !xml.contains(W_NS) && !xml.contains(W_STRICT_NS) {
        return false;
    }
    let Ok(doc) = XmlDoc::parse(xml) else {
        return false;
    };
    doc_has_tracked_changes(&doc)
}

pub fn doc_has_tracked_changes(doc: &XmlDoc) -> bool {
    let scope = NsScope::new();
    element_has_tracked_changes(&doc.root, &scope)
}

fn element_has_tracked_changes(el: &XmlElement, parent_scope: &NsScope) -> bool {
    let scope = parent_scope.push_element(el);
    let (ns, local) = scope.resolve_tag(&el.tag);
    if is_word_ns(ns) && is_tracked_element_name(local) {
        return true;
    }
    for child in el.child_elements() {
        if element_has_tracked_changes(child, &scope) {
            return true;
        }
    }
    false
}

pub fn has_tracked_changes_bytes(bytes: &[u8]) -> Result<bool, String> {
    let pkg = DocxPackage::from_bytes(bytes)?;
    for name in pkg.part_names() {
        if !is_word_xml_part(&name) {
            continue;
        }
        if let Some(raw) = pkg.get(&name) {
            if let Ok(s) = std::str::from_utf8(raw) {
                if part_has_tracked_changes(s) {
                    return Ok(true);
                }
            }
        }
    }
    Ok(false)
}

pub fn accept_tracked_changes_bytes(bytes: &[u8]) -> Result<Vec<u8>, String> {
    let mut pkg = DocxPackage::from_bytes(bytes)?;
    if accept_tracked_changes_in_package(&mut pkg)? {
        pkg.to_bytes()
    } else {
        Ok(bytes.to_vec())
    }
}

pub fn accept_tracked_changes_in_package(pkg: &mut DocxPackage) -> Result<bool, String> {
    let mut changed = false;
    for name in pkg.part_names() {
        if !is_word_xml_part(&name) {
            continue;
        }
        let Some(raw) = pkg.get(&name) else {
            continue;
        };
        let Ok(s) = std::str::from_utf8(raw) else {
            continue;
        };
        if !s.contains(W_NS) && !s.contains(W_STRICT_NS) {
            continue;
        }
        let mut doc = XmlDoc::parse(s).map_err(|e| format!("{name}: {e}"))?;
        if doc_has_tracked_changes(&doc) {
            accept_in_doc(&mut doc);
            pkg.write_xml(&name, &doc);
            changed = true;
        }
    }
    Ok(changed)
}

fn is_custom_xml_range_marker(local: &str) -> bool {
    matches!(
        local,
        "customXmlInsRangeStart"
            | "customXmlInsRangeEnd"
            | "customXmlDelRangeStart"
            | "customXmlDelRangeEnd"
            | "customXmlMoveFromRangeStart"
            | "customXmlMoveFromRangeEnd"
            | "customXmlMoveToRangeStart"
            | "customXmlMoveToRangeEnd"
    )
}

fn collect_custom_xml_range_ids(el: &XmlElement, scope: &NsScope, out: &mut BTreeSet<String>) {
    let es = scope.push_element(el);
    let (ns, l) = scope.resolve_tag(&el.tag);
    if is_word_ns(ns) && is_custom_xml_range_marker(l) {
        if let Some(id) = el.get_w_attr("id") {
            if !id.is_empty() {
                out.insert(id.to_string());
            }
        }
    }
    for c in el.child_elements() {
        collect_custom_xml_range_ids(c, &es, out);
    }
}

fn strip_custom_xml_ranges_by_id(
    parent: &mut XmlElement,
    scope: &NsScope,
    ids: &BTreeSet<String>,
) {
    parent.children.retain(|node| {
        let XmlNode::Element(el) = node else {
            return true;
        };
        let (ns, l) = scope.resolve_tag(&el.tag);
        if is_word_ns(ns) && is_custom_xml_range_marker(l) {
            if let Some(id) = el.get_w_attr("id") {
                if ids.contains(id) {
                    return false;
                }
            }
        }
        true
    });
    for child in parent.child_elements_mut() {
        let cscope = scope.push_element(child);
        strip_custom_xml_ranges_by_id(child, &cscope, ids);
    }
}

pub fn accept_in_doc(doc: &mut XmlDoc) {
    let scope = NsScope::new();
    let root_scope = scope.push_element(&doc.root);
    let mut orphaned_ids = BTreeSet::new();
    accept_in_container(&mut doc.root, &root_scope, &mut orphaned_ids);
    // Drop any customXml*RangeStart/End left outside a structurally removed element
    // so its ID never stays stuck in active_del_ids and wipes later surviving fields.
    if !orphaned_ids.is_empty() {
        strip_custom_xml_ranges_by_id(&mut doc.root, &root_scope, &orphaned_ids);
    }
    // Clean any remaining tracked elements inside the root itself if root had children unwrapped.
    let mut active_del_ids = BTreeSet::new();
    unwrap_and_strip_content(&mut doc.root, &root_scope, &mut active_del_ids);
    ensure_tc_ends_with_p(&mut doc.root, &root_scope);
}

fn flag_in_props(el: &XmlElement, scope: &NsScope, prop_name: &str, flags: &[&str]) -> bool {
    el.child_elements().any(|c| {
        let (ns, l) = scope.resolve_tag(&c.tag);
        if !is_word_ns(ns) || l != prop_name {
            return false;
        }
        let cscope = scope.push_element(c);
        c.child_elements().any(|f| {
            let (fns, fl) = cscope.resolve_tag(&f.tag);
            is_word_ns(fns) && flags.contains(&fl)
        })
    })
}

fn para_mark_has_flag(p: &XmlElement, scope: &NsScope, flags: &[&str]) -> bool {
    for c in p.child_elements() {
        let (ns, l) = scope.resolve_tag(&c.tag);
        if is_word_ns(ns) && l == "pPr" {
            let ppr_scope = scope.push_element(c);
            return flag_in_props(c, &ppr_scope, "rPr", flags);
        }
    }
    false
}

fn is_content_node(node: &XmlNode, scope: &NsScope) -> bool {
    let XmlNode::Element(el) = node else {
        return false;
    };
    let (ns, l) = scope.resolve_tag(&el.tag);
    !(is_word_ns(ns) && is_between_paragraphs(l))
}

fn is_p_node(node: &XmlNode, scope: &NsScope) -> bool {
    let XmlNode::Element(el) = node else {
        return false;
    };
    let (ns, l) = scope.resolve_tag(&el.tag);
    is_word_ns(ns) && l == "p"
}

fn is_tbl_node(node: &XmlNode, scope: &NsScope) -> bool {
    let XmlNode::Element(el) = node else {
        return false;
    };
    let (ns, l) = scope.resolve_tag(&el.tag);
    is_word_ns(ns) && l == "tbl"
}

fn accept_in_container(
    container: &mut XmlElement,
    scope: &NsScope,
    orphaned_ids: &mut BTreeSet<String>,
) {
    // Recurse bottom-up first so inner tables/cells/text boxes are accepted first.
    for child in container.child_elements_mut() {
        let cscope = scope.push_element(child);
        accept_in_container(child, &cscope, orphaned_ids);
    }

    // 1. Delete rows with w:trPr/w:del and cells with w:tcPr/w:cellDel; drop emptied tables.
    container.children.retain(|node| {
        let XmlNode::Element(el) = node else {
            return true;
        };
        let (ns, l) = scope.resolve_tag(&el.tag);
        if !is_word_ns(ns) {
            return true;
        }
        let es = scope.push_element(el);
        if l == "tr" && flag_in_props(el, &es, "trPr", &["del"]) {
            collect_custom_xml_range_ids(el, scope, orphaned_ids);
            return false;
        }
        if l == "tc" && flag_in_props(el, &es, "tcPr", &["cellDel"]) {
            collect_custom_xml_range_ids(el, scope, orphaned_ids);
            return false;
        }
        if l == "tbl" && !tbl_has_row(el, &es) {
            collect_custom_xml_range_ids(el, scope, orphaned_ids);
            return false;
        }
        true
    });

    // 2. Paragraph marks: join paragraphs whose mark is deleted/movedFrom into the next paragraph (right to left).
    let mut i = container.children.len();
    while i > 0 {
        i -= 1;
        let should_merge = match &container.children[i] {
            XmlNode::Element(el) => {
                let (ns, l) = scope.resolve_tag(&el.tag);
                is_word_ns(ns) && l == "p" && para_mark_has_flag(el, &scope.push_element(el), &["del", "moveFrom"])
            }
            _ => false,
        };
        if !should_merge {
            continue;
        }

        // Find next content sibling stepping over between-paragraph markers.
        let next_idx = container
            .children
            .iter()
            .enumerate()
            .skip(i + 1)
            .find(|(_, node)| is_content_node(node, scope))
            .map(|(j, _)| j);

        // If next sibling is a paragraph, merge children (except pPr) before its non-pPr children.
        if let Some(ni) = next_idx {
            if is_p_node(&container.children[ni], scope) {
                let removed = container.children.remove(i);
                if let XmlNode::Element(src_p) = removed {
                    let src_children: Vec<XmlNode> = src_p
                        .children
                        .into_iter()
                        .filter(|n| match n {
                            XmlNode::Element(c) => {
                                let (cns, cl) = scope.resolve_tag(&c.tag);
                                !(is_word_ns(cns) && cl == "pPr")
                            }
                            _ => true,
                        })
                        .collect();
                    // Index shifted by -1 because we removed i < ni.
                    if let XmlNode::Element(dst_p) = &mut container.children[ni - 1] {
                        let dst_scope = scope.push_element(dst_p);
                        let insert_pos = dst_p
                            .children
                            .iter()
                            .position(|n| match n {
                                XmlNode::Element(c) => {
                                    let (cns, cl) = dst_scope.resolve_tag(&c.tag);
                                    !(is_word_ns(cns) && cl == "pPr")
                                }
                                _ => true,
                            })
                            .unwrap_or(dst_p.children.len());
                        dst_p.children.splice(insert_pos..insert_pos, src_children);
                    }
                }
                continue;
            }
            // If next is w:sdt or w:customXml whose first content child is w:p, merge into it.
            let merged_into_wrapper = if let XmlNode::Element(blk) = &mut container.children[ni] {
                let (bns, bl) = scope.resolve_tag(&blk.tag);
                if is_word_ns(bns) && matches!(bl, "sdt" | "customXml") {
                    let bscope = scope.push_element(blk);
                    if let Some(first_p) = find_first_p_in_wrapper_mut(blk, &bscope) {
                        let _ = first_p;
                        true
                    } else {
                        false
                    }
                } else {
                    false
                }
            } else {
                false
            };
            if merged_into_wrapper {
                let removed = container.children.remove(i);
                if let XmlNode::Element(src_p) = removed {
                    let src_children: Vec<XmlNode> = src_p
                        .children
                        .into_iter()
                        .filter(|n| match n {
                            XmlNode::Element(c) => {
                                let (cns, cl) = scope.resolve_tag(&c.tag);
                                !(is_word_ns(cns) && cl == "pPr")
                            }
                            _ => true,
                        })
                        .collect();
                    if let XmlNode::Element(blk) = &mut container.children[ni - 1] {
                        let bscope = scope.push_element(blk);
                        if let Some(dst_p) = find_first_p_in_wrapper_mut(blk, &bscope) {
                            let insert_pos = dst_p
                                .children
                                .iter()
                                .position(|n| match n {
                                    XmlNode::Element(c) => c.local() != "pPr",
                                    _ => true,
                                })
                                .unwrap_or(dst_p.children.len());
                            dst_p.children.splice(insert_pos..insert_pos, src_children);
                        }
                    }
                }
                continue;
            }
        }

        // Cannot merge forward: drop paragraph if nothing remains and container still ends properly.
        let kept = match &container.children[i] {
            XmlNode::Element(p) => {
                let ps = scope.push_element(p);
                let has_sect = p
                    .first_w_child("pPr")
                    .and_then(|ppr| ppr.first_w_child("sectPr"))
                    .is_some();
                has_sect || p.child_elements().any(|c| !node_leaves_nothing(c, &ps))
            }
            _ => true,
        };
        if !kept {
            let next_is_tbl = next_idx.is_some_and(|ni| is_tbl_node(&container.children[ni], scope));
            let prev_is_p = (0..i)
                .rev()
                .find(|&j| is_content_node(&container.children[j], scope))
                .is_some_and(|pi| is_p_node(&container.children[pi], scope));
            if next_is_tbl || prev_is_p {
                if let XmlNode::Element(removed_p) = container.children.remove(i) {
                    collect_custom_xml_range_ids(&removed_p, scope, orphaned_ids);
                }
            }
        }
    }

    // 2b. Drop w:sdt / w:customXml blocks whose paragraphs are ALL wholly deleted/movedFrom
    // (e.g. a replaced table of contents) when their parent keeps other blocks.
    // Run AFTER Step 2 paragraph-mark joining so order matches src/producer/accept-changes.ts.
    let mut j = container.children.len();
    while j > 0 {
        j -= 1;
        let should_drop = match &container.children[j] {
            XmlNode::Element(el) => {
                let (ns, l) = scope.resolve_tag(&el.tag);
                if is_word_ns(ns) && matches!(l, "sdt" | "customXml") {
                    let es = scope.push_element(el);
                    wrapper_is_wholly_deleted(el, &es)
                } else {
                    false
                }
            }
            _ => false,
        };
        if !should_drop {
            continue;
        }
        let has_sibling_block = container.children.iter().enumerate().any(|(k, node)| {
            if k == j {
                return false;
            }
            let XmlNode::Element(el) = node else {
                return false;
            };
            let (ns, l) = scope.resolve_tag(&el.tag);
            if !is_word_ns(ns) {
                return false;
            }
            matches!(l, "p" | "tbl")
                || (matches!(l, "sdt" | "customXml")
                    && !wrapper_is_wholly_deleted(el, &scope.push_element(el)))
        });
        if has_sibling_block {
            if let XmlNode::Element(removed_w) = container.children.remove(j) {
                collect_custom_xml_range_ids(&removed_w, scope, orphaned_ids);
            }
        }
    }
}

fn ensure_tc_ends_with_p(container: &mut XmlElement, scope: &NsScope) {
    for child in container.child_elements_mut() {
        let cscope = scope.push_element(child);
        ensure_tc_ends_with_p(child, &cscope);
    }
    // OOXML invariant: a w:tc must end with a w:p element (e.g. if an emptied nested w:tbl or deleted w:sdt was dropped).
    let (cns, cl) = scope.resolve_tag(&container.tag);
    if is_word_ns(cns) && cl == "tc" {
        let ends_with_p = container
            .children
            .last()
            .is_some_and(|n| is_p_node(n, scope));
        if !ends_with_p {
            let pfx = if container.prefix().is_empty() {
                "w"
            } else {
                container.prefix()
            };
            container.children.push(XmlNode::Element(XmlElement::w(pfx, "p")));
        }
    }
}

fn node_leaves_nothing(el: &XmlElement, scope: &NsScope) -> bool {
    let (ns, l) = scope.resolve_tag(&el.tag);
    if !is_word_ns(ns) {
        return false;
    }
    if l == "pPr" || is_removed_wrapper(l) || is_between_paragraphs(l) {
        return true;
    }
    if matches!(l, "hyperlink" | "smartTag" | "customXml" | "sdt") {
        let es = scope.push_element(el);
        let inner = if l == "sdt" {
            let Some(sc) = el.first_w_child("sdtContent") else {
                return false;
            };
            sc
        } else {
            el
        };
        let iscope = if l == "sdt" { es.push_element(inner) } else { es };
        let mut saw_removed = false;
        let mut has_child_el = false;
        for c in inner.child_elements() {
            let (cns, cl) = iscope.resolve_tag(&c.tag);
            if l == "customXml" && is_word_ns(cns) && cl == "customXmlPr" {
                continue;
            }
            has_child_el = true;
            if !node_leaves_nothing(c, &iscope) {
                return false;
            }
            if is_word_ns(cns)
                && (is_removed_wrapper(cl)
                    || matches!(cl, "hyperlink" | "smartTag" | "customXml" | "sdt"))
            {
                saw_removed = true;
            }
        }
        let has_text = inner
            .children
            .iter()
            .any(|n| matches!(n, XmlNode::Text(t) if !t.is_empty()));
        return !has_text && has_child_el && saw_removed;
    }
    false
}

fn tbl_has_row(container: &XmlElement, scope: &NsScope) -> bool {
    for c in container.child_elements() {
        let (cns, cl) = scope.resolve_tag(&c.tag);
        if !is_word_ns(cns) {
            continue;
        }
        let cscope = scope.push_element(c);
        if cl == "tr" {
            return true;
        }
        if cl == "sdt" {
            if let Some(sc) = c.first_w_child("sdtContent") {
                if tbl_has_row(sc, &cscope.push_element(sc)) {
                    return true;
                }
            }
        } else if cl == "customXml" && tbl_has_row(c, &cscope) {
            return true;
        }
    }
    false
}

fn wrapper_is_wholly_deleted(wrapper: &XmlElement, scope: &NsScope) -> bool {
    let (_, wl) = scope.resolve_tag(&wrapper.tag);
    let inner = if wl == "sdt" {
        let Some(sc) = wrapper.first_w_child("sdtContent") else {
            return false;
        };
        sc
    } else {
        wrapper
    };
    let iscope = scope.push_element(inner);
    let mut saw_deleted_p = false;
    for c in inner.child_elements() {
        let (cns, cl) = iscope.resolve_tag(&c.tag);
        if !is_word_ns(cns) {
            return false;
        }
        if wl == "customXml" && cl == "customXmlPr" {
            continue;
        }
        if is_between_paragraphs(cl) {
            continue;
        }
        let cs = iscope.push_element(c);
        if cl == "p" {
            let has_sect = c
                .first_w_child("pPr")
                .and_then(|ppr| ppr.first_w_child("sectPr"))
                .is_some();
            let del_mark = para_mark_has_flag(c, &cs, &["del", "moveFrom"]);
            let kept = c.child_elements().any(|kc| !node_leaves_nothing(kc, &cs));
            if !del_mark || kept || has_sect {
                return false;
            }
            saw_deleted_p = true;
        } else if matches!(cl, "sdt" | "customXml") {
            if !wrapper_is_wholly_deleted(c, &cs) {
                return false;
            }
            saw_deleted_p = true;
        } else {
            return false;
        }
    }
    saw_deleted_p
}

fn find_first_p_in_wrapper_mut<'a>(blk: &'a mut XmlElement, scope: &NsScope) -> Option<&'a mut XmlElement> {
    let (_, bl) = scope.resolve_tag(&blk.tag);
    if bl == "sdt" {
        let inner = blk.child_elements_mut().find(|c| c.local() == "sdtContent")?;
        for node in &mut inner.children {
            if let XmlNode::Element(el) = node {
                if el.local() == "p" {
                    return Some(el);
                }
                if el.local() == "sdt" || el.local() == "customXml" {
                    let iscope = scope.push_element(el);
                    return find_first_p_in_wrapper_mut(el, &iscope);
                }
            }
        }
        None
    } else {
        for node in &mut blk.children {
            if let XmlNode::Element(el) = node {
                if el.local() == "p" {
                    return Some(el);
                }
                if el.local() == "sdt" || el.local() == "customXml" {
                    let iscope = scope.push_element(el);
                    return find_first_p_in_wrapper_mut(el, &iscope);
                }
            }
        }
        None
    }
}

fn unwrap_and_strip_content(
    parent: &mut XmlElement,
    parent_scope: &NsScope,
    active_del_ids: &mut BTreeSet<String>,
) {
    let (_, parent_local) = parent_scope.resolve_tag(&parent.tag);
    let parent_is_flag = {
        let (pns, _) = parent_scope.resolve_tag(&parent.tag);
        is_word_ns(pns) && is_flag_parent(parent_local)
    };

    let old_children = std::mem::take(&mut parent.children);
    for node in old_children {
        match node {
            XmlNode::Element(mut el) => {
                let (ns, local) = parent_scope.resolve_tag(&el.tag);
                if is_word_ns(ns) {
                    if matches!(local, "customXmlDelRangeStart" | "customXmlMoveFromRangeStart") {
                        let id = el.get_w_attr("id").unwrap_or("").to_string();
                        active_del_ids.insert(id);
                        continue;
                    }
                    if matches!(local, "customXmlDelRangeEnd" | "customXmlMoveFromRangeEnd") {
                        let id = el.get_w_attr("id").unwrap_or("");
                        active_del_ids.remove(id);
                        continue;
                    }
                    if is_removed_wrapper(local)
                        || local == "cellIns"
                        || local == "cellMerge"
                        || is_change_record(local)
                        || is_range_marker(local)
                    {
                        continue;
                    }
                    if is_kept_wrapper(local) {
                        if parent_is_flag {
                            continue;
                        }
                        let inner_scope = parent_scope.push_element(&el);
                        unwrap_and_strip_content(&mut el, &inner_scope, active_del_ids);
                        parent.children.extend(el.children);
                        continue;
                    }
                    if matches!(local, "sdt" | "customXml") && !active_del_ids.is_empty() {
                        let is_sdt = local == "sdt";
                        let el_scope = parent_scope.push_element(&el);
                        unwrap_and_strip_content(&mut el, &el_scope, active_del_ids);
                        if is_sdt {
                            if let Some(sc) = el
                                .children
                                .into_iter()
                                .find_map(|n| match n {
                                    XmlNode::Element(c) if c.local() == "sdtContent" => Some(c),
                                    _ => None,
                                })
                            {
                                parent.children.extend(sc.children);
                            }
                        } else {
                            for child in el.children {
                                let is_pr = matches!(&child, XmlNode::Element(c) if {
                                    let (cns, cl) = el_scope.resolve_tag(&c.tag);
                                    is_word_ns(cns) && cl == "customXmlPr"
                                });
                                if !is_pr {
                                    parent.children.push(child);
                                }
                            }
                        }
                        continue;
                    }
                }
                let el_scope = parent_scope.push_element(&el);
                let had_children = !el.children.is_empty();
                unwrap_and_strip_content(&mut el, &el_scope, active_del_ids);
                let (ens, elocal) = el_scope.resolve_tag(&el.tag);
                if is_word_ns(ens) && elocal == "hyperlink" && had_children && el.children.is_empty() {
                    continue;
                }
                parent.children.push(XmlNode::Element(el));
            }
            other => parent.children.push(other),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn drops_deleted_para_sect_pr_when_merging_into_sdt_wrapper() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body>
            <w:p><w:pPr><w:rPr><w:del w:id="1"/></w:rPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr><w:r><w:t xml:space="preserve">Lead </w:t></w:r></w:p>
            <w:sdt><w:sdtContent><w:p><w:r><w:t>Body</w:t></w:r></w:p></w:sdtContent></w:sdt>
            </w:body></w:document>"#
        );
        let mut doc = XmlDoc::parse(&xml).unwrap();
        accept_in_doc(&mut doc);
        let sdt_p = doc
            .root
            .first_child("body")
            .unwrap()
            .first_child("sdt")
            .unwrap()
            .first_child("sdtContent")
            .unwrap()
            .first_child("p")
            .unwrap();
        assert_eq!(sdt_p.word_text(), "Lead Body");
        assert!(sdt_p
            .first_w_child("pPr")
            .and_then(|ppr| ppr.first_w_child("sectPr"))
            .is_none());
    }

    #[test]
    fn ignores_drawingml_move_to_and_comments() {
        let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body><w:p><!-- <w:ins/> --><w:r><w:drawing><a:path><a:moveTo/></a:path></w:drawing><w:t>ok</w:t></w:r></w:p></w:body></w:document>"#;
        assert!(!part_has_tracked_changes(xml));
    }

    #[test]
    fn detects_strict_ooxml_tracked_changes() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_STRICT_NS}"><w:body><w:p><w:ins w:id="1"><w:r><w:t>new</w:t></w:r></w:ins></w:p></w:body></w:document>"#
        );
        assert!(part_has_tracked_changes(&xml));
        let mut doc = XmlDoc::parse(&xml).unwrap();
        accept_in_doc(&mut doc);
        assert!(!doc_has_tracked_changes(&doc));
        assert_eq!(doc.root.word_text(), "new");
    }

    #[test]
    fn joins_paragraphs_on_deleted_mark_and_drops_deleted_rows_and_tables() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body>
            <w:p><w:pPr><w:rPr><w:del w:id="1"/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">Hello </w:t></w:r><w:del><w:r><w:delText>OLD</w:delText></w:r></w:del></w:p>
            <w:p><w:r><w:t>world</w:t></w:r></w:p>
            <w:tbl><w:tr><w:trPr><w:del w:id="2"/></w:trPr><w:tc><w:p><w:r><w:t>gone</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            </w:body></w:document>"#
        );
        let mut doc = XmlDoc::parse(&xml).unwrap();
        accept_in_doc(&mut doc);
        let body = doc.root.first_child("body").unwrap();
        let paras: Vec<_> = body.child_elements().filter(|c| c.local() == "p").collect();
        assert_eq!(paras.len(), 1);
        assert_eq!(paras[0].word_text(), "Hello world");
        assert!(body.first_child("tbl").is_none());
        assert!(!doc_has_tracked_changes(&doc));
    }

    #[test]
    fn unwraps_ins_and_move_to_and_removes_change_records_and_markers() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body><w:p><w:pPr><w:pPrChange w:id="1"><w:pPr/></w:pPrChange></w:pPr><w:moveFromRangeStart w:id="2" w:name="m1"/><w:moveFrom w:id="3"><w:r><w:t>Away</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="2"/><w:ins w:id="4"><w:r><w:rPr><w:b/><w:rPrChange w:id="5"><w:rPr/></w:rPrChange></w:rPr><w:t>Kept</w:t></w:r></w:ins></w:p></w:body></w:document>"#
        );
        let mut doc = XmlDoc::parse(&xml).unwrap();
        accept_in_doc(&mut doc);
        assert!(!doc_has_tracked_changes(&doc));
        assert_eq!(doc.root.word_text(), "Kept");
    }

    #[test]
    fn joins_deleted_para_mark_into_wholly_deleted_sdt_before_step_2b() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body>
            <w:p><w:pPr><w:rPr><w:del w:id="1"/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">Lead </w:t></w:r></w:p>
            <w:sdt><w:sdtPr><w:id w:val="300"/></w:sdtPr><w:sdtContent>
              <w:p><w:pPr><w:rPr><w:del w:id="2"/></w:rPr></w:pPr><w:del w:id="3"><w:r><w:delText>Gone</w:delText></w:r></w:del></w:p>
            </w:sdtContent></w:sdt>
            <w:p><w:r><w:t>Tail</w:t></w:r></w:p>
            </w:body></w:document>"#
        );
        let mut doc = XmlDoc::parse(&xml).unwrap();
        accept_in_doc(&mut doc);
        let body = doc.root.first_child("body").unwrap();
        // Step 2 merges "Lead " into the sdt's paragraph (making it non-empty so Step 2b keeps it).
        let sdt = body.first_child("sdt").expect("sdt should survive after Lead merges into it");
        assert_eq!(sdt.word_text(), "Lead ");
        let tail_p = body.child_elements().find(|c| c.local() == "p").unwrap();
        assert_eq!(tail_p.word_text(), "Tail");
        assert!(!doc_has_tracked_changes(&doc));
    }

    #[test]
    fn unwraps_deleted_sdt_wrapped_with_custom_xml_del_range() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body><w:p>
            <w:r><w:t xml:space="preserve">Keep </w:t></w:r>
            <w:customXmlDelRangeStart w:id="10" w:author="A" w:date="2026-01-01T00:00:00Z"/>
            <w:sdt><w:sdtPr><w:id w:val="201"/></w:sdtPr><w:sdtContent>
              <w:customXmlDelRangeEnd w:id="10"/>
              <w:del w:id="11"><w:r><w:delText>Old</w:delText></w:r></w:del>
              <w:customXmlDelRangeStart w:id="12" w:author="A" w:date="2026-01-01T00:00:00Z"/>
            </w:sdtContent></w:sdt>
            <w:customXmlDelRangeEnd w:id="12"/>
            <w:r><w:t>end.</w:t></w:r>
            </w:p></w:body></w:document>"#
        );
        let mut doc = XmlDoc::parse(&xml).unwrap();
        accept_in_doc(&mut doc);
        let p = doc.root.first_child("body").unwrap().first_child("p").unwrap();
        assert!(p.first_child("sdt").is_none(), "deleted w:sdt shell must be removed");
        assert_eq!(p.word_text(), "Keep end.");
        assert!(!doc_has_tracked_changes(&doc));
    }

    #[test]
    fn preserves_later_sdts_after_accepting_struck_out_block_sdt_and_nested_move_from() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body>
            <w:customXmlDelRangeStart w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/>
            <w:sdt><w:sdtPr><w:id w:val="100"/></w:sdtPr><w:sdtContent>
              <w:customXmlDelRangeEnd w:id="1"/>
              <w:customXmlMoveFromRangeStart w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"/>
              <w:sdt><w:sdtPr><w:id w:val="101"/></w:sdtPr><w:sdtContent>
                <w:customXmlMoveFromRangeEnd w:id="3"/>
                <w:p><w:pPr><w:rPr><w:del w:id="4"/></w:rPr></w:pPr><w:del w:id="5"><w:r><w:delText>Gone</w:delText></w:r></w:del></w:p>
                <w:customXmlMoveFromRangeStart w:id="6" w:author="A" w:date="2026-01-01T00:00:00Z"/>
              </w:sdtContent></w:sdt>
              <w:customXmlMoveFromRangeEnd w:id="6"/>
              <w:customXmlDelRangeStart w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"/>
            </w:sdtContent></w:sdt>
            <w:customXmlDelRangeEnd w:id="2"/>
            <w:sdt><w:sdtPr><w:id w:val="501"/></w:sdtPr><w:sdtContent>
              <w:p><w:r><w:t>Surviving block</w:t></w:r></w:p>
            </w:sdtContent></w:sdt>
            <w:p><w:sdt><w:sdtPr><w:id w:val="502"/></w:sdtPr><w:sdtContent>
              <w:r><w:t>Surviving inline</w:t></w:r>
            </w:sdtContent></w:sdt></w:p>
            </w:body></w:document>"#
        );
        let mut doc = XmlDoc::parse(&xml).unwrap();
        accept_in_doc(&mut doc);
        let body = doc.root.first_child("body").unwrap();
        let mut sdt_ids = Vec::new();
        fn collect(el: &XmlElement, out: &mut Vec<String>) {
            for child in el.child_elements() {
                if child.local() == "sdt" {
                    let id = child
                        .first_child("sdtPr")
                        .and_then(|pr| pr.first_child("id"))
                        .and_then(|n| n.get_w_attr("val"))
                        .unwrap_or("")
                        .to_string();
                    out.push(id);
                }
                collect(child, out);
            }
        }
        collect(body, &mut sdt_ids);
        assert_eq!(sdt_ids, vec!["501".to_string(), "502".to_string()]);
        assert!(!doc_has_tracked_changes(&doc));
    }
}
