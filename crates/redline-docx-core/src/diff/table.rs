use crate::diff::blocks::{diff_blocks_inner, mark_whole_paragraph};
use crate::diff::ids::{IdGen, AUTHOR_DELETED, AUTHOR_INSERTED, AUTHOR_MOVED};
use crate::diff::inline::{
    emit_tracked_custom_xml, emit_tracked_sdt, emit_whole_paragraph_content,
    set_para_mark_change, ChangeMode, DiffContext, SdtViewTrack,
};
use crate::xml_tree::{canonicalize_ppr, insert_tcpr_child, insert_trpr_child, XmlElement, XmlNode};
use similar::{capture_diff_slices, Algorithm, DiffOp};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Debug, Clone)]
struct RowCell {
    tc: XmlElement,
    /// Nested `<w:sdt>`/`<w:customXml>` shells (outermost first) wrapping this `w:tc`,
    /// with empty `w:sdtContent`/body so we write the wrapper back intact.
    sdt_shells: Vec<XmlElement>,
}

impl RowCell {
    fn wrap_output(&self, emitted_tc: XmlElement) -> XmlElement {
        let mut cur = emitted_tc;
        for shell in self.sdt_shells.iter().rev() {
            let mut out = shell.clone();
            if out.local() == "sdt" {
                if let Some(sc) = out.first_child_mut("sdtContent") {
                    sc.children = vec![XmlNode::Element(cur)];
                }
            } else {
                out.children.retain(|n| matches!(n, XmlNode::Element(e) if e.local() == "customXmlPr"));
                out.children.push(XmlNode::Element(cur));
            }
            cur = out;
        }
        cur
    }

    fn wrap_output_tracked(
        &self,
        emitted_tc: XmlElement,
        mode: ChangeMode,
        ids: &mut IdGen,
    ) -> Vec<XmlNode> {
        let mut cur = vec![XmlNode::Element(emitted_tc)];
        for shell in self.sdt_shells.iter().rev() {
            let mut out = shell.clone();
            if out.local() == "sdt" {
                if let Some(sc) = out.first_child_mut("sdtContent") {
                    sc.children = cur;
                }
                cur = emit_tracked_sdt(out, mode, ids);
            } else {
                out.children.retain(|n| matches!(n, XmlNode::Element(e) if e.local() == "customXmlPr"));
                out.children.extend(cur);
                cur = emit_tracked_custom_xml(out, mode, ids);
            }
        }
        cur
    }
}

fn strip_sdt_id(shell: &mut XmlElement) {
    if shell.local() == "sdt" {
        if let Some(pr) = shell.first_child_mut("sdtPr") {
            pr.remove_child_elements(|c| c.local() == "id");
        }
    }
}

fn sdt_id_of(shell: &XmlElement) -> Option<String> {
    if shell.local() == "sdt" {
        shell
            .first_child("sdtPr")
            .and_then(|pr| pr.first_child("id"))
            .and_then(|id| id.get_w_attr("val"))
            .map(String::from)
    } else {
        None
    }
}

#[derive(Debug, Clone)]
struct RowWrapper {
    instance_id: usize,
    from_orig: bool,
    shell: XmlElement,
}

#[derive(Debug, Clone)]
struct TableRow {
    tr: XmlElement,
    wrappers: Vec<RowWrapper>,
}

fn sdt_pr_val(shell: &XmlElement, prop_local: &str) -> Option<String> {
    if shell.local() == "sdt" {
        shell
            .first_child("sdtPr")
            .and_then(|pr| pr.first_child(prop_local))
            .and_then(|el| el.get_w_attr("val"))
            .filter(|v| !v.is_empty())
            .map(String::from)
    } else {
        None
    }
}

fn is_repeating_section_item(shell: &XmlElement) -> bool {
    shell.local() == "sdt"
        && shell
            .first_child("sdtPr")
            .map(|pr| pr.child_elements().any(|c| c.local() == "repeatingSectionItem"))
            .unwrap_or(false)
}

fn row_wrapper_shells_compatible(orig: &XmlElement, mod_s: &XmlElement) -> bool {
    if orig.local() != mod_s.local() {
        return false;
    }
    if orig.local() == "customXml" {
        return orig.get_w_attr("uri") == mod_s.get_w_attr("uri")
            && orig.get_w_attr("element") == mod_s.get_w_attr("element");
    }
    if is_repeating_section_item(orig) != is_repeating_section_item(mod_s) {
        return false;
    }
    for prop in ["id", "tag", "alias"] {
        if let (Some(a), Some(b)) = (sdt_pr_val(orig, prop), sdt_pr_val(mod_s, prop)) {
            if a != b {
                return false;
            }
        }
    }
    true
}

/// Pair `orig` row wrappers to `mod` row wrappers 1-to-1 so rows emitted from
/// `orig` (deleted/moved/split) stay inside the matching modified outer wrapper
/// (e.g. a repeating section) instead of splitting it.
fn pair_orig_row_wrappers(
    orig_rows: &[TableRow],
    mod_rows: &[TableRow],
    equal_pairs: &[(usize, usize)],
) -> BTreeMap<usize, RowWrapper> {
    let mut orig_to_mod: BTreeMap<usize, RowWrapper> = BTreeMap::new();
    let mut used_mod: BTreeSet<usize> = BTreeSet::new();

    // Pass 1: pair aligned wrappers from matched Equal rows.
    for &(oi, mi) in equal_pairs {
        for (ow, mw) in orig_rows[oi].wrappers.iter().zip(mod_rows[mi].wrappers.iter()) {
            if orig_to_mod.contains_key(&ow.instance_id) || used_mod.contains(&mw.instance_id) {
                continue;
            }
            if row_wrapper_shells_compatible(&ow.shell, &mw.shell) {
                orig_to_mod.insert(ow.instance_id, mw.clone());
                used_mod.insert(mw.instance_id);
            }
        }
    }

    // Pass 2: fallback for unpaired non-repeatingSectionItem wrappers (e.g. when
    // every row in a section was replaced). Match at the same depth by id first,
    // then by tag or alias (still rejecting conflicting non-empty ids).
    let mut orig_unique: BTreeMap<usize, (usize, &RowWrapper)> = BTreeMap::new();
    for row in orig_rows {
        for (depth, w) in row.wrappers.iter().enumerate() {
            orig_unique.entry(w.instance_id).or_insert((depth, w));
        }
    }
    let mut mod_unique: BTreeMap<usize, (usize, &RowWrapper)> = BTreeMap::new();
    for row in mod_rows {
        for (depth, w) in row.wrappers.iter().enumerate() {
            mod_unique.entry(w.instance_id).or_insert((depth, w));
        }
    }

    // Pass 2a: exact matching non-empty w:id at the same depth.
    for (&oid, &(odepth, ow)) in &orig_unique {
        if orig_to_mod.contains_key(&oid) || is_repeating_section_item(&ow.shell) {
            continue;
        }
        let Some(orig_id) = sdt_pr_val(&ow.shell, "id") else {
            continue;
        };
        if let Some((&mid, &(_, mw))) = mod_unique.iter().find(|(&mid, &(mdepth, mw))| {
            !used_mod.contains(&mid)
                && mdepth == odepth
                && !is_repeating_section_item(&mw.shell)
                && sdt_pr_val(&mw.shell, "id").as_deref() == Some(orig_id.as_str())
                && row_wrapper_shells_compatible(&ow.shell, &mw.shell)
        }) {
            orig_to_mod.insert(oid, mw.clone());
            used_mod.insert(mid);
        }
    }

    // Pass 2b: exact matching non-empty w:tag or w:alias at the same depth.
    for (&oid, &(odepth, ow)) in &orig_unique {
        if orig_to_mod.contains_key(&oid) || is_repeating_section_item(&ow.shell) {
            continue;
        }
        let orig_tag = sdt_pr_val(&ow.shell, "tag");
        let orig_alias = sdt_pr_val(&ow.shell, "alias");
        if orig_tag.is_none() && orig_alias.is_none() {
            continue;
        }
        if let Some((&mid, &(_, mw))) = mod_unique.iter().find(|(&mid, &(mdepth, mw))| {
            if used_mod.contains(&mid)
                || mdepth != odepth
                || is_repeating_section_item(&mw.shell)
                || !row_wrapper_shells_compatible(&ow.shell, &mw.shell)
            {
                return false;
            }
            let tag_match = orig_tag.is_some() && sdt_pr_val(&mw.shell, "tag") == orig_tag;
            let alias_match = orig_alias.is_some() && sdt_pr_val(&mw.shell, "alias") == orig_alias;
            tag_match || alias_match
        }) {
            orig_to_mod.insert(oid, mw.clone());
            used_mod.insert(mid);
        }
    }

    orig_to_mod
}

fn remap_orig_wrappers(
    wrappers: &[RowWrapper],
    orig_to_mod: &BTreeMap<usize, RowWrapper>,
) -> Vec<RowWrapper> {
    wrappers
        .iter()
        .map(|w| orig_to_mod.get(&w.instance_id).cloned().unwrap_or_else(|| w.clone()))
        .collect()
}

struct RowWrapperBuilder {
    out: Vec<XmlNode>,
    open: Vec<(RowWrapper, Vec<XmlNode>, SdtViewTrack)>,
    used_mod_sdt_ids: BTreeSet<String>,
    emitted_sdt_ids: BTreeSet<String>,
}

impl RowWrapperBuilder {
    fn new(mod_rows: &[TableRow]) -> Self {
        let mut used_mod_sdt_ids = BTreeSet::new();
        for mr in mod_rows {
            for w in &mr.wrappers {
                if let Some(id) = sdt_id_of(&w.shell) {
                    used_mod_sdt_ids.insert(id);
                }
            }
        }
        Self {
            out: Vec::new(),
            open: Vec::new(),
            used_mod_sdt_ids,
            emitted_sdt_ids: BTreeSet::new(),
        }
    }

    fn pop_one(&mut self, ids: &mut IdGen) {
        let Some((wrapper, kids, track)) = self.open.pop() else {
            return;
        };
        if kids.is_empty() {
            return;
        }
        let mut shell = wrapper.shell;
        if let Some(id) = sdt_id_of(&shell) {
            if self.emitted_sdt_ids.contains(&id)
                || (wrapper.from_orig && self.used_mod_sdt_ids.contains(&id))
            {
                strip_sdt_id(&mut shell);
            } else {
                self.emitted_sdt_ids.insert(id);
            }
        }
        let nodes = if shell.local() == "sdt" {
            if let Some(sc) = shell.first_child_mut("sdtContent") {
                sc.children = kids;
            }
            if let Some(cm) = track.whole_change_mode() {
                emit_tracked_sdt(shell, cm, ids)
            } else {
                vec![XmlNode::Element(shell)]
            }
        } else {
            shell
                .children
                .retain(|n| matches!(n, XmlNode::Element(e) if e.local() == "customXmlPr"));
            shell.children.extend(kids);
            if let Some(cm) = track.whole_change_mode() {
                emit_tracked_custom_xml(shell, cm, ids)
            } else {
                vec![XmlNode::Element(shell)]
            }
        };
        if let Some((_, parent_kids, _)) = self.open.last_mut() {
            parent_kids.extend(nodes);
        } else {
            self.out.extend(nodes);
        }
    }

    fn push_row(&mut self, row: XmlElement, wrappers: &[RowWrapper], mode: ChangeMode, ids: &mut IdGen) {
        let common = self
            .open
            .iter()
            .zip(wrappers.iter())
            .take_while(|((ow, _, _), w)| {
                ow.from_orig == w.from_orig && ow.instance_id == w.instance_id
            })
            .count();
        while self.open.len() > common {
            self.pop_one(ids);
        }
        for w in &wrappers[common..] {
            self.open.push((w.clone(), Vec::new(), SdtViewTrack::default()));
        }
        for (_, _, track) in &mut self.open {
            track.record(mode);
        }
        if let Some((_, top_kids, _)) = self.open.last_mut() {
            top_kids.push(XmlNode::Element(row));
        } else {
            self.out.push(XmlNode::Element(row));
        }
    }

    fn finish(mut self, ids: &mut IdGen) -> Vec<XmlNode> {
        while !self.open.is_empty() {
            self.pop_one(ids);
        }
        self.out
    }
}

fn collect_row_cells_rec(
    container: &XmlElement,
    shells: &mut Vec<(XmlElement, bool)>,
    out: &mut Vec<RowCell>,
) {
    for el in container.child_elements() {
        match el.local() {
            "tc" => {
                let my_shells = shells
                    .iter_mut()
                    .map(|(shell, emitted)| {
                        let mut cloned = shell.clone();
                        if *emitted {
                            strip_sdt_id(&mut cloned);
                        }
                        *emitted = true;
                        cloned
                    })
                    .collect();
                out.push(RowCell {
                    tc: el.clone(),
                    sdt_shells: my_shells,
                });
            }
            "sdt" => {
                if let Some(sc) = el.first_child("sdtContent") {
                    let mut shell = el.clone();
                    if let Some(ssc) = shell.first_child_mut("sdtContent") {
                        ssc.children.clear();
                    }
                    shells.push((shell, false));
                    collect_row_cells_rec(sc, shells, out);
                    shells.pop();
                }
            }
            "customXml" => {
                let mut shell = el.clone();
                shell.children.retain(|n| matches!(n, XmlNode::Element(e) if e.local() == "customXmlPr"));
                shells.push((shell, false));
                collect_row_cells_rec(el, shells, out);
                shells.pop();
            }
            _ => {}
        }
    }
}

/// Extract cells from a `w:tr`, transparently recursing through nested `w:sdt`/`w:customXml` and preserving wrappers.
fn extract_row_cells(row: &XmlElement) -> Vec<RowCell> {
    let mut cells = Vec::new();
    let mut shells = Vec::new();
    collect_row_cells_rec(row, &mut shells, &mut cells);
    cells
}

fn collect_table_rows_wrapped_rec(
    container: &XmlElement,
    from_orig: bool,
    next_id: &mut usize,
    stack: &mut Vec<RowWrapper>,
    rows: &mut Vec<TableRow>,
) {
    for el in container.child_elements() {
        match el.local() {
            "tr" => rows.push(TableRow {
                tr: el.clone(),
                wrappers: stack.clone(),
            }),
            "sdt" => {
                if let Some(sc) = el.first_child("sdtContent") {
                    let mut shell = el.clone();
                    if let Some(ssc) = shell.first_child_mut("sdtContent") {
                        ssc.children.clear();
                    }
                    let id = *next_id;
                    *next_id += 1;
                    stack.push(RowWrapper {
                        instance_id: id,
                        from_orig,
                        shell,
                    });
                    collect_table_rows_wrapped_rec(sc, from_orig, next_id, stack, rows);
                    stack.pop();
                }
            }
            "customXml" => {
                let mut shell = el.clone();
                shell
                    .children
                    .retain(|n| matches!(n, XmlNode::Element(e) if e.local() == "customXmlPr"));
                let id = *next_id;
                *next_id += 1;
                stack.push(RowWrapper {
                    instance_id: id,
                    from_orig,
                    shell,
                });
                collect_table_rows_wrapped_rec(el, from_orig, next_id, stack, rows);
                stack.pop();
            }
            _ => {}
        }
    }
}

fn extract_table_rows_wrapped(tbl: &XmlElement, from_orig: bool) -> Vec<TableRow> {
    let mut rows = Vec::new();
    let mut stack = Vec::new();
    let mut next_id = 0usize;
    collect_table_rows_wrapped_rec(tbl, from_orig, &mut next_id, &mut stack, &mut rows);
    rows
}

/// Recursively unwrap any `w:sdt`/`w:customXml` wrappers (including repeating sections) around `w:tr` rows inside a `w:tbl`.
pub fn extract_table_rows(tbl: &XmlElement) -> Vec<XmlElement> {
    extract_table_rows_wrapped(tbl, false)
        .into_iter()
        .map(|r| r.tr)
        .collect()
}

fn cell_grid_span(tc: &XmlElement) -> usize {
    tc.first_child("tcPr")
        .and_then(|p| p.first_child("gridSpan"))
        .and_then(|g| g.get_w_attr("val"))
        .and_then(|s| s.parse::<usize>().ok())
        .unwrap_or(1)
        .max(1)
}

fn cell_vmerge(tc: &XmlElement) -> Option<String> {
    let vm = tc.first_child("tcPr")?.first_child("vMerge")?;
    Some(vm.get_w_attr("val").unwrap_or("continue").to_string())
}

fn row_grid_signature(row: &XmlElement) -> Vec<(usize, Option<String>)> {
    extract_row_cells(row)
        .into_iter()
        .map(|c| (cell_grid_span(&c.tc), cell_vmerge(&c.tc)))
        .collect()
}

fn row_text_sig(row: &XmlElement) -> String {
    let cells: Vec<String> = extract_row_cells(row)
        .into_iter()
        .map(|c| c.tc.word_text().trim().to_string())
        .collect();
    cells.join("\u{001f}")
}

fn row_is_movable(row: &XmlElement) -> bool {
    let sig = row_text_sig(row).replace('\u{001f}', " ");
    let trimmed = sig.trim();
    trimmed.split_whitespace().count() >= 2 || trimmed.chars().count() >= 8
}

fn row_similarity(a: &str, b: &str) -> f64 {
    if a == b {
        return 1.0;
    }
    if a.is_empty() && b.is_empty() {
        return 1.0;
    }
    let wa: Vec<&str> = a.split_whitespace().collect();
    let wb: Vec<&str> = b.split_whitespace().collect();
    if wa.is_empty() || wb.is_empty() {
        return 0.0;
    }
    let ops = capture_diff_slices(Algorithm::Myers, &wa, &wb);
    let mut eq = 0usize;
    for op in ops {
        if let DiffOp::Equal { len, .. } = op {
            eq += len;
        }
    }
    (2.0 * eq as f64) / ((wa.len() + wb.len()) as f64)
}

fn mark_cell_contents(
    tc: &XmlElement,
    mode: ChangeMode,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
    cell_flag: Option<(&str, &str)>,
    move_name: Option<&str>,
) -> Result<XmlElement, String> {
    let mut cell = XmlElement::new(tc.tag.clone());
    cell.attrs = tc.attrs.clone();
    let mut tcpr = tc.first_child("tcPr").cloned();
    if let Some((flag, author)) = cell_flag {
        let mut tp = tcpr.unwrap_or_else(|| XmlElement::w(&ids.prefix, "tcPr"));
        tp.remove_child_elements(|c| matches!(c.local(), "cellIns" | "cellDel"));
        insert_tcpr_child(&mut tp, ids.make_wrapper(flag, author));
        tcpr = Some(tp);
    }
    if let Some(tp) = tcpr {
        cell.children.push(XmlNode::Element(tp));
    }

    let mut has_p = false;
    for child in tc.child_elements() {
        match child.local() {
            "tcPr" => {}
            "p" => {
                has_p = true;
                if let Some(mname) = move_name {
                    cell.children.push(XmlNode::Element(mark_moved_cell_para(
                        child, mode, mname, ctx, ids, is_orig,
                    )));
                } else {
                    cell.children.push(XmlNode::Element(mark_whole_paragraph(
                        child, mode, ctx, ids, is_orig,
                    )));
                }
            }
            "tbl" => {
                cell.children.push(XmlNode::Element(mark_whole_table(
                    child, mode, ctx, ids, is_orig,
                )?));
            }
            "sdt" => {
                let mut cloned = child.clone();
                if let Some(sc) = cloned.first_child_mut("sdtContent") {
                    let old = std::mem::take(&mut sc.children);
                    for node in old {
                        match node {
                            XmlNode::Element(el) if el.local() == "p" => {
                                has_p = true;
                                if let Some(mname) = move_name {
                                    sc.children.push(XmlNode::Element(mark_moved_cell_para(
                                        &el, mode, mname, ctx, ids, is_orig,
                                    )));
                                } else {
                                    sc.children.push(XmlNode::Element(mark_whole_paragraph(
                                        &el, mode, ctx, ids, is_orig,
                                    )));
                                }
                            }
                            XmlNode::Element(el) if el.local() == "tbl" => {
                                sc.children.push(XmlNode::Element(mark_whole_table(
                                    &el, mode, ctx, ids, is_orig,
                                )?));
                            }
                            XmlNode::Element(el)
                                if is_orig
                                    && matches!(
                                        el.local(),
                                        "bookmarkStart"
                                            | "bookmarkEnd"
                                            | "commentRangeStart"
                                            | "commentRangeEnd"
                                    ) => {}
                            other => sc.children.push(other),
                        }
                    }
                }
                cell.children.extend(emit_tracked_sdt(cloned, mode, ids));
            }
            "bookmarkStart" | "bookmarkEnd" | "commentRangeStart" | "commentRangeEnd"
                if is_orig => {}
            _ => {
                cell.children.push(XmlNode::Element(child.clone()));
            }
        }
    }
    if !has_p {
        let empty_p = XmlElement::w(&ids.prefix, "p");
        cell.children.push(XmlNode::Element(mark_whole_paragraph(
            &empty_p, mode, ctx, ids, is_orig,
        )));
    }
    Ok(cell)
}

fn mark_moved_cell_para(
    p: &XmlElement,
    mode: ChangeMode,
    move_name: &str,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
) -> XmlElement {
    let mut out = XmlElement::new(p.tag.clone());
    out.attrs = p.attrs.clone();
    let mut ppr = p
        .first_child("pPr")
        .cloned()
        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "pPr"));
    if is_orig {
        crate::numbering::remap_ppr_num_id(&mut ppr, ctx.num_id_map);
    }
    let (flag, r_start, r_end) = if mode == ChangeMode::MoveFrom {
        ("moveFrom", "moveFromRangeStart", "moveFromRangeEnd")
    } else {
        ("moveTo", "moveToRangeStart", "moveToRangeEnd")
    };
    set_para_mark_change(&mut ppr, ids, flag, AUTHOR_MOVED);
    canonicalize_ppr(&mut ppr);
    out.children.push(XmlNode::Element(ppr));

    let (rid, start_el) = ids.make_range_start(r_start, move_name);
    let end_el = ids.make_range_end(r_end, &rid);
    out.children.push(XmlNode::Element(start_el));
    let pstyle = p
        .first_child("pPr")
        .and_then(|pp| pp.first_child("pStyle"))
        .and_then(|s| s.get_w_attr("val"));
    let content = emit_whole_paragraph_content(p, mode, pstyle, ctx, ids, is_orig);
    out.children.extend(content);
    out.children.push(XmlNode::Element(end_el));
    out
}

/// Mark an entire table row as inserted or deleted (`w:trPr/w:ins|w:del` + every cell's blocks).
pub fn mark_whole_row(
    row: &XmlElement,
    mode: ChangeMode,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
) -> Result<XmlElement, String> {
    mark_whole_row_with_move(row, mode, None, ctx, ids, is_orig)
}

fn mark_whole_row_with_move(
    row: &XmlElement,
    mode: ChangeMode,
    move_name: Option<&str>,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
) -> Result<XmlElement, String> {
    let mut out = XmlElement::new(row.tag.clone());
    out.attrs = row.attrs.clone();
    let (flag, author) = if matches!(mode, ChangeMode::Delete | ChangeMode::MoveFrom) {
        ("del", if mode == ChangeMode::MoveFrom { AUTHOR_MOVED } else { AUTHOR_DELETED })
    } else {
        ("ins", if mode == ChangeMode::MoveTo { AUTHOR_MOVED } else { AUTHOR_INSERTED })
    };

    if let Some(tbl_pr_ex) = row.first_child("tblPrEx") {
        out.children.push(XmlNode::Element(tbl_pr_ex.clone()));
    }
    let mut trpr = row
        .first_child("trPr")
        .cloned()
        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "trPr"));
    trpr.remove_child_elements(|c| matches!(c.local(), "ins" | "del"));
    insert_trpr_child(&mut trpr, ids.make_wrapper(flag, author));
    out.children.push(XmlNode::Element(trpr));

    for el in row.child_elements() {
        if matches!(el.local(), "tblPrEx" | "trPr") {
            continue;
        }
        if el.local() == "tc" {
            let cell = mark_cell_contents(&el.clone(), mode, ctx, ids, is_orig, None, move_name)?;
            out.children.push(XmlNode::Element(cell));
        } else if el.local() == "sdt" {
            let mut cloned = el.clone();
            if let Some(sc) = cloned.first_child_mut("sdtContent") {
                let mut new_kids = Vec::new();
                for inner in &sc.children {
                    if let XmlNode::Element(iel) = inner {
                        if iel.local() == "tc" {
                            new_kids.push(XmlNode::Element(mark_cell_contents(
                                iel, mode, ctx, ids, is_orig, None, move_name,
                            )?));
                        } else {
                            new_kids.push(inner.clone());
                        }
                    } else {
                        new_kids.push(inner.clone());
                    }
                }
                sc.children = new_kids;
            }
            out.children.extend(emit_tracked_sdt(cloned, mode, ids));
        } else if is_orig
            && matches!(
                el.local(),
                "bookmarkStart" | "bookmarkEnd" | "commentRangeStart" | "commentRangeEnd"
            )
        {
            continue;
        } else {
            out.children.push(XmlNode::Element(el.clone()));
        }
    }
    Ok(out)
}

pub fn mark_whole_table(
    tbl: &XmlElement,
    mode: ChangeMode,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
) -> Result<XmlElement, String> {
    let mut out = XmlElement::new(tbl.tag.clone());
    out.attrs = tbl.attrs.clone();
    if let Some(tp) = tbl.first_child("tblPr") {
        out.children.push(XmlNode::Element(tp.clone()));
    }
    if let Some(tg) = tbl.first_child("tblGrid") {
        out.children.push(XmlNode::Element(tg.clone()));
    }
    let rows = extract_table_rows_wrapped(tbl, is_orig);
    let mut rb = RowWrapperBuilder::new(if is_orig { &[] } else { &rows });
    for row in &rows {
        let marked = mark_whole_row(&row.tr, mode, ctx, ids, is_orig)?;
        rb.push_row(marked, &row.wrappers, mode, ids);
    }
    out.children.extend(rb.finish(ids));
    Ok(out)
}

#[derive(Debug, Clone, Copy)]
enum ColOp {
    Keep(usize, usize),
    Del(usize),
    Ins(usize),
}

fn simple_uniform_col_count(rows: &[XmlElement]) -> Option<usize> {
    if rows.is_empty() {
        return None;
    }
    let mut cols: Option<usize> = None;
    for r in rows {
        let cells = extract_row_cells(r);
        if cells.is_empty() {
            return None;
        }
        for c in &cells {
            if cell_grid_span(&c.tc) != 1 || cell_vmerge(&c.tc).is_some() {
                return None;
            }
        }
        match cols {
            None => cols = Some(cells.len()),
            Some(n) if n != cells.len() => return None,
            _ => {}
        }
    }
    cols
}

fn compute_col_alignment(orig_rows: &[XmlElement], mod_rows: &[XmlElement]) -> Option<Vec<ColOp>> {
    let oc = simple_uniform_col_count(orig_rows)?;
    let mc = simple_uniform_col_count(mod_rows)?;
    if oc == mc {
        return None;
    }
    let o_col_sigs: Vec<String> = (0..oc)
        .map(|ci| {
            orig_rows
                .iter()
                .map(|r| extract_row_cells(r)[ci].tc.word_text().trim().to_string())
                .collect::<Vec<_>>()
                .join("\u{001e}")
        })
        .collect();
    let m_col_sigs: Vec<String> = (0..mc)
        .map(|ci| {
            mod_rows
                .iter()
                .map(|r| extract_row_cells(r)[ci].tc.word_text().trim().to_string())
                .collect::<Vec<_>>()
                .join("\u{001e}")
        })
        .collect();
    let o_refs: Vec<&str> = o_col_sigs.iter().map(String::as_str).collect();
    let m_refs: Vec<&str> = m_col_sigs.iter().map(String::as_str).collect();

    let ops = capture_diff_slices(Algorithm::Myers, &o_refs, &m_refs);
    let mut out = Vec::new();
    let mut kept = 0usize;
    for op in ops {
        match op {
            DiffOp::Equal {
                old_index,
                new_index,
                len,
            } => {
                for off in 0..len {
                    out.push(ColOp::Keep(old_index + off, new_index + off));
                    kept += 1;
                }
            }
            DiffOp::Delete {
                old_index,
                old_len,
                ..
            } => {
                for i in old_index..old_index + old_len {
                    out.push(ColOp::Del(i));
                }
            }
            DiffOp::Insert {
                new_index,
                new_len,
                ..
            } => {
                for i in new_index..new_index + new_len {
                    out.push(ColOp::Ins(i));
                }
            }
            DiffOp::Replace {
                old_index,
                old_len,
                new_index,
                new_len,
            } => {
                for i in old_index..old_index + old_len {
                    out.push(ColOp::Del(i));
                }
                for i in new_index..new_index + new_len {
                    out.push(ColOp::Ins(i));
                }
            }
        }
    }
    if kept == 0 {
        None
    } else {
        Some(out)
    }
}

fn empty_change_cell(mode: ChangeMode, ids: &mut IdGen) -> XmlElement {
    let mut tc = XmlElement::w(&ids.prefix, "tc");
    let mut tcpr = XmlElement::w(&ids.prefix, "tcPr");
    let (cflag, author, pflag) = if mode == ChangeMode::Delete {
        ("cellDel", AUTHOR_DELETED, "del")
    } else {
        ("cellIns", AUTHOR_INSERTED, "ins")
    };
    tcpr.children.push(XmlNode::Element(ids.make_wrapper(cflag, author)));
    tc.children.push(XmlNode::Element(tcpr));
    let mut p = XmlElement::w(&ids.prefix, "p");
    let mut ppr = XmlElement::w(&ids.prefix, "pPr");
    set_para_mark_change(&mut ppr, ids, pflag, author);
    canonicalize_ppr(&mut ppr);
    p.children.push(XmlNode::Element(ppr));
    tc.children.push(XmlNode::Element(p));
    tc
}

fn diff_table_with_col_alignment(
    orig_tbl: &XmlElement,
    mod_tbl: &XmlElement,
    orig_rows: &[TableRow],
    mod_rows: &[TableRow],
    col_ops: &[ColOp],
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Result<XmlElement, String> {
    let kept_cols: Vec<(usize, usize)> = col_ops
        .iter()
        .filter_map(|op| match *op {
            ColOp::Keep(o, m) => Some((o, m)),
            _ => None,
        })
        .collect();

    let proj_orig: Vec<String> = orig_rows
        .iter()
        .map(|r| {
            let cells = extract_row_cells(&r.tr);
            kept_cols
                .iter()
                .map(|&(o, _)| cells[o].tc.word_text().trim().to_string())
                .collect::<Vec<_>>()
                .join("\u{001f}")
        })
        .collect();
    let proj_mod: Vec<String> = mod_rows
        .iter()
        .map(|r| {
            let cells = extract_row_cells(&r.tr);
            kept_cols
                .iter()
                .map(|&(_, m)| cells[m].tc.word_text().trim().to_string())
                .collect::<Vec<_>>()
                .join("\u{001f}")
        })
        .collect();
    let o_refs: Vec<&str> = proj_orig.iter().map(String::as_str).collect();
    let m_refs: Vec<&str> = proj_mod.iter().map(String::as_str).collect();

    let ops = capture_diff_slices(Algorithm::Myers, &o_refs, &m_refs);
    let mut equal_pairs = Vec::new();
    for op in &ops {
        if let DiffOp::Equal {
            old_index,
            new_index,
            len,
        } = *op
        {
            for off in 0..len {
                equal_pairs.push((old_index + off, new_index + off));
            }
        }
    }
    let orig_to_mod = pair_orig_row_wrappers(orig_rows, mod_rows, &equal_pairs);
    let mut rb = RowWrapperBuilder::new(mod_rows);

    for op in ops {
        match op {
            DiffOp::Equal {
                old_index,
                new_index,
                len,
            } => {
                for off in 0..len {
                    let orow_w = &orig_rows[old_index + off];
                    let mrow_w = &mod_rows[new_index + off];
                    let orow = &orow_w.tr;
                    let mrow = &mrow_w.tr;
                    let ocells = extract_row_cells(orow);
                    let mcells = extract_row_cells(mrow);
                    let mut out_tr = XmlElement::new(mrow.tag.clone());
                    out_tr.attrs = mrow.attrs.clone();
                    if let Some(tbl_pr_ex) = mrow.first_child("tblPrEx") {
                        out_tr.children.push(XmlNode::Element(tbl_pr_ex.clone()));
                    }
                    if let Some(trpr) = mrow.first_child("trPr") {
                        out_tr.children.push(XmlNode::Element(trpr.clone()));
                    }
                    for cop in col_ops {
                        match *cop {
                            ColOp::Keep(oc, mc) => {
                                let diffed = diff_cell(&ocells[oc].tc, &mcells[mc].tc, ctx, ids)?;
                                out_tr.children.push(XmlNode::Element(mcells[mc].wrap_output(diffed)));
                            }
                            ColOp::Ins(mc) => {
                                let marked = mark_cell_contents(
                                    &mcells[mc].tc,
                                    ChangeMode::Insert,
                                    ctx,
                                    ids,
                                    false,
                                    Some(("cellIns", AUTHOR_INSERTED)),
                                    None,
                                )?;
                                out_tr.children.extend(mcells[mc].wrap_output_tracked(
                                    marked,
                                    ChangeMode::Insert,
                                    ids,
                                ));
                            }
                            ColOp::Del(oc) => {
                                let marked = mark_cell_contents(
                                    &ocells[oc].tc,
                                    ChangeMode::Delete,
                                    ctx,
                                    ids,
                                    true,
                                    Some(("cellDel", AUTHOR_DELETED)),
                                    None,
                                )?;
                                out_tr.children.extend(ocells[oc].wrap_output_tracked(
                                    marked,
                                    ChangeMode::Delete,
                                    ids,
                                ));
                            }
                        }
                    }
                    rb.push_row(out_tr, &mrow_w.wrappers, ChangeMode::Normal, ids);
                }
            }
            DiffOp::Delete {
                old_index,
                old_len,
                ..
            } => {
                for orow_w in &orig_rows[old_index..old_index + old_len] {
                    let orow = &orow_w.tr;
                    let ocells = extract_row_cells(orow);
                    let mut out_tr = XmlElement::new(orow.tag.clone());
                    out_tr.attrs = orow.attrs.clone();
                    if let Some(tbl_pr_ex) = orow.first_child("tblPrEx") {
                        out_tr.children.push(XmlNode::Element(tbl_pr_ex.clone()));
                    }
                    let mut trpr = orow
                        .first_child("trPr")
                        .cloned()
                        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "trPr"));
                    insert_trpr_child(&mut trpr, ids.make_wrapper("del", AUTHOR_DELETED));
                    out_tr.children.push(XmlNode::Element(trpr));
                    for cop in col_ops {
                        match *cop {
                            ColOp::Keep(oc, _) | ColOp::Del(oc) => {
                                let marked = mark_cell_contents(&ocells[oc].tc, ChangeMode::Delete, ctx, ids, true, None, None)?;
                                out_tr.children.extend(ocells[oc].wrap_output_tracked(
                                    marked,
                                    ChangeMode::Delete,
                                    ids,
                                ));
                            }
                            ColOp::Ins(_) => {
                                out_tr.children.push(XmlNode::Element(empty_change_cell(ChangeMode::Insert, ids)));
                            }
                        }
                    }
                    let remapped = remap_orig_wrappers(&orow_w.wrappers, &orig_to_mod);
                    rb.push_row(out_tr, &remapped, ChangeMode::Delete, ids);
                }
            }
            DiffOp::Insert {
                new_index,
                new_len,
                ..
            } => {
                for mrow_w in &mod_rows[new_index..new_index + new_len] {
                    let mrow = &mrow_w.tr;
                    let mcells = extract_row_cells(mrow);
                    let mut out_tr = XmlElement::new(mrow.tag.clone());
                    out_tr.attrs = mrow.attrs.clone();
                    if let Some(tbl_pr_ex) = mrow.first_child("tblPrEx") {
                        out_tr.children.push(XmlNode::Element(tbl_pr_ex.clone()));
                    }
                    let mut trpr = mrow
                        .first_child("trPr")
                        .cloned()
                        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "trPr"));
                    insert_trpr_child(&mut trpr, ids.make_wrapper("ins", AUTHOR_INSERTED));
                    out_tr.children.push(XmlNode::Element(trpr));
                    for cop in col_ops {
                        match *cop {
                            ColOp::Keep(_, mc) | ColOp::Ins(mc) => {
                                let marked = mark_cell_contents(&mcells[mc].tc, ChangeMode::Insert, ctx, ids, false, None, None)?;
                                out_tr.children.extend(mcells[mc].wrap_output_tracked(
                                    marked,
                                    ChangeMode::Insert,
                                    ids,
                                ));
                            }
                            ColOp::Del(_) => {
                                out_tr.children.push(XmlNode::Element(empty_change_cell(ChangeMode::Delete, ids)));
                            }
                        }
                    }
                    rb.push_row(out_tr, &mrow_w.wrappers, ChangeMode::Insert, ids);
                }
            }
            DiffOp::Replace {
                old_index,
                old_len,
                new_index,
                new_len,
            } => {
                for orow_w in &orig_rows[old_index..old_index + old_len] {
                    let orow = &orow_w.tr;
                    let ocells = extract_row_cells(orow);
                    let mut out_tr = XmlElement::new(orow.tag.clone());
                    out_tr.attrs = orow.attrs.clone();
                    if let Some(tbl_pr_ex) = orow.first_child("tblPrEx") {
                        out_tr.children.push(XmlNode::Element(tbl_pr_ex.clone()));
                    }
                    let mut trpr = orow
                        .first_child("trPr")
                        .cloned()
                        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "trPr"));
                    insert_trpr_child(&mut trpr, ids.make_wrapper("del", AUTHOR_DELETED));
                    out_tr.children.push(XmlNode::Element(trpr));
                    for cop in col_ops {
                        match *cop {
                            ColOp::Keep(oc, _) | ColOp::Del(oc) => {
                                let marked = mark_cell_contents(&ocells[oc].tc, ChangeMode::Delete, ctx, ids, true, None, None)?;
                                out_tr.children.extend(ocells[oc].wrap_output_tracked(
                                    marked,
                                    ChangeMode::Delete,
                                    ids,
                                ));
                            }
                            ColOp::Ins(_) => {
                                out_tr.children.push(XmlNode::Element(empty_change_cell(ChangeMode::Insert, ids)));
                            }
                        }
                    }
                    let remapped = remap_orig_wrappers(&orow_w.wrappers, &orig_to_mod);
                    rb.push_row(out_tr, &remapped, ChangeMode::Delete, ids);
                }
                for mrow_w in &mod_rows[new_index..new_index + new_len] {
                    let mrow = &mrow_w.tr;
                    let mcells = extract_row_cells(mrow);
                    let mut out_tr = XmlElement::new(mrow.tag.clone());
                    out_tr.attrs = mrow.attrs.clone();
                    if let Some(tbl_pr_ex) = mrow.first_child("tblPrEx") {
                        out_tr.children.push(XmlNode::Element(tbl_pr_ex.clone()));
                    }
                    let mut trpr = mrow
                        .first_child("trPr")
                        .cloned()
                        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "trPr"));
                    insert_trpr_child(&mut trpr, ids.make_wrapper("ins", AUTHOR_INSERTED));
                    out_tr.children.push(XmlNode::Element(trpr));
                    for cop in col_ops {
                        match *cop {
                            ColOp::Keep(_, mc) | ColOp::Ins(mc) => {
                                let marked = mark_cell_contents(&mcells[mc].tc, ChangeMode::Insert, ctx, ids, false, None, None)?;
                                out_tr.children.extend(mcells[mc].wrap_output_tracked(
                                    marked,
                                    ChangeMode::Insert,
                                    ids,
                                ));
                            }
                            ColOp::Del(_) => {
                                out_tr.children.push(XmlNode::Element(empty_change_cell(ChangeMode::Delete, ids)));
                            }
                        }
                    }
                    rb.push_row(out_tr, &mrow_w.wrappers, ChangeMode::Insert, ids);
                }
            }
        }
    }

    let mut out = XmlElement::new(mod_tbl.tag.clone());
    out.attrs = mod_tbl.attrs.clone();
    if let Some(tp) = mod_tbl.first_child("tblPr") {
        out.children.push(XmlNode::Element(tp.clone()));
    }
    let orig_grid_cols: Vec<XmlElement> = orig_tbl
        .first_child("tblGrid")
        .map(|g| g.child_elements().filter(|c| c.local() == "gridCol").cloned().collect())
        .unwrap_or_default();
    let mod_grid_cols: Vec<XmlElement> = mod_tbl
        .first_child("tblGrid")
        .map(|g| g.child_elements().filter(|c| c.local() == "gridCol").cloned().collect())
        .unwrap_or_default();
    let mut grid = XmlElement::w(&ids.prefix, "tblGrid");
    for cop in col_ops {
        let gc = match *cop {
            ColOp::Keep(_, mc) | ColOp::Ins(mc) => mod_grid_cols.get(mc).cloned(),
            ColOp::Del(oc) => orig_grid_cols.get(oc).cloned(),
        };
        if let Some(g) = gc {
            grid.children.push(XmlNode::Element(g));
        } else {
            let mut g = XmlElement::w(&ids.prefix, "gridCol");
            g.set_attr(ids.qn("w"), "2000");
            grid.children.push(XmlNode::Element(g));
        }
    }
    if let Some(orig_tg) = orig_tbl.first_child("tblGrid") {
        let mut ch = ids.make_wrapper("tblGridChange", crate::diff::ids::AUTHOR_FORMATTING);
        // tblGridChange only holds an id attribute and a clean tblGrid child.
        ch.attrs.retain(|(k, _)| crate::xml_tree::local_name(k) == "id");
        let mut clean_tg = orig_tg.clone();
        clean_tg.remove_child_elements(|c| c.local() == "tblGridChange");
        ch.children.push(XmlNode::Element(clean_tg));
        grid.children.push(XmlNode::Element(ch));
    }
    out.children.push(XmlNode::Element(grid));
    out.children.extend(rb.finish(ids));
    Ok(out)
}

#[derive(Debug, Clone)]
enum RowPlan {
    Equal(usize, usize),
    Delete(usize),
    Insert(usize),
    MoveFrom(usize, String),
    MoveTo(usize, String),
}

/// Structure-aware table diff: column alignment when columns change, content-based row alignment,
/// row move detection, SDT-wrapped cell preservation, recursive nested-table/cell diff, and safe
/// fallback to del+ins rows when `gridSpan`/`vMerge` structure changes incompatibly.
pub fn diff_table(
    orig_tbl: &XmlElement,
    mod_tbl: &XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Result<XmlElement, String> {
    let orig_rows = extract_table_rows_wrapped(orig_tbl, true);
    let mod_rows = extract_table_rows_wrapped(mod_tbl, false);
    let orig_trs: Vec<XmlElement> = orig_rows.iter().map(|r| r.tr.clone()).collect();
    let mod_trs: Vec<XmlElement> = mod_rows.iter().map(|r| r.tr.clone()).collect();

    if let Some(col_ops) = compute_col_alignment(&orig_trs, &mod_trs) {
        return diff_table_with_col_alignment(orig_tbl, mod_tbl, &orig_rows, &mod_rows, &col_ops, ctx, ids);
    }

    let orig_sigs: Vec<String> = orig_trs.iter().map(row_text_sig).collect();
    let mod_sigs: Vec<String> = mod_trs.iter().map(row_text_sig).collect();
    let orig_refs: Vec<&str> = orig_sigs.iter().map(String::as_str).collect();
    let mod_refs: Vec<&str> = mod_sigs.iter().map(String::as_str).collect();

    let ops = capture_diff_slices(Algorithm::Myers, &orig_refs, &mod_refs);
    let mut plan: Vec<RowPlan> = Vec::new();

    for op in ops {
        match op {
            DiffOp::Equal {
                old_index,
                new_index,
                len,
            } => {
                for off in 0..len {
                    plan.push(RowPlan::Equal(old_index + off, new_index + off));
                }
            }
            DiffOp::Delete {
                old_index,
                old_len,
                ..
            } => {
                for idx in old_index..old_index + old_len {
                    plan.push(RowPlan::Delete(idx));
                }
            }
            DiffOp::Insert {
                new_index,
                new_len,
                ..
            } => {
                for idx in new_index..new_index + new_len {
                    plan.push(RowPlan::Insert(idx));
                }
            }
            DiffOp::Replace {
                old_index,
                old_len,
                new_index,
                new_len,
            } => {
                let o_slice = &orig_trs[old_index..old_index + old_len];
                let m_slice = &mod_trs[new_index..new_index + new_len];
                let mut pairs: Vec<(usize, usize)> = Vec::new();
                let mut m_used = vec![false; m_slice.len()];

                let mut last_m = 0usize;
                for (oi, orow) in o_slice.iter().enumerate() {
                    let og = row_grid_signature(orow);
                    let osig = &orig_sigs[old_index + oi];
                    let mut best: Option<(usize, f64)> = None;
                    for (mi, mrow) in m_slice.iter().enumerate().skip(last_m) {
                        if m_used[mi] || row_grid_signature(mrow) != og {
                            continue;
                        }
                        let sim = row_similarity(osig, &mod_sigs[new_index + mi]);
                        let cell_match = same_first_cell(orow, mrow);
                        if (sim >= 0.4 || cell_match) && best.is_none_or(|(_, bs)| sim > bs) {
                            best = Some((mi, sim));
                        }
                    }
                    if let Some((mi, _)) = best {
                        m_used[mi] = true;
                        last_m = mi + 1;
                        pairs.push((oi, mi));
                    }
                }

                let mut oi = 0usize;
                let mut mi = 0usize;
                for (target_o, target_m) in pairs {
                    while oi < target_o {
                        plan.push(RowPlan::Delete(old_index + oi));
                        oi += 1;
                    }
                    while mi < target_m {
                        plan.push(RowPlan::Insert(new_index + mi));
                        mi += 1;
                    }
                    plan.push(RowPlan::Equal(old_index + target_o, new_index + target_m));
                    oi = target_o + 1;
                    mi = target_m + 1;
                }
                while oi < o_slice.len() {
                    plan.push(RowPlan::Delete(old_index + oi));
                    oi += 1;
                }
                while mi < m_slice.len() {
                    plan.push(RowPlan::Insert(new_index + mi));
                    mi += 1;
                }
            }
        }
    }

    // Row-level move detection: pair unmatched Delete and Insert rows with identical text and grid.
    let del_pos: Vec<(usize, usize)> = plan
        .iter()
        .enumerate()
        .filter_map(|(pos, it)| match *it {
            RowPlan::Delete(oi) if row_is_movable(&orig_trs[oi]) => Some((pos, oi)),
            _ => None,
        })
        .collect();
    let ins_pos: Vec<(usize, usize)> = plan
        .iter()
        .enumerate()
        .filter_map(|(pos, it)| match *it {
            RowPlan::Insert(mi) if row_is_movable(&mod_trs[mi]) => Some((pos, mi)),
            _ => None,
        })
        .collect();
    let mut ins_used: BTreeSet<usize> = BTreeSet::new();
    let mut row_moves_from: BTreeMap<usize, String> = BTreeMap::new();
    let mut row_moves_to: BTreeMap<usize, String> = BTreeMap::new();
    for &(dpos, oi) in &del_pos {
        let og = row_grid_signature(&orig_trs[oi]);
        for (ii, &(ipos, mi)) in ins_pos.iter().enumerate() {
            if ins_used.contains(&ii) {
                continue;
            }
            if orig_sigs[oi] == mod_sigs[mi] && row_grid_signature(&mod_trs[mi]) == og {
                ins_used.insert(ii);
                let name = ids.next_move_name();
                row_moves_from.insert(dpos, name.clone());
                row_moves_to.insert(ipos, name);
                break;
            }
        }
    }
    for (pos, name) in row_moves_from {
        if let RowPlan::Delete(oi) = plan[pos] {
            plan[pos] = RowPlan::MoveFrom(oi, name);
        }
    }
    for (pos, name) in row_moves_to {
        if let RowPlan::Insert(mi) = plan[pos] {
            plan[pos] = RowPlan::MoveTo(mi, name);
        }
    }

    let equal_pairs: Vec<(usize, usize)> = plan
        .iter()
        .filter_map(|item| match *item {
            RowPlan::Equal(oi, mi) => Some((oi, mi)),
            _ => None,
        })
        .collect();
    let orig_to_mod = pair_orig_row_wrappers(&orig_rows, &mod_rows, &equal_pairs);
    let mut rb = RowWrapperBuilder::new(&mod_rows);
    let mut max_cols = 0usize;

    let mut record_cols = |r: &XmlElement| {
        let cols: usize = extract_row_cells(r)
            .iter()
            .map(|c| cell_grid_span(&c.tc))
            .sum();
        if cols > max_cols {
            max_cols = cols;
        }
    };

    for item in plan {
        match item {
            RowPlan::Equal(oi, mi) => {
                let orow = &orig_rows[oi];
                let mrow = &mod_rows[mi];
                if row_grid_signature(&orow.tr) == row_grid_signature(&mrow.tr) {
                    let row = diff_matched_row(&orow.tr, &mrow.tr, ctx, ids)?;
                    record_cols(&row);
                    rb.push_row(row, &mrow.wrappers, ChangeMode::Normal, ids);
                } else {
                    let del_row = mark_whole_row(&orow.tr, ChangeMode::Delete, ctx, ids, true)?;
                    record_cols(&del_row);
                    let remapped = remap_orig_wrappers(&orow.wrappers, &orig_to_mod);
                    rb.push_row(del_row, &remapped, ChangeMode::Delete, ids);
                    let ins_row = mark_whole_row(&mrow.tr, ChangeMode::Insert, ctx, ids, false)?;
                    record_cols(&ins_row);
                    rb.push_row(ins_row, &mrow.wrappers, ChangeMode::Insert, ids);
                }
            }
            RowPlan::Delete(oi) => {
                let orow = &orig_rows[oi];
                let row = mark_whole_row(&orow.tr, ChangeMode::Delete, ctx, ids, true)?;
                record_cols(&row);
                let remapped = remap_orig_wrappers(&orow.wrappers, &orig_to_mod);
                rb.push_row(row, &remapped, ChangeMode::Delete, ids);
            }
            RowPlan::Insert(mi) => {
                let mrow = &mod_rows[mi];
                let row = mark_whole_row(&mrow.tr, ChangeMode::Insert, ctx, ids, false)?;
                record_cols(&row);
                rb.push_row(row, &mrow.wrappers, ChangeMode::Insert, ids);
            }
            RowPlan::MoveFrom(oi, name) => {
                let orow = &orig_rows[oi];
                let row = mark_whole_row_with_move(
                    &orow.tr,
                    ChangeMode::MoveFrom,
                    Some(&name),
                    ctx,
                    ids,
                    true,
                )?;
                record_cols(&row);
                let remapped = remap_orig_wrappers(&orow.wrappers, &orig_to_mod);
                rb.push_row(row, &remapped, ChangeMode::MoveFrom, ids);
            }
            RowPlan::MoveTo(mi, name) => {
                let mrow = &mod_rows[mi];
                let row = mark_whole_row_with_move(
                    &mrow.tr,
                    ChangeMode::MoveTo,
                    Some(&name),
                    ctx,
                    ids,
                    false,
                )?;
                record_cols(&row);
                rb.push_row(row, &mrow.wrappers, ChangeMode::MoveTo, ids);
            }
        }
    }

    let mut out = XmlElement::new(mod_tbl.tag.clone());
    out.attrs = mod_tbl.attrs.clone();
    if let Some(tp) = mod_tbl.first_child("tblPr") {
        out.children.push(XmlNode::Element(tp.clone()));
    }
    // Preserve modified's tblGrid, extending if any deleted row had more columns.
    let mut grid = mod_tbl
        .first_child("tblGrid")
        .cloned()
        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "tblGrid"));
    let cur_cols = grid.child_elements().filter(|c| c.local() == "gridCol").count();
    for _ in cur_cols..max_cols {
        let mut gc = XmlElement::w(&ids.prefix, "gridCol");
        gc.set_attr(ids.qn("w"), "2000");
        grid.children.push(XmlNode::Element(gc));
    }
    out.children.push(XmlNode::Element(grid));
    out.children.extend(rb.finish(ids));
    Ok(out)
}

fn same_first_cell(a: &XmlElement, b: &XmlElement) -> bool {
    let ca = extract_row_cells(a)
        .into_iter()
        .next()
        .map(|c| c.tc.word_text().trim().to_string())
        .unwrap_or_default();
    let cb = extract_row_cells(b)
        .into_iter()
        .next()
        .map(|c| c.tc.word_text().trim().to_string())
        .unwrap_or_default();
    !ca.is_empty() && ca == cb
}

fn diff_matched_row(
    orow: &XmlElement,
    mrow: &XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Result<XmlElement, String> {
    let mut out = XmlElement::new(mrow.tag.clone());
    out.attrs = mrow.attrs.clone();
    if let Some(tbl_pr_ex) = mrow.first_child("tblPrEx") {
        out.children.push(XmlNode::Element(tbl_pr_ex.clone()));
    }
    if let Some(trpr) = mrow.first_child("trPr") {
        out.children.push(XmlNode::Element(trpr.clone()));
    }
    let ocells = extract_row_cells(orow);
    let mcells = extract_row_cells(mrow);
    for (oc, mc) in ocells.into_iter().zip(mcells) {
        let diffed = diff_cell(&oc.tc, &mc.tc, ctx, ids)?;
        out.children.push(XmlNode::Element(mc.wrap_output(diffed)));
    }
    Ok(out)
}

fn ends_with_p_block(node: &XmlNode) -> bool {
    let XmlNode::Element(el) = node else {
        return false;
    };
    match el.local() {
        "p" => true,
        "sdt" => el
            .first_child("sdtContent")
            .and_then(|sc| sc.children.iter().rev().find(|n| matches!(n, XmlNode::Element(_))))
            .is_some_and(ends_with_p_block),
        "customXml" => el
            .children
            .iter()
            .rev()
            .find(|n| matches!(n, XmlNode::Element(e) if e.local() != "customXmlPr"))
            .is_some_and(ends_with_p_block),
        _ => false,
    }
}

fn diff_cell(
    oc: &XmlElement,
    mc: &XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Result<XmlElement, String> {
    let mut out = XmlElement::new(mc.tag.clone());
    out.attrs = mc.attrs.clone();
    if let Some(tcpr) = mc.first_child("tcPr") {
        out.children.push(XmlNode::Element(tcpr.clone()));
    }
    let o_blocks: Vec<XmlNode> = oc
        .children
        .iter()
        .filter(|n| !matches!(n, XmlNode::Element(e) if e.local() == "tcPr"))
        .cloned()
        .collect();
    let m_blocks: Vec<XmlNode> = mc
        .children
        .iter()
        .filter(|n| !matches!(n, XmlNode::Element(e) if e.local() == "tcPr"))
        .cloned()
        .collect();
    let mut diffed = diff_blocks_inner(&o_blocks, &m_blocks, ctx, ids, true)?;

    // OOXML requirement: a w:tc must end with a w:p (or w:sdt/w:customXml wrapping a w:p).
    let ends_with_p = diffed
        .iter()
        .rev()
        .find(|n| matches!(n, XmlNode::Element(_)))
        .is_some_and(ends_with_p_block);
    if !ends_with_p {
        let mut p = XmlElement::w(&ids.prefix, "p");
        let mut ppr = XmlElement::w(&ids.prefix, "pPr");
        set_para_mark_change(&mut ppr, ids, "ins", AUTHOR_INSERTED);
        p.children.push(XmlNode::Element(ppr));
        diffed.push(XmlNode::Element(p));
    }
    out.children.extend(diffed);
    Ok(out)
}
