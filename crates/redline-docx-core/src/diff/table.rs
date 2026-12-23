use crate::diff::blocks::{diff_blocks_inner, mark_whole_paragraph};
use crate::diff::ids::{IdGen, AUTHOR_DELETED, AUTHOR_INSERTED};
use crate::diff::inline::{ChangeMode, DiffContext};
use crate::xml_tree::{insert_trpr_child, XmlElement, XmlNode};
use similar::{capture_diff_slices, Algorithm, DiffOp};

/// Unwrap any `w:sdt` directly wrapping `w:tr` rows inside a `w:tbl`.
pub fn extract_table_rows(tbl: &XmlElement) -> Vec<XmlElement> {
    let mut rows = Vec::new();
    for el in tbl.child_elements() {
        match el.local() {
            "tr" => rows.push(el.clone()),
            "sdt" => {
                if let Some(sc) = el.first_child("sdtContent") {
                    for inner in sc.child_elements() {
                        if inner.local() == "tr" {
                            rows.push(inner.clone());
                        }
                    }
                }
            }
            _ => {}
        }
    }
    rows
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
    row.child_elements()
        .filter(|c| c.local() == "tc")
        .map(|tc| (cell_grid_span(tc), cell_vmerge(tc)))
        .collect()
}

fn row_text_sig(row: &XmlElement) -> String {
    let cells: Vec<String> = row
        .child_elements()
        .filter(|c| c.local() == "tc")
        .map(|tc| tc.word_text().trim().to_string())
        .collect();
    cells.join("\u{001f}")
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

/// Mark an entire table row as inserted or deleted (`w:trPr/w:ins|w:del` + every cell's blocks).
pub fn mark_whole_row(
    row: &XmlElement,
    mode: ChangeMode,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
) -> XmlElement {
    let mut out = XmlElement::new(row.tag.clone());
    out.attrs = row.attrs.clone();
    let flag = if mode == ChangeMode::Delete { "del" } else { "ins" };
    let author = if mode == ChangeMode::Delete {
        AUTHOR_DELETED
    } else {
        AUTHOR_INSERTED
    };

    let mut trpr = row
        .first_child("trPr")
        .cloned()
        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "trPr"));
    trpr.remove_child_elements(|c| matches!(c.local(), "ins" | "del"));
    insert_trpr_child(&mut trpr, ids.make_wrapper(flag, author));
    out.children.push(XmlNode::Element(trpr));

    for el in row.child_elements() {
        if el.local() == "trPr" {
            continue;
        }
        if el.local() != "tc" {
            out.children.push(XmlNode::Element(el.clone()));
            continue;
        }
        let mut cell = XmlElement::new(el.tag.clone());
        cell.attrs = el.attrs.clone();
        if let Some(tcpr) = el.first_child("tcPr") {
            cell.children.push(XmlNode::Element(tcpr.clone()));
        }
        let mut has_p = false;
        for child in el.child_elements() {
            match child.local() {
                "tcPr" => {}
                "p" => {
                    has_p = true;
                    cell.children.push(XmlNode::Element(mark_whole_paragraph(
                        child, mode, ctx, ids, is_orig,
                    )));
                }
                "tbl" => {
                    cell.children.push(XmlNode::Element(mark_whole_table(
                        child, mode, ctx, ids, is_orig,
                    )));
                }
                "sdt" => {
                    let mut cloned = child.clone();
                    if let Some(sc) = cloned.first_child_mut("sdtContent") {
                        let old = std::mem::take(&mut sc.children);
                        for node in old {
                            match node {
                                XmlNode::Element(el) if el.local() == "p" => {
                                    has_p = true;
                                    sc.children.push(XmlNode::Element(mark_whole_paragraph(
                                        &el, mode, ctx, ids, is_orig,
                                    )));
                                }
                                XmlNode::Element(el) if el.local() == "tbl" => {
                                    sc.children.push(XmlNode::Element(mark_whole_table(
                                        &el, mode, ctx, ids, is_orig,
                                    )));
                                }
                                other => sc.children.push(other),
                            }
                        }
                    }
                    cell.children.push(XmlNode::Element(cloned));
                }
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
        out.children.push(XmlNode::Element(cell));
    }
    out
}

pub fn mark_whole_table(
    tbl: &XmlElement,
    mode: ChangeMode,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
) -> XmlElement {
    let mut out = XmlElement::new(tbl.tag.clone());
    out.attrs = tbl.attrs.clone();
    if let Some(tp) = tbl.first_child("tblPr") {
        out.children.push(XmlNode::Element(tp.clone()));
    }
    if let Some(tg) = tbl.first_child("tblGrid") {
        out.children.push(XmlNode::Element(tg.clone()));
    }
    for row in extract_table_rows(tbl) {
        out.children
            .push(XmlNode::Element(mark_whole_row(&row, mode, ctx, ids, is_orig)));
    }
    out
}

/// Structure-aware table diff: content-based row alignment, recursive nested-table/cell diff,
/// and safe fallback to del+ins rows when `gridSpan`/`vMerge` structure changes incompatibly.
pub fn diff_table(
    orig_tbl: &XmlElement,
    mod_tbl: &XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> XmlElement {
    let orig_rows = extract_table_rows(orig_tbl);
    let mod_rows = extract_table_rows(mod_tbl);

    let orig_sigs: Vec<String> = orig_rows.iter().map(row_text_sig).collect();
    let mod_sigs: Vec<String> = mod_rows.iter().map(row_text_sig).collect();
    let orig_refs: Vec<&str> = orig_sigs.iter().map(String::as_str).collect();
    let mod_refs: Vec<&str> = mod_sigs.iter().map(String::as_str).collect();

    let ops = capture_diff_slices(Algorithm::Myers, &orig_refs, &mod_refs);
    let mut out_rows: Vec<XmlElement> = Vec::new();
    let mut max_cols = 0usize;

    let mut push_row = |r: XmlElement| {
        let cols: usize = r
            .child_elements()
            .filter(|c| c.local() == "tc")
            .map(cell_grid_span)
            .sum();
        if cols > max_cols {
            max_cols = cols;
        }
        out_rows.push(r);
    };

    for op in ops {
        match op {
            DiffOp::Equal {
                old_index,
                new_index,
                len,
            } => {
                for off in 0..len {
                    let orow = &orig_rows[old_index + off];
                    let mrow = &mod_rows[new_index + off];
                    if row_grid_signature(orow) == row_grid_signature(mrow) {
                        push_row(diff_matched_row(orow, mrow, ctx, ids));
                    } else {
                        push_row(mark_whole_row(orow, ChangeMode::Delete, ctx, ids, true));
                        push_row(mark_whole_row(mrow, ChangeMode::Insert, ctx, ids, false));
                    }
                }
            }
            DiffOp::Delete {
                old_index,
                old_len,
                ..
            } => {
                for r in &orig_rows[old_index..old_index + old_len] {
                    push_row(mark_whole_row(r, ChangeMode::Delete, ctx, ids, true));
                }
            }
            DiffOp::Insert {
                new_index,
                new_len,
                ..
            } => {
                for r in &mod_rows[new_index..new_index + new_len] {
                    push_row(mark_whole_row(r, ChangeMode::Insert, ctx, ids, false));
                }
            }
            DiffOp::Replace {
                old_index,
                old_len,
                new_index,
                new_len,
            } => {
                // Pair up similar rows with compatible merged-cell grids; emit others as del/ins rows.
                let o_slice = &orig_rows[old_index..old_index + old_len];
                let m_slice = &mod_rows[new_index..new_index + new_len];
                let mut pairs: Vec<(Option<usize>, Option<usize>)> = Vec::new();
                let mut o_used = vec![false; o_slice.len()];
                let mut m_used = vec![false; m_slice.len()];

                // Greedy order-preserving pairing when row grids match and text shares content.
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
                        // Emit any unmatched deleted/inserted rows before this pair in order.
                        o_used[oi] = true;
                        m_used[mi] = true;
                        last_m = mi + 1;
                        pairs.push((Some(oi), Some(mi)));
                    }
                }

                // Walk interleaved in order.
                let mut oi = 0usize;
                let mut mi = 0usize;
                for (po, pm) in pairs {
                    let target_o = po.unwrap();
                    let target_m = pm.unwrap();
                    while oi < target_o {
                        push_row(mark_whole_row(&o_slice[oi], ChangeMode::Delete, ctx, ids, true));
                        oi += 1;
                    }
                    while mi < target_m {
                        push_row(mark_whole_row(&m_slice[mi], ChangeMode::Insert, ctx, ids, false));
                        mi += 1;
                    }
                    push_row(diff_matched_row(&o_slice[target_o], &m_slice[target_m], ctx, ids));
                    oi = target_o + 1;
                    mi = target_m + 1;
                }
                while oi < o_slice.len() {
                    push_row(mark_whole_row(&o_slice[oi], ChangeMode::Delete, ctx, ids, true));
                    oi += 1;
                }
                while mi < m_slice.len() {
                    push_row(mark_whole_row(&m_slice[mi], ChangeMode::Insert, ctx, ids, false));
                    mi += 1;
                }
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
    for r in out_rows {
        out.children.push(XmlNode::Element(r));
    }
    out
}

fn same_first_cell(a: &XmlElement, b: &XmlElement) -> bool {
    let ca = a
        .child_elements()
        .find(|c| c.local() == "tc")
        .map(|tc| tc.word_text().trim().to_string())
        .unwrap_or_default();
    let cb = b
        .child_elements()
        .find(|c| c.local() == "tc")
        .map(|tc| tc.word_text().trim().to_string())
        .unwrap_or_default();
    !ca.is_empty() && ca == cb
}

fn diff_matched_row(
    orow: &XmlElement,
    mrow: &XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> XmlElement {
    let mut out = XmlElement::new(mrow.tag.clone());
    out.attrs = mrow.attrs.clone();
    if let Some(trpr) = mrow.first_child("trPr") {
        out.children.push(XmlNode::Element(trpr.clone()));
    }
    let ocells: Vec<&XmlElement> = orow.child_elements().filter(|c| c.local() == "tc").collect();
    let mcells: Vec<&XmlElement> = mrow.child_elements().filter(|c| c.local() == "tc").collect();
    for (oc, mc) in ocells.into_iter().zip(mcells) {
        out.children.push(XmlNode::Element(diff_cell(oc, mc, ctx, ids)));
    }
    out
}

fn diff_cell(
    oc: &XmlElement,
    mc: &XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> XmlElement {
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
    let mut diffed = diff_blocks_inner(&o_blocks, &m_blocks, ctx, ids, true);

    // OOXML requirement: a w:tc must end with a w:p element.
    let ends_with_p = matches!(diffed.last(), Some(XmlNode::Element(e)) if e.local() == "p");
    if !ends_with_p {
        let mut p = XmlElement::w(&ids.prefix, "p");
        let mut ppr = XmlElement::w(&ids.prefix, "pPr");
        crate::diff::inline::set_para_mark_change(&mut ppr, ids, "ins", AUTHOR_INSERTED);
        p.children.push(XmlNode::Element(ppr));
        diffed.push(XmlNode::Element(p));
    }
    out.children.extend(diffed);
    out
}
