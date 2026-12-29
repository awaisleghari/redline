use crate::diff::ids::{IdGen, AUTHOR_DELETED, AUTHOR_FORMATTING, AUTHOR_INSERTED, AUTHOR_MOVED};
use crate::diff::inline::{
    diff_paragraph_inline, diff_paragraph_moved_from, diff_paragraph_moved_to,
    emit_whole_paragraph_content, set_para_mark_change, ChangeMode, DiffContext,
};
use crate::diff::table::{diff_table, mark_whole_table};
use crate::numbering::remap_ppr_num_id;
use crate::styles::{clean_sect_pr, layout_ppr_snapshot, ppr_layout_equal, sect_pr_equal};
use crate::xml_tree::{canonicalize_ppr, insert_ppr_child, insert_sectpr_child, XmlElement, XmlNode};
use similar::{capture_diff_slices, Algorithm, DiffOp};
use std::collections::{BTreeMap, BTreeSet};

const PARA_PAIR_MIN_SIM: f64 = 0.35;
const EDITED_MOVE_MIN_SIM: f64 = 0.75;
const LOCAL_KEEP_SIM: f64 = 0.50;

#[derive(Debug, Clone)]
enum Block {
    Para(XmlElement),
    Table(XmlElement),
    /// Block-level `w:sdt` content control preserved intact with diffing inside `w:sdtContent`.
    Sdt(XmlElement),
    /// Preserved structural marker (`w:sectPr`, `w:bookmarkStart`, `w:bookmarkEnd`, `w:commentRange*`, etc.).
    Other(XmlNode),
}

impl Block {
    fn is_para(&self) -> bool {
        matches!(self, Block::Para(_))
    }

    fn as_el(&self) -> Option<&XmlElement> {
        match self {
            Block::Para(e) | Block::Table(e) | Block::Sdt(e) => Some(e),
            Block::Other(_) => None,
        }
    }

    fn sig(&self) -> String {
        match self {
            Block::Para(p) => format!("P:{}", normalize_ws(&p.word_text())),
            Block::Table(t) => format!("T:{}", normalize_ws(&t.word_text())),
            Block::Sdt(s) => {
                let inner = s
                    .first_child("sdtContent")
                    .map(|sc| sc.word_text())
                    .unwrap_or_default();
                format!("S:{}", normalize_ws(&inner))
            }
            Block::Other(XmlNode::Element(e)) => format!("O:{}:{}", e.local(), e.text_content()),
            Block::Other(_) => "O:".to_string(),
        }
    }
}

fn normalize_ws(s: &str) -> String {
    s.split_whitespace().collect::<Vec<_>>().join(" ")
}

fn extract_blocks(nodes: &[XmlNode]) -> Result<Vec<Block>, String> {
    let mut out = Vec::new();
    for node in nodes {
        if let XmlNode::Element(el) = node {
            match el.local() {
                "p" => out.push(Block::Para(el.clone())),
                "tbl" => out.push(Block::Table(el.clone())),
                "sdt" => {
                    if el.first_child("sdtContent").is_some() {
                        out.push(Block::Sdt(el.clone()));
                    } else {
                        out.push(Block::Other(node.clone()));
                    }
                }
                "customXml" => {
                    out.extend(extract_blocks(&el.children)?);
                }
                "sectPr"
                | "bookmarkStart"
                | "bookmarkEnd"
                | "commentRangeStart"
                | "commentRangeEnd"
                | "proofErr"
                | "permStart"
                | "permEnd"
                | "moveFromRangeStart"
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
                | "customXmlMoveToRangeEnd" => {
                    out.push(Block::Other(node.clone()));
                }
                _ => {
                    return Err(format!("unsupported block element: {}", el.tag));
                }
            }
        }
    }
    Ok(out)
}

fn para_style(p: &XmlElement) -> Option<String> {
    p.first_child("pPr")
        .and_then(|ppr| ppr.first_child("pStyle"))
        .and_then(|s| s.get_w_attr("val"))
        .map(String::from)
}

fn word_similarity(a: &str, b: &str) -> f64 {
    if a == b {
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

fn is_movable_para(p: &XmlElement) -> bool {
    let text = normalize_ws(&p.word_text());
    let words = text.split_whitespace().count();
    words >= 4 || text.chars().count() >= 20
}

fn is_edited_move_candidate(p: &XmlElement) -> bool {
    let text = normalize_ws(&p.word_text());
    text.split_whitespace().count() >= 6
}

pub fn mark_whole_paragraph(
    p: &XmlElement,
    mode: ChangeMode,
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
        remap_ppr_num_id(&mut ppr, ctx.num_id_map);
    }
    let (flag, author) = match mode {
        ChangeMode::Insert => ("ins", AUTHOR_INSERTED),
        ChangeMode::Delete => ("del", AUTHOR_DELETED),
        ChangeMode::MoveFrom => ("moveFrom", AUTHOR_MOVED),
        ChangeMode::MoveTo => ("moveTo", AUTHOR_MOVED),
        ChangeMode::Normal => {
            out.children.push(XmlNode::Element(ppr));
            out.children.extend(
                p.children
                    .iter()
                    .filter(|n| !matches!(n, XmlNode::Element(e) if e.local() == "pPr"))
                    .cloned(),
            );
            return out;
        }
    };
    set_para_mark_change(&mut ppr, ids, flag, author);
    canonicalize_ppr(&mut ppr);
    out.children.push(XmlNode::Element(ppr));

    let pstyle = para_style(p);
    let content = emit_whole_paragraph_content(p, mode, pstyle.as_deref(), ctx, ids, is_orig);
    out.children.extend(content);
    out
}

pub fn mark_whole_sdt(
    sdt: &XmlElement,
    mode: ChangeMode,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
) -> Result<XmlElement, String> {
    let mut out = sdt.clone();
    if let Some(sc) = out.first_child_mut("sdtContent") {
        let blocks = extract_blocks(&sc.children)?;
        let mut new_kids = Vec::new();
        for b in &blocks {
            emit_single_block(b, mode, ctx, ids, is_orig, &mut new_kids)?;
        }
        sc.children = new_kids;
    }
    Ok(out)
}

fn mark_moved_paragraph(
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
        remap_ppr_num_id(&mut ppr, ctx.num_id_map);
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
    let pstyle = para_style(p);
    let content = emit_whole_paragraph_content(p, mode, pstyle.as_deref(), ctx, ids, is_orig);
    out.children.extend(content);
    out.children.push(XmlNode::Element(end_el));
    out
}

fn mark_moved_from_edited_paragraph(
    orig_p: &XmlElement,
    mod_p: &XmlElement,
    move_name: &str,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> XmlElement {
    let mut out = XmlElement::new(orig_p.tag.clone());
    out.attrs = orig_p.attrs.clone();

    let mut ppr = orig_p
        .first_child("pPr")
        .cloned()
        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "pPr"));
    remap_ppr_num_id(&mut ppr, ctx.num_id_map);
    set_para_mark_change(&mut ppr, ids, "moveFrom", AUTHOR_MOVED);
    canonicalize_ppr(&mut ppr);
    out.children.push(XmlNode::Element(ppr));

    let (rid, start_el) = ids.make_range_start("moveFromRangeStart", move_name);
    let end_el = ids.make_range_end("moveFromRangeEnd", &rid);
    out.children.push(XmlNode::Element(start_el));

    let orig_sty = para_style(orig_p);
    let mod_sty = para_style(mod_p);
    let content = diff_paragraph_moved_from(
        orig_p,
        mod_p,
        orig_sty.as_deref(),
        mod_sty.as_deref(),
        ctx,
        ids,
    );
    out.children.extend(content);
    out.children.push(XmlNode::Element(end_el));
    out
}

fn mark_moved_to_edited_paragraph(
    orig_p: &XmlElement,
    mod_p: &XmlElement,
    move_name: &str,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> XmlElement {
    let mut out = XmlElement::new(mod_p.tag.clone());
    out.attrs = mod_p.attrs.clone();

    let mut ppr = mod_p
        .first_child("pPr")
        .cloned()
        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "pPr"));
    set_para_mark_change(&mut ppr, ids, "moveTo", AUTHOR_MOVED);
    canonicalize_ppr(&mut ppr);
    out.children.push(XmlNode::Element(ppr));

    let (rid, start_el) = ids.make_range_start("moveToRangeStart", move_name);
    let end_el = ids.make_range_end("moveToRangeEnd", &rid);
    out.children.push(XmlNode::Element(start_el));

    let orig_sty = para_style(orig_p);
    let mod_sty = para_style(mod_p);
    let content = diff_paragraph_moved_to(
        orig_p,
        mod_p,
        orig_sty.as_deref(),
        mod_sty.as_deref(),
        ctx,
        ids,
    );
    out.children.extend(content);
    out.children.push(XmlNode::Element(end_el));
    out
}

fn diff_matched_paragraph(
    orig_p: &XmlElement,
    mod_p: &XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Result<XmlElement, String> {
    let mut out = XmlElement::new(mod_p.tag.clone());
    out.attrs = mod_p.attrs.clone();

    let orig_ppr = orig_p.first_child("pPr");
    let mod_ppr = mod_p.first_child("pPr");
    let orig_sp = orig_ppr.and_then(|p| p.first_child("sectPr"));
    let mod_sp = mod_ppr.and_then(|p| p.first_child("sectPr"));

    let mut ppr_opt = mod_ppr.cloned();
    let layout_changed = !ppr_layout_equal(orig_ppr, mod_ppr);

    if layout_changed {
        let mut ppr = ppr_opt.unwrap_or_else(|| XmlElement::w(&ids.prefix, "pPr"));
        let mut ch = ids.make_wrapper("pPrChange", AUTHOR_FORMATTING);
        let mut old_snap = layout_ppr_snapshot(&ids.prefix, orig_ppr);
        remap_ppr_num_id(&mut old_snap, ctx.num_id_map);
        ch.children.push(XmlNode::Element(old_snap));
        insert_ppr_child(&mut ppr, ch);
        canonicalize_ppr(&mut ppr);
        ppr_opt = Some(ppr);
    }

    if let (Some(osp), Some(msp)) = (orig_sp, mod_sp) {
        if !sect_pr_equal(osp, msp) {
            let mut ppr = ppr_opt.unwrap_or_else(|| XmlElement::w(&ids.prefix, "pPr"));
            if let Some(target_sp) = ppr.first_child_mut("sectPr") {
                target_sp.remove_child_elements(|c| c.local() == "sectPrChange");
                let mut ch = ids.make_wrapper("sectPrChange", AUTHOR_FORMATTING);
                ch.children.push(XmlNode::Element(clean_sect_pr(osp)));
                insert_sectpr_child(target_sp, ch);
            }
            canonicalize_ppr(&mut ppr);
            ppr_opt = Some(ppr);
        }
    }

    if let Some(ppr) = ppr_opt {
        out.children.push(XmlNode::Element(ppr));
    }

    let orig_sty = para_style(orig_p);
    let mod_sty = para_style(mod_p);
    let mut txbx_err: Option<String> = None;
    let mut txbx_diff = |obox: &XmlElement,
                         mbox: &XmlElement,
                         c: &mut DiffContext<'_>,
                         g: &mut IdGen| {
        match diff_blocks_inner(&obox.children, &mbox.children, c, g, false) {
            Ok(v) => v,
            Err(e) => {
                txbx_err = Some(e);
                Vec::new()
            }
        }
    };
    let content = diff_paragraph_inline(
        orig_p,
        mod_p,
        orig_sty.as_deref(),
        mod_sty.as_deref(),
        ctx,
        ids,
        &mut txbx_diff,
    );
    if let Some(e) = txbx_err {
        return Err(e);
    }
    out.children.extend(content);
    Ok(out)
}

fn diff_matched_sdt(
    orig_sdt: &XmlElement,
    mod_sdt: &XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Result<XmlElement, String> {
    let mut out = mod_sdt.clone();
    let orig_kids = orig_sdt
        .first_child("sdtContent")
        .map(|s| s.children.as_slice())
        .unwrap_or(&[]);
    if let Some(mod_sc) = out.first_child_mut("sdtContent") {
        let diffed = diff_blocks_inner(orig_kids, &mod_sc.children, ctx, ids, false)?;
        mod_sc.children = diffed;
    }
    Ok(out)
}

/// Top-level public block differ for a story container (body, header, footer, footnote, endnote, cell, textbox).
pub fn diff_blocks(
    orig_nodes: &[XmlNode],
    mod_nodes: &[XmlNode],
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Result<Vec<XmlNode>, String> {
    diff_blocks_inner(orig_nodes, mod_nodes, ctx, ids, false)
}

#[derive(Debug, Clone)]
enum PlanItem {
    Equal(usize, usize),
    Delete(usize),
    Insert(usize),
    Replace {
        orig_range: Vec<usize>,
        mod_range: Vec<usize>,
    },
    MoveFrom {
        orig_idx: usize,
        name: String,
    },
    MoveFromEdited {
        orig_idx: usize,
        mod_idx: usize,
        name: String,
    },
    MoveTo {
        mod_idx: usize,
        name: String,
    },
    MoveToEdited {
        orig_idx: usize,
        mod_idx: usize,
        name: String,
    },
}

pub fn diff_blocks_inner(
    orig_nodes: &[XmlNode],
    mod_nodes: &[XmlNode],
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    _in_cell: bool,
) -> Result<Vec<XmlNode>, String> {
    let orig_all = extract_blocks(orig_nodes)?;
    let mod_all = extract_blocks(mod_nodes)?;

    // Separate trailing body sectPr and attach non-content markers (bookmarks, comment ranges)
    // to their following modified block so they never break diff pairing or get dropped.
    let mut orig_sect_pr: Option<XmlElement> = None;
    let mut orig_blocks: Vec<Block> = Vec::new();
    for b in orig_all {
        match b {
            Block::Other(XmlNode::Element(ref e)) if e.local() == "sectPr" => {
                orig_sect_pr = Some(e.clone());
            }
            Block::Other(_) => {}
            other => orig_blocks.push(other),
        }
    }

    let mut mod_sect_pr: Option<XmlElement> = None;
    let mut mod_blocks: Vec<Block> = Vec::new();
    let mut mod_leading_others: Vec<Vec<XmlNode>> = Vec::new();
    let mut pending_others: Vec<XmlNode> = Vec::new();
    for b in mod_all {
        match b {
            Block::Other(XmlNode::Element(ref e)) if e.local() == "sectPr" => {
                mod_sect_pr = Some(e.clone());
            }
            Block::Other(n) => {
                pending_others.push(n);
            }
            other => {
                mod_leading_others.push(std::mem::take(&mut pending_others));
                mod_blocks.push(other);
            }
        }
    }
    let mod_trailing_others = pending_others;

    let orig_sigs: Vec<String> = orig_blocks.iter().map(Block::sig).collect();
    let mod_sigs: Vec<String> = mod_blocks.iter().map(Block::sig).collect();
    let orig_refs: Vec<&str> = orig_sigs.iter().map(String::as_str).collect();
    let mod_refs: Vec<&str> = mod_sigs.iter().map(String::as_str).collect();

    let ops = capture_diff_slices(Algorithm::Myers, &orig_refs, &mod_refs);

    // 1. Build initial flat plan of block ops.
    let mut plan: Vec<PlanItem> = Vec::new();
    for op in ops {
        match op {
            DiffOp::Equal {
                old_index,
                new_index,
                len,
            } => {
                for off in 0..len {
                    plan.push(PlanItem::Equal(old_index + off, new_index + off));
                }
            }
            DiffOp::Delete {
                old_index,
                old_len,
                ..
            } => {
                for idx in old_index..old_index + old_len {
                    plan.push(PlanItem::Delete(idx));
                }
            }
            DiffOp::Insert {
                new_index,
                new_len,
                ..
            } => {
                for idx in new_index..new_index + new_len {
                    plan.push(PlanItem::Insert(idx));
                }
            }
            DiffOp::Replace {
                old_index,
                old_len,
                new_index,
                new_len,
            } => {
                plan.push(PlanItem::Replace {
                    orig_range: (old_index..old_index + old_len).collect(),
                    mod_range: (new_index..new_index + new_len).collect(),
                });
            }
        }
    }

    // 2. Native move detection across Delete, Insert, and unmatched/low-sim paragraphs inside Replace hunks
    //    (exact contiguous runs first, then edited single-paragraph moves >= 0.75 similarity).
    detect_moves(&orig_blocks, &mod_blocks, &orig_sigs, &mod_sigs, &mut plan, ids);

    // 2b. Canonicalize swapped equal-length adjacent blocks (MoveTo A, Equal B, MoveFrom A)
    //     -> (MoveFrom B, Equal A, MoveTo B) so the first block from the original is shown moving forward.
    normalize_swapped_moves(&orig_blocks, &mod_blocks, &mut plan);

    // 3. Emit XML nodes from plan, keeping modified leading markers attached to each block.
    let mut out: Vec<XmlNode> = Vec::new();
    let mut emitted_mod_markers: BTreeSet<usize> = BTreeSet::new();
    let mut flush_mod_markers = |mi: usize, out: &mut Vec<XmlNode>| {
        if emitted_mod_markers.insert(mi) {
            if let Some(ms) = mod_leading_others.get(mi) {
                out.extend(ms.iter().cloned());
            }
        }
    };

    for item in plan {
        match item {
            PlanItem::Equal(oi, mi) => {
                flush_mod_markers(mi, &mut out);
                emit_equal_block(&orig_blocks[oi], &mod_blocks[mi], ctx, ids, &mut out)?;
            }
            PlanItem::Delete(oi) => {
                emit_single_block(&orig_blocks[oi], ChangeMode::Delete, ctx, ids, true, &mut out)?;
            }
            PlanItem::Insert(mi) => {
                flush_mod_markers(mi, &mut out);
                emit_single_block(&mod_blocks[mi], ChangeMode::Insert, ctx, ids, false, &mut out)?;
            }
            PlanItem::MoveFrom { orig_idx, name } => {
                if let Block::Para(p) = &orig_blocks[orig_idx] {
                    out.push(XmlNode::Element(mark_moved_paragraph(
                        p,
                        ChangeMode::MoveFrom,
                        &name,
                        ctx,
                        ids,
                        true,
                    )));
                }
            }
            PlanItem::MoveFromEdited {
                orig_idx,
                mod_idx,
                name,
            } => {
                if let (Block::Para(op), Block::Para(mp)) =
                    (&orig_blocks[orig_idx], &mod_blocks[mod_idx])
                {
                    out.push(XmlNode::Element(mark_moved_from_edited_paragraph(
                        op, mp, &name, ctx, ids,
                    )));
                }
            }
            PlanItem::MoveTo { mod_idx, name } => {
                flush_mod_markers(mod_idx, &mut out);
                if let Block::Para(p) = &mod_blocks[mod_idx] {
                    out.push(XmlNode::Element(mark_moved_paragraph(
                        p,
                        ChangeMode::MoveTo,
                        &name,
                        ctx,
                        ids,
                        false,
                    )));
                }
            }
            PlanItem::MoveToEdited {
                orig_idx,
                mod_idx,
                name,
            } => {
                flush_mod_markers(mod_idx, &mut out);
                if let (Block::Para(op), Block::Para(mp)) =
                    (&orig_blocks[orig_idx], &mod_blocks[mod_idx])
                {
                    out.push(XmlNode::Element(mark_moved_to_edited_paragraph(
                        op, mp, &name, ctx, ids,
                    )));
                }
            }
            PlanItem::Replace {
                orig_range,
                mod_range,
            } => {
                emit_replace_hunk(
                    &orig_blocks,
                    &mod_blocks,
                    &orig_sigs,
                    &mod_sigs,
                    &orig_range,
                    &mod_range,
                    &mut flush_mod_markers,
                    ctx,
                    ids,
                    &mut out,
                )?;
            }
        }
    }

    out.extend(mod_trailing_others);
    if let Some(mut msp) = mod_sect_pr {
        if let Some(ref osp) = orig_sect_pr {
            if !sect_pr_equal(osp, &msp) {
                msp.remove_child_elements(|c| c.local() == "sectPrChange");
                let mut ch = ids.make_wrapper("sectPrChange", AUTHOR_FORMATTING);
                ch.children.push(XmlNode::Element(clean_sect_pr(osp)));
                insert_sectpr_child(&mut msp, ch);
            }
        }
        out.push(XmlNode::Element(msp));
    }
    Ok(out)
}

fn normalize_swapped_moves(orig_blocks: &[Block], mod_blocks: &[Block], plan: &mut Vec<PlanItem>) {
    let mut i = 0;
    while i < plan.len() {
        let Some(name) = (match &plan[i] {
            PlanItem::MoveTo { name, .. } => Some(name.clone()),
            _ => None,
        }) else {
            i += 1;
            continue;
        };
        // Gather contiguous MoveTo run with same name.
        let to_start = i;
        while i < plan.len() && matches!(&plan[i], PlanItem::MoveTo { name: n, .. } if n == &name) {
            i += 1;
        }
        let to_end = i;
        let run_len = to_end - to_start;

        // Gather immediately following Equal run.
        let eq_start = i;
        while i < plan.len() && matches!(&plan[i], PlanItem::Equal(_, _)) {
            i += 1;
        }
        let eq_end = i;
        let eq_len = eq_end - eq_start;

        // Gather immediately following MoveFrom run with same name.
        let from_start = i;
        while i < plan.len() && matches!(&plan[i], PlanItem::MoveFrom { name: n, .. } if n == &name) {
            i += 1;
        }
        let from_end = i;

        if eq_len == run_len && from_end - from_start == run_len {
            let eq_items: Vec<(usize, usize)> = plan[eq_start..eq_end]
                .iter()
                .filter_map(|it| match it {
                    PlanItem::Equal(oi, mi) => Some((*oi, *mi)),
                    _ => None,
                })
                .collect();
            let all_movable_paras = eq_items.iter().all(|(oi, mi)| {
                matches!(&orig_blocks[*oi], Block::Para(p) if is_movable_para(p))
                    && matches!(&mod_blocks[*mi], Block::Para(p) if is_movable_para(p))
            });
            if !all_movable_paras {
                continue;
            }
            let to_mods: Vec<usize> = plan[to_start..to_end]
                .iter()
                .filter_map(|it| match it {
                    PlanItem::MoveTo { mod_idx, .. } => Some(*mod_idx),
                    _ => None,
                })
                .collect();
            let from_origs: Vec<usize> = plan[from_start..from_end]
                .iter()
                .filter_map(|it| match it {
                    PlanItem::MoveFrom { orig_idx, .. } => Some(*orig_idx),
                    _ => None,
                })
                .collect();

            let mut replacement = Vec::with_capacity(run_len * 3);
            for (oi, _) in &eq_items {
                replacement.push(PlanItem::MoveFrom {
                    orig_idx: *oi,
                    name: name.clone(),
                });
            }
            for (oi, mi) in from_origs.into_iter().zip(to_mods) {
                replacement.push(PlanItem::Equal(oi, mi));
            }
            for (_, mi) in eq_items {
                replacement.push(PlanItem::MoveTo {
                    mod_idx: mi,
                    name: name.clone(),
                });
            }
            plan.splice(to_start..from_end, replacement);
        }
    }
}

fn best_local_sim_orig(
    oi: usize,
    mod_range: &[usize],
    orig_blocks: &[Block],
    mod_blocks: &[Block],
    orig_sigs: &[String],
    mod_sigs: &[String],
) -> f64 {
    if !orig_blocks[oi].is_para() {
        return 1.0;
    }
    let ot = &orig_sigs[oi][2..];
    mod_range
        .iter()
        .filter(|&&mi| mod_blocks[mi].is_para())
        .map(|&mi| word_similarity(ot, &mod_sigs[mi][2..]))
        .fold(0.0_f64, f64::max)
}

fn best_local_sim_mod(
    mi: usize,
    orig_range: &[usize],
    orig_blocks: &[Block],
    mod_blocks: &[Block],
    orig_sigs: &[String],
    mod_sigs: &[String],
) -> f64 {
    if !mod_blocks[mi].is_para() {
        return 1.0;
    }
    let mt = &mod_sigs[mi][2..];
    orig_range
        .iter()
        .filter(|&&oi| orig_blocks[oi].is_para())
        .map(|&oi| word_similarity(&orig_sigs[oi][2..], mt))
        .fold(0.0_f64, f64::max)
}

fn detect_moves(
    orig_blocks: &[Block],
    mod_blocks: &[Block],
    orig_sigs: &[String],
    mod_sigs: &[String],
    plan: &mut Vec<PlanItem>,
    ids: &mut IdGen,
) {
    // Expand Replace hunks ONLY when a paragraph inside is a candidate move (unmatched locally or low sim).
    // First collect all candidate (plan_pos, orig_idx) and (plan_pos, mod_idx).
    let mut del_cands: Vec<(usize, Option<usize>, usize)> = Vec::new(); // (orig_idx, best_local_flag, _)
    let mut ins_cands: Vec<usize> = Vec::new();

    for item in plan.iter() {
        match item {
            PlanItem::Delete(oi) => {
                if let Block::Para(p) = &orig_blocks[*oi] {
                    if is_movable_para(p) {
                        del_cands.push((*oi, None, 0));
                    }
                }
            }
            PlanItem::Insert(mi) => {
                if let Block::Para(p) = &mod_blocks[*mi] {
                    if is_movable_para(p) {
                        ins_cands.push(*mi);
                    }
                }
            }
            PlanItem::Replace {
                orig_range,
                mod_range,
            } => {
                for &oi in orig_range {
                    if let Block::Para(p) = &orig_blocks[oi] {
                        if is_movable_para(p)
                            && best_local_sim_orig(oi, mod_range, orig_blocks, mod_blocks, orig_sigs, mod_sigs)
                                < LOCAL_KEEP_SIM
                        {
                            del_cands.push((oi, None, 1));
                        }
                    }
                }
                for &mi in mod_range {
                    if let Block::Para(p) = &mod_blocks[mi] {
                        if is_movable_para(p)
                            && best_local_sim_mod(mi, orig_range, orig_blocks, mod_blocks, orig_sigs, mod_sigs)
                                < LOCAL_KEEP_SIM
                        {
                            ins_cands.push(mi);
                        }
                    }
                }
            }
            _ => {}
        }
    }

    if del_cands.is_empty() || ins_cands.is_empty() {
        return;
    }

    let del_origs: Vec<usize> = del_cands.iter().map(|c| c.0).collect();
    let mut del_used: BTreeSet<usize> = BTreeSet::new();
    let mut ins_used: BTreeSet<usize> = BTreeSet::new();
    let mut move_from_by_oi: BTreeMap<usize, (Option<usize>, String)> = BTreeMap::new(); // (mod_idx if edited, name)
    let mut move_to_by_mi: BTreeMap<usize, (Option<usize>, String)> = BTreeMap::new(); // (orig_idx if edited, name)

    // Pass A: exact contiguous multi-paragraph runs (shared move name).
    for di in 0..del_origs.len() {
        if del_used.contains(&di) {
            continue;
        }
        let oi0 = del_origs[di];
        let mut best_run: Option<(usize, usize)> = None;
        for (ii, &mi0) in ins_cands.iter().enumerate() {
            if ins_used.contains(&ii) {
                continue;
            }
            if orig_sigs[oi0] != mod_sigs[mi0] {
                continue;
            }
            let mut len = 1usize;
            while di + len < del_origs.len()
                && ii + len < ins_cands.len()
                && !del_used.contains(&(di + len))
                && !ins_used.contains(&(ii + len))
                && del_origs[di + len] == del_origs[di + len - 1] + 1
                && ins_cands[ii + len] == ins_cands[ii + len - 1] + 1
                && orig_sigs[del_origs[di + len]] == mod_sigs[ins_cands[ii + len]]
            {
                len += 1;
            }
            if best_run.is_none_or(|(_, bl)| len > bl) {
                best_run = Some((ii, len));
            }
        }
        if let Some((ii, len)) = best_run {
            let name = ids.next_move_name();
            for k in 0..len {
                del_used.insert(di + k);
                ins_used.insert(ii + k);
                move_from_by_oi.insert(del_origs[di + k], (None, name.clone()));
                move_to_by_mi.insert(ins_cands[ii + k], (None, name.clone()));
            }
        }
    }

    // Pass B: edited single-paragraph moves (similarity >= EDITED_MOVE_MIN_SIM, >= 6 words each).
    let mut edited_pairs: Vec<(usize, usize, f64)> = Vec::new();
    for (di, &oi) in del_origs.iter().enumerate() {
        if del_used.contains(&di) {
            continue;
        }
        let Block::Para(op) = &orig_blocks[oi] else {
            continue;
        };
        if !is_edited_move_candidate(op) {
            continue;
        }
        for (ii, &mi) in ins_cands.iter().enumerate() {
            if ins_used.contains(&ii) {
                continue;
            }
            let Block::Para(mp) = &mod_blocks[mi] else {
                continue;
            };
            if !is_edited_move_candidate(mp) {
                continue;
            }
            let sim = word_similarity(&orig_sigs[oi][2..], &mod_sigs[mi][2..]);
            if sim >= EDITED_MOVE_MIN_SIM {
                edited_pairs.push((di, ii, sim));
            }
        }
    }
    edited_pairs.sort_by(|a, b| b.2.partial_cmp(&a.2).unwrap_or(std::cmp::Ordering::Equal));
    for (di, ii, _) in edited_pairs {
        if del_used.contains(&di) || ins_used.contains(&ii) {
            continue;
        }
        del_used.insert(di);
        ins_used.insert(ii);
        let name = ids.next_move_name();
        let oi = del_origs[di];
        let mi = ins_cands[ii];
        move_from_by_oi.insert(oi, (Some(mi), name.clone()));
        move_to_by_mi.insert(mi, (Some(oi), name));
    }

    if move_from_by_oi.is_empty() && move_to_by_mi.is_empty() {
        return;
    }

    let push_move_from = |oi: usize, out: &mut Vec<PlanItem>| {
        if let Some((edited_mi, name)) = move_from_by_oi.get(&oi) {
            if let Some(mi) = edited_mi {
                out.push(PlanItem::MoveFromEdited {
                    orig_idx: oi,
                    mod_idx: *mi,
                    name: name.clone(),
                });
            } else {
                out.push(PlanItem::MoveFrom {
                    orig_idx: oi,
                    name: name.clone(),
                });
            }
        }
    };
    let push_move_to = |mi: usize, out: &mut Vec<PlanItem>| {
        if let Some((edited_oi, name)) = move_to_by_mi.get(&mi) {
            if let Some(oi) = edited_oi {
                out.push(PlanItem::MoveToEdited {
                    orig_idx: *oi,
                    mod_idx: mi,
                    name: name.clone(),
                });
            } else {
                out.push(PlanItem::MoveTo {
                    mod_idx: mi,
                    name: name.clone(),
                });
            }
        }
    };

    // Rewrite plan, splitting Replace hunks cleanly around any matched MoveFrom/MoveTo items
    // while keeping contiguous non-moved slices paired in PlanItem::Replace.
    let old_plan = std::mem::take(plan);
    for item in old_plan {
        match item {
            PlanItem::Delete(oi) => {
                if move_from_by_oi.contains_key(&oi) {
                    push_move_from(oi, plan);
                } else {
                    plan.push(PlanItem::Delete(oi));
                }
            }
            PlanItem::Insert(mi) => {
                if move_to_by_mi.contains_key(&mi) {
                    push_move_to(mi, plan);
                } else {
                    plan.push(PlanItem::Insert(mi));
                }
            }
            PlanItem::Replace {
                orig_range,
                mod_range,
            } => {
                let any_hit = orig_range.iter().any(|oi| move_from_by_oi.contains_key(oi))
                    || mod_range.iter().any(|mi| move_to_by_mi.contains_key(mi));
                if !any_hit {
                    plan.push(PlanItem::Replace {
                        orig_range,
                        mod_range,
                    });
                    continue;
                }
                let mut i = 0usize;
                let mut j = 0usize;
                while i < orig_range.len() || j < mod_range.len() {
                    while i < orig_range.len() && move_from_by_oi.contains_key(&orig_range[i]) {
                        push_move_from(orig_range[i], plan);
                        i += 1;
                    }
                    while j < mod_range.len() && move_to_by_mi.contains_key(&mod_range[j]) {
                        push_move_to(mod_range[j], plan);
                        j += 1;
                    }
                    let mut i_end = i;
                    while i_end < orig_range.len()
                        && !move_from_by_oi.contains_key(&orig_range[i_end])
                    {
                        i_end += 1;
                    }
                    let mut j_end = j;
                    while j_end < mod_range.len()
                        && !move_to_by_mi.contains_key(&mod_range[j_end])
                    {
                        j_end += 1;
                    }
                    let orig_chunk = &orig_range[i..i_end];
                    let mod_chunk = &mod_range[j..j_end];
                    i = i_end;
                    j = j_end;
                    if !orig_chunk.is_empty() && !mod_chunk.is_empty() {
                        plan.push(PlanItem::Replace {
                            orig_range: orig_chunk.to_vec(),
                            mod_range: mod_chunk.to_vec(),
                        });
                    } else if !orig_chunk.is_empty() {
                        for &oi in orig_chunk {
                            plan.push(PlanItem::Delete(oi));
                        }
                    } else if !mod_chunk.is_empty() {
                        for &mi in mod_chunk {
                            plan.push(PlanItem::Insert(mi));
                        }
                    }
                }
            }
            other => plan.push(other),
        }
    }
}

fn para_has_sect_pr(p: &XmlElement) -> bool {
    p.first_child("pPr")
        .and_then(|pp| pp.first_child("sectPr"))
        .is_some()
}

fn emit_equal_block(
    ob: &Block,
    mb: &Block,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    out: &mut Vec<XmlNode>,
) -> Result<(), String> {
    match (ob, mb) {
        (Block::Para(op), Block::Para(mp)) => {
            if para_has_sect_pr(op) != para_has_sect_pr(mp) {
                emit_single_block(ob, ChangeMode::Delete, ctx, ids, true, out)?;
                emit_single_block(mb, ChangeMode::Insert, ctx, ids, false, out)?;
            } else {
                out.push(XmlNode::Element(diff_matched_paragraph(op, mp, ctx, ids)?));
            }
        }
        (Block::Table(ot), Block::Table(mt)) => {
            out.push(XmlNode::Element(diff_table(ot, mt, ctx, ids)?));
        }
        (Block::Sdt(os), Block::Sdt(ms)) => {
            out.push(XmlNode::Element(diff_matched_sdt(os, ms, ctx, ids)?));
        }
        _ => {
            emit_single_block(ob, ChangeMode::Delete, ctx, ids, true, out)?;
            emit_single_block(mb, ChangeMode::Insert, ctx, ids, false, out)?;
        }
    }
    Ok(())
}

fn emit_single_block(
    b: &Block,
    mode: ChangeMode,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
    out: &mut Vec<XmlNode>,
) -> Result<(), String> {
    match b {
        Block::Para(p) => {
            out.push(XmlNode::Element(mark_whole_paragraph(p, mode, ctx, ids, is_orig)));
        }
        Block::Table(t) => {
            out.push(XmlNode::Element(mark_whole_table(t, mode, ctx, ids, is_orig)?));
        }
        Block::Sdt(s) => {
            let marked = mark_whole_sdt(s, mode, ctx, ids, is_orig)?;
            out.extend(crate::diff::inline::emit_tracked_sdt(marked, mode, ids));
        }
        Block::Other(n) => {
            if is_orig {
                if let XmlNode::Element(el) = n {
                    if matches!(
                        el.local(),
                        "bookmarkStart" | "bookmarkEnd" | "commentRangeStart" | "commentRangeEnd"
                    ) {
                        return Ok(());
                    }
                }
            }
            out.push(n.clone());
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn emit_replace_hunk(
    orig_blocks: &[Block],
    mod_blocks: &[Block],
    orig_sigs: &[String],
    mod_sigs: &[String],
    orig_range: &[usize],
    mod_range: &[usize],
    flush_mod_markers: &mut impl FnMut(usize, &mut Vec<XmlNode>),
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    out: &mut Vec<XmlNode>,
) -> Result<(), String> {
    // Same-type 1-to-1 pair (e.g. one paragraph edited or one table edited).
    if orig_range.len() == 1 && mod_range.len() == 1 {
        let oi = orig_range[0];
        let mi = mod_range[0];
        match (&orig_blocks[oi], &mod_blocks[mi]) {
            (Block::Para(op), Block::Para(mp)) => {
                let ot = &orig_sigs[oi][2..];
                let mt = &mod_sigs[mi][2..];
                let sim = word_similarity(ot, mt);
                let tiny_pair = ot.split_whitespace().count() <= 2 && mt.split_whitespace().count() <= 2;
                let sect_diff = para_has_sect_pr(op) != para_has_sect_pr(mp);
                if !sect_diff && (sim >= PARA_PAIR_MIN_SIM || tiny_pair || (ot.is_empty() && mt.is_empty())) {
                    flush_mod_markers(mi, out);
                    out.push(XmlNode::Element(diff_matched_paragraph(op, mp, ctx, ids)?));
                } else {
                    emit_single_block(&orig_blocks[oi], ChangeMode::Delete, ctx, ids, true, out)?;
                    flush_mod_markers(mi, out);
                    emit_single_block(&mod_blocks[mi], ChangeMode::Insert, ctx, ids, false, out)?;
                }
                return Ok(());
            }
            (Block::Table(ot), Block::Table(mt)) => {
                flush_mod_markers(mi, out);
                out.push(XmlNode::Element(diff_table(ot, mt, ctx, ids)?));
                return Ok(());
            }
            (Block::Sdt(os), Block::Sdt(ms)) => {
                flush_mod_markers(mi, out);
                out.push(XmlNode::Element(diff_matched_sdt(os, ms, ctx, ids)?));
                return Ok(());
            }
            _ => {}
        }
    }

    // Exact 1-to-2 paragraph split or 2-to-1 paragraph join: mark ONLY the paragraph break (and joining space).
    if orig_range.len() == 1 && mod_range.len() == 2 {
        if let (Block::Para(op), Block::Para(mp0), Block::Para(mp1)) = (
            &orig_blocks[orig_range[0]],
            &mod_blocks[mod_range[0]],
            &mod_blocks[mod_range[1]],
        ) {
            if let Some((first, second)) = try_emit_para_split(op, mp0, mp1, ctx, ids) {
                flush_mod_markers(mod_range[0], out);
                out.push(XmlNode::Element(first));
                flush_mod_markers(mod_range[1], out);
                out.push(XmlNode::Element(second));
                return Ok(());
            }
        }
    }
    if orig_range.len() == 2 && mod_range.len() == 1 {
        if let (Block::Para(op0), Block::Para(op1), Block::Para(mp)) = (
            &orig_blocks[orig_range[0]],
            &orig_blocks[orig_range[1]],
            &mod_blocks[mod_range[0]],
        ) {
            if let Some((first, second)) = try_emit_para_join(op0, op1, mp, ctx, ids) {
                flush_mod_markers(mod_range[0], out);
                out.push(XmlNode::Element(first));
                out.push(XmlNode::Element(second));
                return Ok(());
            }
        }
    }

    // Order-preserving pairing of similar paragraphs/tables/SDTs inside a multi-block replace hunk.
    let mut oi = 0usize;
    let mut mi = 0usize;
    while oi < orig_range.len() && mi < mod_range.len() {
        let o_idx = orig_range[oi];
        let m_idx = mod_range[mi];
        let ob = &orig_blocks[o_idx];
        let mb = &mod_blocks[m_idx];

        match (ob, mb) {
            (Block::Para(op), Block::Para(mp)) => {
                let ot = &orig_sigs[o_idx][2..];
                let mt = &mod_sigs[m_idx][2..];
                let sim = word_similarity(ot, mt);
                let sect_diff = para_has_sect_pr(op) != para_has_sect_pr(mp);
                if !sect_diff && (sim >= PARA_PAIR_MIN_SIM || (ot.is_empty() && mt.is_empty())) {
                    flush_mod_markers(m_idx, out);
                    out.push(XmlNode::Element(diff_matched_paragraph(op, mp, ctx, ids)?));
                    oi += 1;
                    mi += 1;
                } else {
                    // Below similarity threshold or sectPr mismatch: emit remaining old paragraphs deleted, new inserted.
                    while oi < orig_range.len() {
                        let o_next = orig_range[oi];
                        let sim_next = mod_range[mi..]
                            .iter()
                            .enumerate()
                            .find(|(_, &m_cand)| {
                                match (&orig_blocks[o_next], &mod_blocks[m_cand]) {
                                    (Block::Para(o_p), Block::Para(m_p)) => {
                                        para_has_sect_pr(o_p) == para_has_sect_pr(m_p)
                                            && word_similarity(&orig_sigs[o_next][2..], &mod_sigs[m_cand][2..])
                                                >= PARA_PAIR_MIN_SIM
                                    }
                                    _ => false,
                                }
                            });
                        if let Some((m_off, _)) = sim_next {
                            for &m_skip in &mod_range[mi..mi + m_off] {
                                flush_mod_markers(m_skip, out);
                                emit_single_block(&mod_blocks[m_skip], ChangeMode::Insert, ctx, ids, false, out)?;
                            }
                            mi += m_off;
                            break;
                        }
                        emit_single_block(&orig_blocks[o_next], ChangeMode::Delete, ctx, ids, true, out)?;
                        oi += 1;
                    }
                }
            }
            (Block::Table(ot), Block::Table(mt)) => {
                flush_mod_markers(m_idx, out);
                out.push(XmlNode::Element(diff_table(ot, mt, ctx, ids)?));
                oi += 1;
                mi += 1;
            }
            (Block::Sdt(os), Block::Sdt(ms)) => {
                flush_mod_markers(m_idx, out);
                out.push(XmlNode::Element(diff_matched_sdt(os, ms, ctx, ids)?));
                oi += 1;
                mi += 1;
            }
            (Block::Table(_), _) | (Block::Sdt(_), _) => {
                emit_single_block(ob, ChangeMode::Delete, ctx, ids, true, out)?;
                oi += 1;
            }
            (_, Block::Table(_)) | (_, Block::Sdt(_)) => {
                flush_mod_markers(m_idx, out);
                emit_single_block(mb, ChangeMode::Insert, ctx, ids, false, out)?;
                mi += 1;
            }
            _ => {
                let _ = ob.as_el();
                oi += 1;
                mi += 1;
            }
        }
    }

    while oi < orig_range.len() {
        emit_single_block(&orig_blocks[orig_range[oi]], ChangeMode::Delete, ctx, ids, true, out)?;
        oi += 1;
    }
    while mi < mod_range.len() {
        let m_idx = mod_range[mi];
        flush_mod_markers(m_idx, out);
        emit_single_block(&mod_blocks[m_idx], ChangeMode::Insert, ctx, ids, false, out)?;
        mi += 1;
    }
    Ok(())
}

/// True when a paragraph holds only `w:pPr` and plain `w:r` runs containing `w:t` (and optional `w:rPr`).
fn is_plain_text_para(p: &XmlElement) -> bool {
    p.child_elements().all(|c| match c.local() {
        "pPr" => true,
        "r" => c.child_elements().all(|rc| matches!(rc.local(), "rPr" | "t")),
        _ => false,
    }) && p
        .first_child("pPr")
        .and_then(|pp| pp.first_child("sectPr"))
        .is_none()
}

fn plain_para_text_and_fmt(
    p: &XmlElement,
    styles: &crate::styles::StyleSheet,
) -> Option<(String, Option<u16>)> {
    if !is_plain_text_para(p) {
        return None;
    }
    let psty = para_style(p);
    let mut text = String::new();
    let mut uniform_fmt: Option<u16> = None;
    for r in p.child_elements().filter(|c| c.local() == "r") {
        let fmt = styles.format_bits(r.first_child("rPr"), psty.as_deref());
        match uniform_fmt {
            None => uniform_fmt = Some(fmt),
            Some(f) if f != fmt => return None,
            _ => {}
        }
        for t in r.child_elements().filter(|c| c.local() == "t") {
            text.push_str(&t.text_content());
        }
    }
    Some((text, uniform_fmt))
}

fn clone_non_ppr(p: &XmlElement) -> Vec<XmlNode> {
    p.children
        .iter()
        .filter(|n| !matches!(n, XmlNode::Element(e) if e.local() == "pPr"))
        .cloned()
        .collect()
}

fn try_emit_para_split(
    orig: &XmlElement,
    m0: &XmlElement,
    m1: &XmlElement,
    ctx: &DiffContext<'_>,
    ids: &mut IdGen,
) -> Option<(XmlElement, XmlElement)> {
    let (ot, ofmt) = plain_para_text_and_fmt(orig, ctx.orig_styles)?;
    let (m0t, m0fmt) = plain_para_text_and_fmt(m0, ctx.mod_styles)?;
    let (m1t, m1fmt) = plain_para_text_and_fmt(m1, ctx.mod_styles)?;
    if m0t.is_empty() || m1t.is_empty() || ofmt != m0fmt || ofmt != m1fmt {
        return None;
    }
    let sep = if ot == format!("{m0t} {m1t}") {
        " "
    } else if ot == format!("{m0t}{m1t}") {
        ""
    } else {
        return None;
    };

    let mut p0 = XmlElement::new(m0.tag.clone());
    p0.attrs = m0.attrs.clone();
    let mut ppr0 = m0
        .first_child("pPr")
        .cloned()
        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "pPr"));
    set_para_mark_change(&mut ppr0, ids, "ins", AUTHOR_INSERTED);
    canonicalize_ppr(&mut ppr0);
    p0.children.push(XmlNode::Element(ppr0));
    p0.children.extend(clone_non_ppr(m0));
    if !sep.is_empty() {
        let mut del = ids.make_wrapper("del", AUTHOR_DELETED);
        let mut r = XmlElement::w(&ids.prefix, "r");
        if let Some(rpr) = orig
            .first_child("r")
            .and_then(|r| r.first_child("rPr"))
            .cloned()
        {
            r.children.push(XmlNode::Element(rpr));
        }
        r.children.push(XmlNode::Element(ids.make_text_el("delText", sep)));
        del.children.push(XmlNode::Element(r));
        p0.children.push(XmlNode::Element(del));
    }

    let mut p1 = XmlElement::new(m1.tag.clone());
    p1.attrs = m1.attrs.clone();
    if let Some(ppr1) = m1.first_child("pPr") {
        p1.children.push(XmlNode::Element(ppr1.clone()));
    }
    p1.children.extend(clone_non_ppr(m1));
    Some((p0, p1))
}

fn try_emit_para_join(
    o0: &XmlElement,
    o1: &XmlElement,
    mod_p: &XmlElement,
    ctx: &DiffContext<'_>,
    ids: &mut IdGen,
) -> Option<(XmlElement, XmlElement)> {
    let (o0t, o0fmt) = plain_para_text_and_fmt(o0, ctx.orig_styles)?;
    let (o1t, o1fmt) = plain_para_text_and_fmt(o1, ctx.orig_styles)?;
    let (mt, mfmt) = plain_para_text_and_fmt(mod_p, ctx.mod_styles)?;
    if o0t.is_empty() || o1t.is_empty() || o0fmt != mfmt || o1fmt != mfmt {
        return None;
    }

    let (sep, kept_head, deleted_tail) = if mt == format!("{o0t} {o1t}") {
        (" ", o0t.as_str(), "")
    } else if mt == format!("{o0t}{o1t}") {
        ("", o0t.as_str(), "")
    } else {
        // Also match a 2-to-1 join where `o0` lost a trailing suffix on a word boundary
        // (e.g. ["6. Indemnity", "The Provider..."] -> ["6. The Provider..."]).
        let matched = [
            (" ", mt.strip_suffix(&format!(" {o1t}"))),
            ("", mt.strip_suffix(o1t.as_str())),
        ]
        .into_iter()
        .find_map(|(s, head_opt)| {
            let head = head_opt?;
            if head.is_empty() {
                return None;
            }
            let tail = o0t.strip_prefix(head)?;
            if tail.is_empty() {
                return None;
            }
            let boundary = tail.starts_with(char::is_whitespace)
                || head.ends_with(char::is_whitespace);
            if boundary {
                Some((s, head, tail))
            } else {
                None
            }
        })?;
        matched
    };

    let mut p0 = XmlElement::new(o0.tag.clone());
    p0.attrs = o0.attrs.clone();
    let mut ppr0 = o0
        .first_child("pPr")
        .cloned()
        .unwrap_or_else(|| XmlElement::w(&ids.prefix, "pPr"));
    remap_ppr_num_id(&mut ppr0, ctx.num_id_map);
    set_para_mark_change(&mut ppr0, ids, "del", AUTHOR_DELETED);
    canonicalize_ppr(&mut ppr0);
    p0.children.push(XmlNode::Element(ppr0));
    if deleted_tail.is_empty() {
        p0.children.extend(clone_non_ppr(o0));
    } else {
        let base_rpr = o0
            .first_child("r")
            .and_then(|r| r.first_child("rPr"))
            .cloned();
        let mut kept_r = XmlElement::w(&ids.prefix, "r");
        if let Some(ref rpr) = base_rpr {
            kept_r.children.push(XmlNode::Element(rpr.clone()));
        }
        kept_r
            .children
            .push(XmlNode::Element(ids.make_text_el("t", kept_head)));
        p0.children.push(XmlNode::Element(kept_r));

        let mut del = ids.make_wrapper("del", AUTHOR_DELETED);
        let mut del_r = XmlElement::w(&ids.prefix, "r");
        if let Some(rpr) = base_rpr {
            del_r.children.push(XmlNode::Element(rpr));
        }
        del_r
            .children
            .push(XmlNode::Element(ids.make_text_el("delText", deleted_tail)));
        del.children.push(XmlNode::Element(del_r));
        p0.children.push(XmlNode::Element(del));
    }

    let mut p1 = XmlElement::new(mod_p.tag.clone());
    p1.attrs = mod_p.attrs.clone();
    if let Some(ppr1) = mod_p.first_child("pPr") {
        p1.children.push(XmlNode::Element(ppr1.clone()));
    }
    if !sep.is_empty() {
        let mut ins = ids.make_wrapper("ins", AUTHOR_INSERTED);
        let mut r = XmlElement::w(&ids.prefix, "r");
        if let Some(rpr) = mod_p
            .first_child("r")
            .and_then(|r| r.first_child("rPr"))
            .or_else(|| o0.first_child("r").and_then(|r| r.first_child("rPr")))
            .cloned()
        {
            r.children.push(XmlNode::Element(rpr));
        }
        r.children.push(XmlNode::Element(ids.make_text_el("t", sep)));
        ins.children.push(XmlNode::Element(r));
        p1.children.push(XmlNode::Element(ins));
    }
    p1.children.extend(clone_non_ppr(o1));
    Some((p0, p1))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::styles::StyleSheet;

    fn make_para(text: &str) -> XmlNode {
        let mut p = XmlElement::w("w", "p");
        let mut r = XmlElement::w("w", "r");
        let mut t = XmlElement::w("w", "t");
        t.children.push(XmlNode::Text(text.to_string()));
        r.children.push(XmlNode::Element(t));
        p.children.push(XmlNode::Element(r));
        XmlNode::Element(p)
    }

    #[test]
    fn rejects_unknown_body_element_instead_of_dropping_it() {
        let nodes = vec![XmlNode::Element(XmlElement::w("w", "unknownThing"))];
        let err = extract_blocks(&nodes).unwrap_err();
        assert!(err.contains("unsupported block element"));
    }

    #[test]
    fn edited_move_splits_del_and_ins_and_keeps_neighbor_word_diffed() {
        let moved_orig = "Alpha beta gamma delta epsilon zeta eta theta iota kappa.";
        let moved_mod = "Alpha beta gamma delta epsilon lambda eta theta iota kappa.";
        let neighbor_orig = "The Supplier shall deliver the Services within thirty days of notice.";
        let neighbor_mod = "The Supplier shall deliver the Services within sixty days of notice.";
        let filler1 = "Filler paragraph one stays identical across both versions here.";
        let filler2 = "Filler paragraph two stays identical across both versions here.";

        let orig = vec![
            make_para(moved_orig),
            make_para(neighbor_orig),
            make_para(filler1),
            make_para(filler2),
        ];
        let modi = vec![
            make_para(neighbor_mod),
            make_para(filler1),
            make_para(filler2),
            make_para(moved_mod),
        ];

        let styles = StyleSheet::default();
        let rels = BTreeMap::new();
        let media = BTreeMap::new();
        let num_map = BTreeMap::new();
        let mut ctx = DiffContext {
            orig_styles: &styles,
            mod_styles: &styles,
            orig_rels: &rels,
            mod_rels: &rels,
            orig_media_hashes: &media,
            mod_media_hashes: &media,
            num_id_map: &num_map,
            footnote_pairs: Vec::new(),
            endnote_pairs: Vec::new(),
            move_from_footnote_ids: BTreeSet::new(),
            move_from_endnote_ids: BTreeSet::new(),
            orig_footnote_remap: BTreeMap::new(),
            orig_endnote_remap: BTreeMap::new(),
            imported_link_rels: BTreeMap::new(),
            new_link_rels_to_add: Vec::new(),
            used_rel_ids: BTreeSet::new(),
            orig_part_name: "word/document.xml".to_string(),
        };
        let mut ids = IdGen::new(Some("2026-12-23T00:00:00Z"), "w");

        let out = diff_blocks(&orig, &modi, &mut ctx, &mut ids).unwrap();
        let paras: Vec<&XmlElement> = out
            .iter()
            .filter_map(|n| match n {
                XmlNode::Element(e) if e.local() == "p" => Some(e),
                _ => None,
            })
            .collect();

        // Origin edited move paragraph: sibling w:moveFrom and w:del ("zeta"), no w:ins.
        let from_p = paras
            .iter()
            .find(|p| p.first_child("moveFromRangeStart").is_some())
            .expect("expected moveFromRangeStart");
        assert!(from_p.child_elements().any(|c| c.local() == "moveFrom"));
        assert!(from_p
            .child_elements()
            .any(|c| c.local() == "del" && c.word_text().contains("zeta")));
        assert!(!from_p.child_elements().any(|c| c.local() == "ins"));

        // Destination edited move paragraph: sibling w:moveTo and w:ins ("lambda"), no nested w:del.
        let to_p = paras
            .iter()
            .find(|p| p.first_child("moveToRangeStart").is_some())
            .expect("expected moveToRangeStart");
        assert!(to_p.child_elements().any(|c| c.local() == "moveTo"));
        assert!(to_p
            .child_elements()
            .any(|c| c.local() == "ins" && c.word_text().contains("lambda")));
        for mv in to_p.child_elements().filter(|c| c.local() == "moveTo") {
            assert!(!mv.child_elements().any(|c| c.local() == "del" || c.local() == "ins"));
        }

        // Neighbor paragraph stayed word-diffed (single paragraph with unchanged text, "thirty" del, "sixty" ins).
        let neighbor_paras: Vec<&&XmlElement> = paras
            .iter()
            .filter(|p| p.word_text().contains("Supplier"))
            .collect();
        assert_eq!(neighbor_paras.len(), 1, "neighbor must stay word-diffed in one paragraph");
        assert!(neighbor_paras[0]
            .child_elements()
            .any(|c| c.local() == "del" && c.word_text().contains("thirty")));
        assert!(neighbor_paras[0]
            .child_elements()
            .any(|c| c.local() == "ins" && c.word_text().contains("sixty")));
    }

    #[test]
    fn join_with_deleted_tail_marks_del_and_deleted_para_mark() {
        let orig = vec![
            make_para("6. Indemnity"),
            make_para("The Provider will indemnify the Client."),
        ];
        let modi = vec![make_para("6. The Provider will indemnify the Client.")];

        let styles = StyleSheet::default();
        let rels = BTreeMap::new();
        let media = BTreeMap::new();
        let num_map = BTreeMap::new();
        let mut ctx = DiffContext {
            orig_styles: &styles,
            mod_styles: &styles,
            orig_rels: &rels,
            mod_rels: &rels,
            orig_media_hashes: &media,
            mod_media_hashes: &media,
            num_id_map: &num_map,
            footnote_pairs: Vec::new(),
            endnote_pairs: Vec::new(),
            move_from_footnote_ids: BTreeSet::new(),
            move_from_endnote_ids: BTreeSet::new(),
            orig_footnote_remap: BTreeMap::new(),
            orig_endnote_remap: BTreeMap::new(),
            imported_link_rels: BTreeMap::new(),
            new_link_rels_to_add: Vec::new(),
            used_rel_ids: BTreeSet::new(),
            orig_part_name: "word/document.xml".to_string(),
        };
        let mut ids = IdGen::new(Some("2026-12-23T00:00:00Z"), "w");

        let out = diff_blocks(&orig, &modi, &mut ctx, &mut ids).unwrap();
        let paras: Vec<&XmlElement> = out
            .iter()
            .filter_map(|n| match n {
                XmlNode::Element(e) if e.local() == "p" => Some(e),
                _ => None,
            })
            .collect();
        assert_eq!(paras.len(), 2);
        assert!(paras[0]
            .first_child("pPr")
            .and_then(|p| p.first_child("rPr"))
            .and_then(|r| r.first_child("del"))
            .is_some());
        assert!(paras[0]
            .child_elements()
            .any(|c| c.local() == "r" && c.word_text() == "6."));
        assert!(paras[0]
            .child_elements()
            .any(|c| c.local() == "del" && c.word_text() == " Indemnity"));
        assert!(paras[1]
            .word_text()
            .ends_with("The Provider will indemnify the Client."));
    }
}
