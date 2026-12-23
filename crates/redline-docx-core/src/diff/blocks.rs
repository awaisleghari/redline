use crate::diff::ids::{IdGen, AUTHOR_DELETED, AUTHOR_FORMATTING, AUTHOR_INSERTED, AUTHOR_MOVED};
use crate::diff::inline::{
    diff_paragraph_inline, emit_whole_paragraph_content, set_para_mark_change, ChangeMode,
    DiffContext,
};
use crate::diff::table::{diff_table, mark_whole_table};
use crate::numbering::remap_ppr_num_id;
use crate::styles::{layout_ppr_snapshot, ppr_layout_equal};
use crate::xml_tree::{canonicalize_ppr, insert_ppr_child, XmlElement, XmlNode};
use similar::{capture_diff_slices, Algorithm, DiffOp};
use std::collections::{HashMap, HashSet};

#[derive(Debug, Clone)]
enum Block {
    Para(XmlElement),
    Table(XmlElement),
    /// Preserved trailing body-level `w:sectPr` or non-content wrapper.
    Other(XmlNode),
}

impl Block {
    fn is_para(&self) -> bool {
        matches!(self, Block::Para(_))
    }

    fn as_el(&self) -> Option<&XmlElement> {
        match self {
            Block::Para(e) | Block::Table(e) => Some(e),
            Block::Other(_) => None,
        }
    }

    fn sig(&self) -> String {
        match self {
            Block::Para(p) => format!("P:{}", normalize_ws(&p.word_text())),
            Block::Table(t) => format!("T:{}", normalize_ws(&t.word_text())),
            Block::Other(XmlNode::Element(e)) => format!("O:{}:{}", e.local(), e.text_content()),
            Block::Other(_) => "O:".to_string(),
        }
    }
}

fn normalize_ws(s: &str) -> String {
    s.split_whitespace().collect::<Vec<_>>().join(" ")
}

fn extract_blocks(nodes: &[XmlNode]) -> Vec<Block> {
    let mut out = Vec::new();
    for node in nodes {
        if let XmlNode::Element(el) = node {
            match el.local() {
                "p" => out.push(Block::Para(el.clone())),
                "tbl" => out.push(Block::Table(el.clone())),
                "sdt" => {
                    // Unwrap block-level content controls so paragraphs/tables compare directly.
                    if let Some(sc) = el.first_child("sdtContent") {
                        out.extend(extract_blocks(&sc.children));
                    }
                }
                "customXml" => {
                    out.extend(extract_blocks(&el.children));
                }
                // Drop top-level bookmarks/proofErr between blocks only if needed; keep sectPr!
                "sectPr" => out.push(Block::Other(node.clone())),
                "bookmarkStart" | "bookmarkEnd" | "commentRangeStart" | "commentRangeEnd" => {
                    out.push(Block::Other(node.clone()));
                }
                _ => {}
            }
        }
    }
    out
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

fn diff_matched_paragraph(
    orig_p: &XmlElement,
    mod_p: &XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> XmlElement {
    let mut out = XmlElement::new(mod_p.tag.clone());
    out.attrs = mod_p.attrs.clone();

    let orig_ppr = orig_p.first_child("pPr");
    let mod_ppr = mod_p.first_child("pPr");

    let mut ppr_opt = mod_ppr.cloned();
    if !ppr_layout_equal(orig_ppr, mod_ppr) {
        let mut ppr = ppr_opt.unwrap_or_else(|| XmlElement::w(&ids.prefix, "pPr"));
        let mut ch = ids.make_wrapper("pPrChange", AUTHOR_FORMATTING);
        let mut old_snap = layout_ppr_snapshot(&ids.prefix, orig_ppr);
        remap_ppr_num_id(&mut old_snap, ctx.num_id_map);
        ch.children.push(XmlNode::Element(old_snap));
        insert_ppr_child(&mut ppr, ch);
        canonicalize_ppr(&mut ppr);
        ppr_opt = Some(ppr);
    }

    if let Some(ppr) = ppr_opt {
        out.children.push(XmlNode::Element(ppr));
    }

    let orig_sty = para_style(orig_p);
    let mod_sty = para_style(mod_p);
    let mut txbx_diff = |obox: &XmlElement,
                         mbox: &XmlElement,
                         c: &mut DiffContext<'_>,
                         g: &mut IdGen| {
        diff_blocks_inner(&obox.children, &mbox.children, c, g, false)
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
    out.children.extend(content);
    out
}

/// Top-level public block differ for a story container (body, header, footer, footnote, endnote, cell, textbox).
pub fn diff_blocks(
    orig_nodes: &[XmlNode],
    mod_nodes: &[XmlNode],
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Vec<XmlNode> {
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
    MoveTo {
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
) -> Vec<XmlNode> {
    let orig_all = extract_blocks(orig_nodes);
    let mod_all = extract_blocks(mod_nodes);

    // Separate trailing body sectPr and standalone structural non-content nodes.
    let mut mod_sect_pr: Option<XmlNode> = None;
    let orig_blocks: Vec<Block> = orig_all
        .into_iter()
        .filter(|b| !matches!(b, Block::Other(_)))
        .collect();
    let mut mod_blocks: Vec<Block> = Vec::new();
    for b in mod_all {
        match b {
            Block::Other(XmlNode::Element(ref e)) if e.local() == "sectPr" => {
                mod_sect_pr = Some(XmlNode::Element(e.clone()));
            }
            Block::Other(_) => {}
            other => mod_blocks.push(other),
        }
    }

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

    // 2. Native move detection across unmatched Delete and Insert paragraph blocks.
    detect_moves(&orig_blocks, &mod_blocks, &orig_sigs, &mod_sigs, &mut plan, ids);

    // 2b. Canonicalize swapped equal-length adjacent blocks (MoveTo A, Equal B, MoveFrom A)
    //     -> (MoveFrom B, Equal A, MoveTo B) so the first block from the original is shown moving forward.
    normalize_swapped_moves(&orig_blocks, &mod_blocks, &mut plan);

    // 3. Emit XML nodes from plan.
    let mut out: Vec<XmlNode> = Vec::new();
    for item in plan {
        match item {
            PlanItem::Equal(oi, mi) => {
                emit_equal_block(&orig_blocks[oi], &mod_blocks[mi], ctx, ids, &mut out);
            }
            PlanItem::Delete(oi) => {
                emit_single_block(&orig_blocks[oi], ChangeMode::Delete, ctx, ids, true, &mut out);
            }
            PlanItem::Insert(mi) => {
                emit_single_block(&mod_blocks[mi], ChangeMode::Insert, ctx, ids, false, &mut out);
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
            PlanItem::MoveTo { mod_idx, name } => {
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
                    ctx,
                    ids,
                    &mut out,
                );
            }
        }
    }

    if let Some(sp) = mod_sect_pr {
        out.push(sp);
    }
    out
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

fn detect_moves(
    orig_blocks: &[Block],
    mod_blocks: &[Block],
    orig_sigs: &[String],
    mod_sigs: &[String],
    plan: &mut [PlanItem],
    ids: &mut IdGen,
) {
    let del_positions: Vec<(usize, usize)> = plan
        .iter()
        .enumerate()
        .filter_map(|(pos, item)| match item {
            PlanItem::Delete(oi) if orig_blocks[*oi].is_para() => {
                if let Block::Para(p) = &orig_blocks[*oi] {
                    if is_movable_para(p) {
                        return Some((pos, *oi));
                    }
                }
                None
            }
            _ => None,
        })
        .collect();

    let ins_positions: Vec<(usize, usize)> = plan
        .iter()
        .enumerate()
        .filter_map(|(pos, item)| match item {
            PlanItem::Insert(mi) if mod_blocks[*mi].is_para() => {
                if let Block::Para(p) = &mod_blocks[*mi] {
                    if is_movable_para(p) {
                        return Some((pos, *mi));
                    }
                }
                None
            }
            _ => None,
        })
        .collect();

    if del_positions.is_empty() || ins_positions.is_empty() {
        return;
    }

    let mut del_used: HashSet<usize> = HashSet::new();
    let mut ins_used: HashSet<usize> = HashSet::new();
    let mut move_from_map: HashMap<usize, String> = HashMap::new();
    let mut move_to_map: HashMap<usize, String> = HashMap::new();

    // First match exact contiguous multi-paragraph runs (shared move name).
    for di in 0..del_positions.len() {
        if del_used.contains(&di) {
            continue;
        }
        let (_, oi0) = del_positions[di];
        let mut best_run: Option<(usize, usize)> = None; // (ins_start_idx, run_len)
        for ii in 0..ins_positions.len() {
            if ins_used.contains(&ii) {
                continue;
            }
            let (_, mi0) = ins_positions[ii];
            if orig_sigs[oi0] != mod_sigs[mi0] {
                continue;
            }
            let mut len = 1usize;
            while di + len < del_positions.len()
                && ii + len < ins_positions.len()
                && !del_used.contains(&(di + len))
                && !ins_used.contains(&(ii + len))
                && del_positions[di + len].1 == del_positions[di + len - 1].1 + 1
                && ins_positions[ii + len].1 == ins_positions[ii + len - 1].1 + 1
                && orig_sigs[del_positions[di + len].1] == mod_sigs[ins_positions[ii + len].1]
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
                move_from_map.insert(del_positions[di + k].0, name.clone());
                move_to_map.insert(ins_positions[ii + k].0, name.clone());
            }
        }
    }

    for (pos, name) in move_from_map {
        if let PlanItem::Delete(oi) = plan[pos] {
            plan[pos] = PlanItem::MoveFrom { orig_idx: oi, name };
        }
    }
    for (pos, name) in move_to_map {
        if let PlanItem::Insert(mi) = plan[pos] {
            plan[pos] = PlanItem::MoveTo { mod_idx: mi, name };
        }
    }
}

fn emit_equal_block(
    ob: &Block,
    mb: &Block,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    out: &mut Vec<XmlNode>,
) {
    match (ob, mb) {
        (Block::Para(op), Block::Para(mp)) => {
            out.push(XmlNode::Element(diff_matched_paragraph(op, mp, ctx, ids)));
        }
        (Block::Table(ot), Block::Table(mt)) => {
            out.push(XmlNode::Element(diff_table(ot, mt, ctx, ids)));
        }
        _ => {
            emit_single_block(ob, ChangeMode::Delete, ctx, ids, true, out);
            emit_single_block(mb, ChangeMode::Insert, ctx, ids, false, out);
        }
    }
}

fn emit_single_block(
    b: &Block,
    mode: ChangeMode,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
    out: &mut Vec<XmlNode>,
) {
    match b {
        Block::Para(p) => {
            out.push(XmlNode::Element(mark_whole_paragraph(p, mode, ctx, ids, is_orig)));
        }
        Block::Table(t) => {
            out.push(XmlNode::Element(mark_whole_table(t, mode, ctx, ids, is_orig)));
        }
        Block::Other(n) => out.push(n.clone()),
    }
}

#[allow(clippy::too_many_arguments)]
fn emit_replace_hunk(
    orig_blocks: &[Block],
    mod_blocks: &[Block],
    orig_sigs: &[String],
    mod_sigs: &[String],
    orig_range: &[usize],
    mod_range: &[usize],
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    out: &mut Vec<XmlNode>,
) {
    // Same-type 1-to-1 pair (e.g. one paragraph edited or one table edited).
    if orig_range.len() == 1 && mod_range.len() == 1 {
        let oi = orig_range[0];
        let mi = mod_range[0];
        match (&orig_blocks[oi], &mod_blocks[mi]) {
            (Block::Para(op), Block::Para(mp)) => {
                out.push(XmlNode::Element(diff_matched_paragraph(op, mp, ctx, ids)));
                return;
            }
            (Block::Table(ot), Block::Table(mt)) => {
                out.push(XmlNode::Element(diff_table(ot, mt, ctx, ids)));
                return;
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
                out.push(XmlNode::Element(first));
                out.push(XmlNode::Element(second));
                return;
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
                out.push(XmlNode::Element(first));
                out.push(XmlNode::Element(second));
                return;
            }
        }
    }

    // Order-preserving pairing of similar paragraphs/tables inside a multi-block replace hunk.
    let mut oi = 0usize;
    let mut mi = 0usize;
    while oi < orig_range.len() && mi < mod_range.len() {
        let o_idx = orig_range[oi];
        let m_idx = mod_range[mi];
        let ob = &orig_blocks[o_idx];
        let mb = &mod_blocks[m_idx];

        match (ob, mb) {
            (Block::Para(op), Block::Para(mp)) => {
                let sim = word_similarity(&orig_sigs[o_idx][2..], &mod_sigs[m_idx][2..]);
                if sim >= 0.35 || (orig_range.len() - oi == mod_range.len() - mi) {
                    out.push(XmlNode::Element(diff_matched_paragraph(op, mp, ctx, ids)));
                    oi += 1;
                    mi += 1;
                } else if orig_range.len() - oi > mod_range.len() - mi {
                    emit_single_block(ob, ChangeMode::Delete, ctx, ids, true, out);
                    oi += 1;
                } else {
                    emit_single_block(mb, ChangeMode::Insert, ctx, ids, false, out);
                    mi += 1;
                }
            }
            (Block::Table(ot), Block::Table(mt)) => {
                out.push(XmlNode::Element(diff_table(ot, mt, ctx, ids)));
                oi += 1;
                mi += 1;
            }
            (Block::Table(_), Block::Para(_)) => {
                emit_single_block(ob, ChangeMode::Delete, ctx, ids, true, out);
                oi += 1;
            }
            (Block::Para(_), Block::Table(_)) => {
                emit_single_block(mb, ChangeMode::Insert, ctx, ids, false, out);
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
        emit_single_block(&orig_blocks[orig_range[oi]], ChangeMode::Delete, ctx, ids, true, out);
        oi += 1;
    }
    while mi < mod_range.len() {
        emit_single_block(&mod_blocks[mod_range[mi]], ChangeMode::Insert, ctx, ids, false, out);
        mi += 1;
    }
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
    let sep = if mt == format!("{o0t} {o1t}") {
        " "
    } else if mt == format!("{o0t}{o1t}") {
        ""
    } else {
        return None;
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
    p0.children.extend(clone_non_ppr(o0));

    let mut p1 = XmlElement::new(mod_p.tag.clone());
    p1.attrs = mod_p.attrs.clone();
    if let Some(ppr1) = mod_p.first_child("pPr") {
        p1.children.push(XmlNode::Element(ppr1.clone()));
    }
    if !sep.is_empty() {
        let mut ins = ids.make_wrapper("ins", AUTHOR_INSERTED);
        let mut r = XmlElement::w(&ids.prefix, "r");
        r.children.push(XmlNode::Element(ids.make_text_el("t", sep)));
        ins.children.push(XmlNode::Element(r));
        p1.children.push(XmlNode::Element(ins));
    }
    p1.children.extend(clone_non_ppr(o1));
    Some((p0, p1))
}
