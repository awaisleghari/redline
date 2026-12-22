use crate::ir::{
    BlockKind, CanonicalDoc, DiffCounts, DiffHunk, DocKind, IrBlock, IrToken, PageBox, PageMatch,
    PdfCompareOutput, RenderedRedlineBlock, StyledRun, TextAlign,
};
use similar::{Algorithm, DiffTag, TextDiff};
use std::collections::{HashMap, HashSet};
use std::ops::Range;

#[derive(Clone)]
struct FlatToken<'a> {
    tok: &'a IrToken,
    key: String,
    block_idx: usize,
    block_kind: BlockKind,
    block_level: Option<u8>,
    cell_idx: Option<usize>,
}

fn normalized_key(tok: &IrToken) -> String {
    let base = if tok.norm.is_empty() {
        tok.raw.as_str()
    } else {
        tok.norm.as_str()
    };
    if base.chars().any(|c| c.is_uppercase()) {
        base.to_lowercase()
    } else {
        base.to_string()
    }
}

fn flatten_stream<'a>(blocks: &'a [IrBlock]) -> Vec<FlatToken<'a>> {
    let total_est: usize = blocks.iter().map(|b| b.tokens.len()).sum();
    let mut out = Vec::with_capacity(total_est);
    for (block_idx, block) in blocks.iter().enumerate() {
        if block.kind == BlockKind::TableRow {
            if let Some(ref cells) = block.cells {
                if !cells.is_empty() {
                    for (c_idx, cell) in cells.iter().enumerate() {
                        for tok in cell {
                            out.push(FlatToken {
                                tok,
                                key: normalized_key(tok),
                                block_idx,
                                block_kind: block.kind,
                                block_level: block.level,
                                cell_idx: Some(c_idx),
                            });
                        }
                    }
                    continue;
                }
            }
        }
        for tok in &block.tokens {
            out.push(FlatToken {
                tok,
                key: normalized_key(tok),
                block_idx,
                block_kind: block.kind,
                block_level: block.level,
                cell_idx: None,
            });
        }
    }
    out
}

fn is_closing_quote_following_key(next_key: Option<&str>) -> bool {
    matches!(
        next_key,
        Some("," | "." | ";" | ":" | ")" | "]" | "}" | "!" | "?" | "means" | "has" | "shall")
    )
}

fn join_strings_readable<'a>(strs: impl Iterator<Item = &'a str>) -> String {
    let items: Vec<&'a str> = strs.collect();
    let mut out = String::new();
    let mut prev_no_space_after = false;
    let mut in_double_quote = false;
    for (idx, &t) in items.iter().enumerate() {
        let mut no_space_before = matches!(
            t,
            "." | "," | ";" | ":" | ")" | "]" | "}" | "%" | "!" | "?" | "'" | "\u{201D}" | "\u{2019}"
        );
        let mut no_space_after =
            matches!(t, "(" | "[" | "{" | "$" | "£" | "€" | "\u{201C}" | "\u{2018}");
        if t == "\"" {
            let next_t = items.get(idx + 1).copied();
            let treat_closing = !prev_no_space_after
                && (in_double_quote || (idx == 0 && is_closing_quote_following_key(next_t)));
            if treat_closing {
                no_space_before = true;
                no_space_after = false;
                in_double_quote = false;
            } else {
                no_space_before = false;
                no_space_after = true;
                in_double_quote = true;
            }
        }
        if idx > 0 && !no_space_before && !prev_no_space_after {
            out.push(' ');
        }
        out.push_str(t);
        prev_no_space_after = no_space_after;
    }
    out
}

fn join_slice_with_runs(slice: &[FlatToken<'_>]) -> (String, Vec<StyledRun>) {
    let mut out = String::new();
    let mut runs: Vec<StyledRun> = Vec::new();
    let mut prev_no_space_after = false;
    let mut in_double_quote = false;

    for (idx, ft) in slice.iter().enumerate() {
        let t = ft.tok.raw.as_str();
        let mut no_space_before = matches!(
            t,
            "." | "," | ";" | ":" | ")" | "]" | "}" | "%" | "!" | "?" | "'" | "\u{201D}" | "\u{2019}"
        );
        let mut no_space_after =
            matches!(t, "(" | "[" | "{" | "$" | "£" | "€" | "\u{201C}" | "\u{2018}");
        if t == "\"" {
            let geom_closing = if idx > 0 {
                let prev_tok = slice[idx - 1].tok;
                if !prev_no_space_after
                    && prev_tok.page > 0
                    && prev_tok.page == ft.tok.page
                    && (prev_tok.y - ft.tok.y).abs() <= 4.0
                    && prev_tok.w > 0.0
                    && ft.tok.w > 0.0
                {
                    let gap = ft.tok.x - (prev_tok.x + prev_tok.w);
                    Some(gap <= 1.2)
                } else {
                    None
                }
            } else {
                None
            };
            let next_raw = slice.get(idx + 1).map(|n| n.tok.raw.as_str());
            let treat_closing = match geom_closing {
                Some(is_close) => is_close,
                None => {
                    !prev_no_space_after
                        && (in_double_quote
                            || (idx == 0 && is_closing_quote_following_key(next_raw)))
                }
            };
            if treat_closing {
                no_space_before = true;
                no_space_after = false;
                in_double_quote = false;
            } else {
                no_space_before = false;
                no_space_after = true;
                in_double_quote = true;
            }
        }
        let need_space = idx > 0 && !no_space_before && !prev_no_space_after;

        let font_size = if ft.tok.font_size > 0.0 {
            Some((ft.tok.font_size * 2.0).round() / 2.0)
        } else {
            None
        };
        let fam = ft.tok.font_family.clone();

        if need_space {
            out.push(' ');
            if let Some(last) = runs.last_mut() {
                last.text.push(' ');
            } else {
                runs.push(StyledRun {
                    text: " ".to_string(),
                    bold: ft.tok.bold,
                    italic: ft.tok.italic,
                    font_size,
                    font_family: fam.clone(),
                });
            }
        }
        out.push_str(t);

        let same_style = runs.last().is_some_and(|last| {
            last.bold == ft.tok.bold
                && last.italic == ft.tok.italic
                && last.font_size == font_size
                && last.font_family == fam
        });
        if same_style {
            runs.last_mut().unwrap().text.push_str(t);
        } else {
            runs.push(StyledRun {
                text: t.to_string(),
                bold: ft.tok.bold,
                italic: ft.tok.italic,
                font_size,
                font_family: fam,
            });
        }
        prev_no_space_after = no_space_after;
    }

    (out, runs)
}

pub fn compact_boxes<'a>(tokens: impl Iterator<Item = &'a IrToken>) -> Vec<PageBox> {
    let mut out: Vec<PageBox> = Vec::new();
    for tok in tokens {
        if tok.page == 0 || tok.w <= 0.0 || tok.h <= 0.0 {
            continue;
        }
        let b = PageBox {
            page: tok.page,
            x: tok.x,
            y: tok.y,
            w: tok.w,
            h: tok.h,
        };
        if let Some(last) = out.last_mut() {
            let same_page = last.page == b.page;
            let same_line = (last.y - b.y).abs() <= (last.h.max(b.h) * 0.6).max(3.0);
            let close_x = b.x <= last.x + last.w + 18.0 && b.x + b.w >= last.x - 6.0;
            if same_page && same_line && close_x {
                let x0 = last.x.min(b.x);
                let y0 = last.y.min(b.y);
                let x1 = (last.x + last.w).max(b.x + b.w);
                let y1 = (last.y + last.h).max(b.y + b.h);
                last.x = x0;
                last.y = y0;
                last.w = x1 - x0;
                last.h = y1 - y0;
                continue;
            }
        }
        out.push(b);
    }
    out
}

#[derive(Clone, Debug)]
enum StreamSeg {
    Equal { orig: Range<usize>, mod_: Range<usize> },
    Delete { orig: Range<usize> },
    Insert { mod_: Range<usize> },
    MoveFrom { orig: Range<usize>, move_id: u32 },
    MoveTo { mod_: Range<usize>, move_id: u32 },
}

fn fnv1a_3gram(a: &str, b: &str, c: &str) -> u64 {
    let mut h: u64 = 0xcbf29ce484222325;
    for s in [a, b, c] {
        for &byte in s.as_bytes() {
            h ^= byte as u64;
            h = h.wrapping_mul(0x100000001b3);
        }
        h ^= 0xff;
        h = h.wrapping_mul(0x100000001b3);
    }
    h
}

#[derive(Clone, Copy)]
struct AlignedSpan {
    old_start: usize,
    old_end: usize,
    new_start: usize,
    new_end: usize,
    eq_tokens: usize,
    sim: f32,
}

fn best_aligned_subspan(del_keys: &[&str], ins_keys: &[&str]) -> Option<AlignedSpan> {
    if del_keys.len() < 6 || ins_keys.len() < 6 {
        return None;
    }
    let diff = TextDiff::configure()
        .algorithm(Algorithm::Myers)
        .diff_slices(del_keys, ins_keys);

    let mut eqs: Vec<(usize, usize, usize, usize)> = diff
        .ops()
        .iter()
        .filter(|op| op.tag() == DiffTag::Equal)
        .map(|op| {
            let o = op.old_range();
            let n = op.new_range();
            (o.start, o.end, n.start, n.end)
        })
        .collect();

    if eqs.is_empty() {
        return None;
    }

    // Snap boundary-shifted tiny Equal matches back onto adjacent Equal runs
    // (e.g. when trailing "." was matched across a deleted paragraph instead of locally).
    let mut k = 0;
    while k + 1 < eqs.len() {
        let cur = eqs[k];
        let nxt = eqs[k + 1];
        let n_len = nxt.1 - nxt.0;
        if nxt.2 == cur.3
            && nxt.0 > cur.1
            && cur.1 + n_len <= nxt.0
            && del_keys[cur.1..cur.1 + n_len] == ins_keys[nxt.2..nxt.3]
        {
            eqs[k].1 += n_len;
            eqs[k].3 += n_len;
            eqs.remove(k + 1);
            continue;
        }
        if nxt.0 == cur.1
            && nxt.2 > cur.3
            && cur.3 + n_len <= nxt.2
            && ins_keys[cur.3..cur.3 + n_len] == del_keys[nxt.0..nxt.1]
        {
            eqs[k].1 += n_len;
            eqs[k].3 += n_len;
            eqs.remove(k + 1);
            continue;
        }
        k += 1;
    }

    let mut best: Option<AlignedSpan> = None;
    for i in 0..eqs.len() {
        let mut eq_sum = 0usize;
        let max_j = (i + 24).min(eqs.len());
        for j in i..max_j {
            eq_sum += eqs[j].1 - eqs[j].0;
            let d0 = eqs[i].0;
            let d1 = eqs[j].1;
            let n0 = eqs[i].2;
            let n1 = eqs[j].3;
            let d_len = d1 - d0;
            let n_len = n1 - n0;
            let max_len = d_len.max(n_len);
            let sim = (eq_sum as f32) / (max_len as f32);
            if d_len >= 6 && n_len >= 6 && eq_sum >= 6 && sim >= 0.85 {
                let replace = match best {
                    None => true,
                    Some(b) => {
                        eq_sum > b.eq_tokens
                            || (eq_sum == b.eq_tokens && sim > b.sim)
                    }
                };
                if replace {
                    best = Some(AlignedSpan {
                        old_start: d0,
                        old_end: d1,
                        new_start: n0,
                        new_end: n1,
                        eq_tokens: eq_sum,
                        sim,
                    });
                }
            }
            if j > i && sim < 0.65 && (d_len - eq_sum) > 4 && (n_len - eq_sum) > 4 {
                break;
            }
        }
    }
    best
}

fn detect_moves(
    mut segs: Vec<StreamSeg>,
    orig_keys: &[&str],
    mod_keys: &[&str],
    next_move_id: &mut u32,
) -> (Vec<StreamSeg>, u32) {
    let mut moves_paired = 0u32;

    loop {
        // Build 3-gram index on active Delete segments of length >= 6
        let mut shingle_index: HashMap<u64, Vec<usize>> = HashMap::new();
        let mut has_del = false;
        let mut has_ins = false;

        for (seg_idx, seg) in segs.iter().enumerate() {
            match seg {
                StreamSeg::Delete { orig } if orig.len() >= 6 => {
                    has_del = true;
                    let slice = &orig_keys[orig.clone()];
                    let mut seen: HashSet<u64> = HashSet::new();
                    for w in slice.windows(3) {
                        let h = fnv1a_3gram(w[0], w[1], w[2]);
                        if seen.insert(h) {
                            shingle_index.entry(h).or_default().push(seg_idx);
                        }
                    }
                }
                StreamSeg::Insert { mod_ } if mod_.len() >= 6 => {
                    has_ins = true;
                }
                _ => {}
            }
        }

        if !has_del || !has_ins {
            break;
        }

        #[derive(Clone, Copy)]
        struct Candidate {
            d_seg: usize,
            i_seg: usize,
            span: AlignedSpan,
        }

        let mut best_cand: Option<Candidate> = None;

        for (i_seg, seg) in segs.iter().enumerate() {
            let StreamSeg::Insert { mod_: i_range } = seg else {
                continue;
            };
            if i_range.len() < 6 {
                continue;
            }
            let i_slice = &mod_keys[i_range.clone()];
            let mut cand_del_segs: HashSet<usize> = HashSet::new();
            for w in i_slice.windows(3) {
                let h = fnv1a_3gram(w[0], w[1], w[2]);
                if let Some(list) = shingle_index.get(&h) {
                    for &d_idx in list {
                        cand_del_segs.insert(d_idx);
                    }
                }
            }
            if cand_del_segs.is_empty() {
                continue;
            }
            let mut sorted_cands: Vec<usize> = cand_del_segs.into_iter().collect();
            sorted_cands.sort_unstable();

            for d_seg in sorted_cands {
                let StreamSeg::Delete { orig: d_range } = &segs[d_seg] else {
                    continue;
                };
                let d_slice = &orig_keys[d_range.clone()];
                if let Some(span) = best_aligned_subspan(d_slice, i_slice) {
                    let better = match best_cand {
                        None => true,
                        Some(bc) => {
                            span.eq_tokens > bc.span.eq_tokens
                                || (span.eq_tokens == bc.span.eq_tokens
                                    && (span.sim > bc.span.sim
                                        || (span.sim == bc.span.sim
                                            && (d_seg < bc.d_seg
                                                || (d_seg == bc.d_seg && i_seg < bc.i_seg)))))
                        }
                    };
                    if better {
                        best_cand = Some(Candidate { d_seg, i_seg, span });
                    }
                }
            }
        }

        let Some(cand) = best_cand else {
            break;
        };

        let move_id = *next_move_id;
        *next_move_id += 1;
        moves_paired += 1;

        let d_orig = match &segs[cand.d_seg] {
            StreamSeg::Delete { orig } => orig.clone(),
            _ => unreachable!(),
        };
        let i_mod = match &segs[cand.i_seg] {
            StreamSeg::Insert { mod_ } => mod_.clone(),
            _ => unreachable!(),
        };

        let d_abs_start = d_orig.start + cand.span.old_start;
        let d_abs_end = d_orig.start + cand.span.old_end;
        let i_abs_start = i_mod.start + cand.span.new_start;
        let i_abs_end = i_mod.start + cand.span.new_end;

        let mut d_repl = Vec::with_capacity(3);
        if d_orig.start < d_abs_start {
            d_repl.push(StreamSeg::Delete {
                orig: d_orig.start..d_abs_start,
            });
        }
        d_repl.push(StreamSeg::MoveFrom {
            orig: d_abs_start..d_abs_end,
            move_id,
        });
        if d_abs_end < d_orig.end {
            d_repl.push(StreamSeg::Delete {
                orig: d_abs_end..d_orig.end,
            });
        }

        let mut i_repl = Vec::with_capacity(3);
        if i_mod.start < i_abs_start {
            i_repl.push(StreamSeg::Insert {
                mod_: i_mod.start..i_abs_start,
            });
        }
        i_repl.push(StreamSeg::MoveTo {
            mod_: i_abs_start..i_abs_end,
            move_id,
        });
        if i_abs_end < i_mod.end {
            i_repl.push(StreamSeg::Insert {
                mod_: i_abs_end..i_mod.end,
            });
        }

        // Replace higher index first so lower index stays valid
        if cand.d_seg > cand.i_seg {
            segs.splice(cand.d_seg..=cand.d_seg, d_repl);
            segs.splice(cand.i_seg..=cand.i_seg, i_repl);
        } else {
            segs.splice(cand.i_seg..=cand.i_seg, i_repl);
            segs.splice(cand.d_seg..=cand.d_seg, d_repl);
        }
    }

    (segs, moves_paired)
}

fn seg_to_hunk(
    seg: &StreamSeg,
    orig_flat: &[FlatToken],
    mod_flat: &[FlatToken],
    stream_name: &str,
) -> DiffHunk {
    match seg {
        StreamSeg::Equal { orig, mod_ } => {
            let o_slice = &orig_flat[orig.clone()];
            let m_slice = &mod_flat[mod_.clone()];
            let (text, runs) = join_slice_with_runs(m_slice);
            DiffHunk {
                op: "equal".to_string(),
                stream: stream_name.to_string(),
                move_id: None,
                text,
                normalized: join_strings_readable(m_slice.iter().map(|ft| ft.key.as_str())),
                token_count: m_slice.len() as u32,
                orig_boxes: compact_boxes(o_slice.iter().map(|ft| ft.tok)),
                mod_boxes: compact_boxes(m_slice.iter().map(|ft| ft.tok)),
                runs,
            }
        }
        StreamSeg::Delete { orig } => {
            let o_slice = &orig_flat[orig.clone()];
            let (text, runs) = join_slice_with_runs(o_slice);
            DiffHunk {
                op: "delete".to_string(),
                stream: stream_name.to_string(),
                move_id: None,
                text,
                normalized: join_strings_readable(o_slice.iter().map(|ft| ft.key.as_str())),
                token_count: o_slice.len() as u32,
                orig_boxes: compact_boxes(o_slice.iter().map(|ft| ft.tok)),
                mod_boxes: Vec::new(),
                runs,
            }
        }
        StreamSeg::Insert { mod_ } => {
            let m_slice = &mod_flat[mod_.clone()];
            let (text, runs) = join_slice_with_runs(m_slice);
            DiffHunk {
                op: "insert".to_string(),
                stream: stream_name.to_string(),
                move_id: None,
                text,
                normalized: join_strings_readable(m_slice.iter().map(|ft| ft.key.as_str())),
                token_count: m_slice.len() as u32,
                orig_boxes: Vec::new(),
                mod_boxes: compact_boxes(m_slice.iter().map(|ft| ft.tok)),
                runs,
            }
        }
        StreamSeg::MoveFrom { orig, move_id } => {
            let o_slice = &orig_flat[orig.clone()];
            let (text, runs) = join_slice_with_runs(o_slice);
            DiffHunk {
                op: "move_from".to_string(),
                stream: stream_name.to_string(),
                move_id: Some(*move_id),
                text,
                normalized: join_strings_readable(o_slice.iter().map(|ft| ft.key.as_str())),
                token_count: o_slice.len() as u32,
                orig_boxes: compact_boxes(o_slice.iter().map(|ft| ft.tok)),
                mod_boxes: Vec::new(),
                runs,
            }
        }
        StreamSeg::MoveTo { mod_, move_id } => {
            let m_slice = &mod_flat[mod_.clone()];
            let (text, runs) = join_slice_with_runs(m_slice);
            DiffHunk {
                op: "move_to".to_string(),
                stream: stream_name.to_string(),
                move_id: Some(*move_id),
                text,
                normalized: join_strings_readable(m_slice.iter().map(|ft| ft.key.as_str())),
                token_count: m_slice.len() as u32,
                orig_boxes: Vec::new(),
                mod_boxes: compact_boxes(m_slice.iter().map(|ft| ft.tok)),
                runs,
            }
        }
    }
}

fn kind_to_string(k: BlockKind) -> String {
    match k {
        BlockKind::Heading => "Heading".to_string(),
        BlockKind::Paragraph => "Paragraph".to_string(),
        BlockKind::TableRow => "TableRow".to_string(),
    }
}

fn build_rendered_blocks(
    segs: &[StreamSeg],
    orig_blocks: &[IrBlock],
    mod_blocks: &[IrBlock],
    orig_flat: &[FlatToken],
    mod_flat: &[FlatToken],
    stream_name: &str,
) -> Vec<RenderedRedlineBlock> {
    enum Atom {
        Mod {
            mod_block_idx: usize,
            cell_idx: Option<usize>,
            kind: BlockKind,
            level: Option<u8>,
            seg: StreamSeg,
        },
        Orig {
            orig_block_idx: usize,
            cell_idx: Option<usize>,
            kind: BlockKind,
            level: Option<u8>,
            seg: StreamSeg,
        },
    }

    let mut atoms: Vec<Atom> = Vec::new();
    let mut orig_to_mod_eq: HashMap<usize, HashSet<usize>> = HashMap::new();

    for seg in segs {
        match seg {
            StreamSeg::Equal { orig, mod_ } => {
                let mut pos = 0usize;
                while pos < mod_.len() {
                    let b_idx = mod_flat[mod_.start + pos].block_idx;
                    let c_idx = mod_flat[mod_.start + pos].cell_idx;
                    let kind = mod_flat[mod_.start + pos].block_kind;
                    let level = mod_flat[mod_.start + pos].block_level;
                    let mut end = pos + 1;
                    while end < mod_.len()
                        && mod_flat[mod_.start + end].block_idx == b_idx
                        && mod_flat[mod_.start + end].cell_idx == c_idx
                    {
                        end += 1;
                    }
                    for k in pos..end {
                        let ob = orig_flat[orig.start + k].block_idx;
                        orig_to_mod_eq.entry(ob).or_default().insert(b_idx);
                    }
                    atoms.push(Atom::Mod {
                        mod_block_idx: b_idx,
                        cell_idx: c_idx,
                        kind,
                        level,
                        seg: StreamSeg::Equal {
                            orig: (orig.start + pos)..(orig.start + end),
                            mod_: (mod_.start + pos)..(mod_.start + end),
                        },
                    });
                    pos = end;
                }
            }
            StreamSeg::Insert { mod_ } => {
                let mut pos = mod_.start;
                while pos < mod_.end {
                    let b_idx = mod_flat[pos].block_idx;
                    let c_idx = mod_flat[pos].cell_idx;
                    let kind = mod_flat[pos].block_kind;
                    let level = mod_flat[pos].block_level;
                    let mut end = pos + 1;
                    while end < mod_.end
                        && mod_flat[end].block_idx == b_idx
                        && mod_flat[end].cell_idx == c_idx
                    {
                        end += 1;
                    }
                    atoms.push(Atom::Mod {
                        mod_block_idx: b_idx,
                        cell_idx: c_idx,
                        kind,
                        level,
                        seg: StreamSeg::Insert { mod_: pos..end },
                    });
                    pos = end;
                }
            }
            StreamSeg::MoveTo { mod_, move_id } => {
                let mut pos = mod_.start;
                while pos < mod_.end {
                    let b_idx = mod_flat[pos].block_idx;
                    let c_idx = mod_flat[pos].cell_idx;
                    let kind = mod_flat[pos].block_kind;
                    let level = mod_flat[pos].block_level;
                    let mut end = pos + 1;
                    while end < mod_.end
                        && mod_flat[end].block_idx == b_idx
                        && mod_flat[end].cell_idx == c_idx
                    {
                        end += 1;
                    }
                    atoms.push(Atom::Mod {
                        mod_block_idx: b_idx,
                        cell_idx: c_idx,
                        kind,
                        level,
                        seg: StreamSeg::MoveTo {
                            mod_: pos..end,
                            move_id: *move_id,
                        },
                    });
                    pos = end;
                }
            }
            StreamSeg::Delete { orig } => {
                let mut pos = orig.start;
                while pos < orig.end {
                    let b_idx = orig_flat[pos].block_idx;
                    let c_idx = orig_flat[pos].cell_idx;
                    let kind = orig_flat[pos].block_kind;
                    let level = orig_flat[pos].block_level;
                    let mut end = pos + 1;
                    while end < orig.end
                        && orig_flat[end].block_idx == b_idx
                        && orig_flat[end].cell_idx == c_idx
                    {
                        end += 1;
                    }
                    atoms.push(Atom::Orig {
                        orig_block_idx: b_idx,
                        cell_idx: c_idx,
                        kind,
                        level,
                        seg: StreamSeg::Delete { orig: pos..end },
                    });
                    pos = end;
                }
            }
            StreamSeg::MoveFrom { orig, move_id } => {
                let mut pos = orig.start;
                while pos < orig.end {
                    let b_idx = orig_flat[pos].block_idx;
                    let c_idx = orig_flat[pos].cell_idx;
                    let kind = orig_flat[pos].block_kind;
                    let level = orig_flat[pos].block_level;
                    let mut end = pos + 1;
                    while end < orig.end
                        && orig_flat[end].block_idx == b_idx
                        && orig_flat[end].cell_idx == c_idx
                    {
                        end += 1;
                    }
                    atoms.push(Atom::Orig {
                        orig_block_idx: b_idx,
                        cell_idx: c_idx,
                        kind,
                        level,
                        seg: StreamSeg::MoveFrom {
                            orig: pos..end,
                            move_id: *move_id,
                        },
                    });
                    pos = end;
                }
            }
        }
    }

    struct AccBlock {
        source_mod: Option<usize>,
        source_orig: Option<usize>,
        kind: BlockKind,
        level: Option<u8>,
        hunks: Vec<(Option<usize>, DiffHunk)>,
    }

    let mut acc: Vec<AccBlock> = Vec::new();
    type PendingHunks = (usize, Vec<(Option<usize>, DiffHunk)>);
    let mut pending_for_next_mod: Option<PendingHunks> = None;

    for (idx, atom) in atoms.iter().enumerate() {
        match atom {
            Atom::Mod {
                mod_block_idx,
                cell_idx,
                kind,
                level,
                seg,
            } => {
                let hunk = seg_to_hunk(seg, orig_flat, mod_flat, stream_name);
                if let Some(last) = acc.last_mut() {
                    if last.source_mod == Some(*mod_block_idx) {
                        if let Some((p_mod, mut pre_hunks)) = pending_for_next_mod.take() {
                            if p_mod == *mod_block_idx {
                                last.hunks.append(&mut pre_hunks);
                            }
                        }
                        last.hunks.push((*cell_idx, hunk));
                        continue;
                    }
                }
                let mut hunks = Vec::new();
                if let Some((p_mod, mut pre_hunks)) = pending_for_next_mod.take() {
                    if p_mod == *mod_block_idx {
                        hunks.append(&mut pre_hunks);
                    }
                }
                hunks.push((*cell_idx, hunk));
                acc.push(AccBlock {
                    source_mod: Some(*mod_block_idx),
                    source_orig: None,
                    kind: *kind,
                    level: *level,
                    hunks,
                });
            }
            Atom::Orig {
                orig_block_idx,
                cell_idx,
                kind,
                level,
                seg,
            } => {
                let hunk = seg_to_hunk(seg, orig_flat, mod_flat, stream_name);
                let linked_mods = orig_to_mod_eq.get(orig_block_idx);

                let prev_mod = acc.last().and_then(|b| b.source_mod);
                let attaches_prev = prev_mod
                    .map(|pm| linked_mods.map(|s| s.contains(&pm)).unwrap_or(false))
                    .unwrap_or(false);

                if attaches_prev {
                    acc.last_mut().unwrap().hunks.push((*cell_idx, hunk));
                    continue;
                }

                // Look ahead for the next Mod atom if it attaches to that next Mod block
                let next_mod = atoms[idx + 1..].iter().find_map(|a| match a {
                    Atom::Mod { mod_block_idx, .. } => Some(*mod_block_idx),
                    _ => None,
                });
                let attaches_next = next_mod
                    .map(|nm| linked_mods.map(|s| s.contains(&nm)).unwrap_or(false))
                    .unwrap_or(false);

                if attaches_next {
                    let nm = next_mod.unwrap();
                    match pending_for_next_mod {
                        Some((p_mod, ref mut list)) if p_mod == nm => {
                            list.push((*cell_idx, hunk));
                        }
                        _ => {
                            pending_for_next_mod = Some((nm, vec![(*cell_idx, hunk)]));
                        }
                    }
                    continue;
                }

                if let Some(last) = acc.last_mut() {
                    if last.source_orig == Some(*orig_block_idx) {
                        last.hunks.push((*cell_idx, hunk));
                        continue;
                    }
                }
                acc.push(AccBlock {
                    source_mod: None,
                    source_orig: Some(*orig_block_idx),
                    kind: *kind,
                    level: *level,
                    hunks: vec![(*cell_idx, hunk)],
                });
            }
        }
    }

    acc.into_iter()
        .enumerate()
        .map(|(id, b)| {
            let src = b
                .source_mod
                .and_then(|i| mod_blocks.get(i))
                .or_else(|| b.source_orig.and_then(|i| orig_blocks.get(i)));

            let num_cols = if b.kind == BlockKind::TableRow {
                src.and_then(|sb| sb.cells.as_ref().map(|c| c.len()))
                    .unwrap_or(0)
            } else {
                0
            };

            let (cells, hunks) = if b.kind == BlockKind::TableRow && num_cols > 0 {
                let mut cell_hunks: Vec<Vec<DiffHunk>> = vec![Vec::new(); num_cols];
                for (c_opt, h) in b.hunks {
                    let c = c_opt.unwrap_or(0).min(num_cols - 1);
                    cell_hunks[c].push(h);
                }
                let flat: Vec<DiffHunk> = cell_hunks.iter().flatten().cloned().collect();
                (Some(cell_hunks), flat)
            } else {
                (None, b.hunks.into_iter().map(|(_, h)| h).collect())
            };

            RenderedRedlineBlock {
                id: id as u32,
                kind: kind_to_string(b.kind),
                level: b.level,
                stream: stream_name.to_string(),
                hunks,
                cells,
                align: src.map(|s| s.align).unwrap_or(TextAlign::Left),
                indent_left_pt: src.map(|s| s.indent_left_pt).unwrap_or(0.0),
                first_line_indent_pt: src.map(|s| s.first_line_indent_pt).unwrap_or(0.0),
                space_before_pt: src.map(|s| s.space_before_pt).unwrap_or(0.0),
                space_after_pt: src.map(|s| s.space_after_pt).unwrap_or(0.0),
                line_height_pt: src.map(|s| s.line_height_pt).unwrap_or(0.0),
                font_size_pt: src.and_then(|s| s.font_size_pt),
            }
        })
        .collect()
}

fn is_block_boundary(flat: &[FlatToken<'_>], idx: usize) -> bool {
    idx == 0
        || idx >= flat.len()
        || flat[idx - 1].block_idx != flat[idx].block_idx
        || flat[idx - 1].cell_idx != flat[idx].cell_idx
}

fn align_segs_to_block_boundaries(
    mut segs: Vec<StreamSeg>,
    orig_flat: &[FlatToken<'_>],
    mod_flat: &[FlatToken<'_>],
    orig_keys: &[&str],
    mod_keys: &[&str],
) -> Vec<StreamSeg> {
    if segs.len() < 3 {
        return segs;
    }

    for i in 1..segs.len() - 1 {
        enum Kind {
            Ins {
                o0: usize,
                o1: usize,
                o2: usize,
                m0: usize,
                a0: usize,
                b0: usize,
                m2: usize,
            },
            Del {
                o0: usize,
                a0: usize,
                b0: usize,
                o2: usize,
                m0: usize,
                m1: usize,
                m2: usize,
            },
        }
        let kind = match (&segs[i - 1], &segs[i], &segs[i + 1]) {
            (
                StreamSeg::Equal { orig: o1, mod_: m1 },
                StreamSeg::Insert { mod_: ins },
                StreamSeg::Equal { orig: o2, mod_: m2 },
            ) if !ins.is_empty() && o1.end == o2.start && m1.end == ins.start && ins.end == m2.start => {
                Some(Kind::Ins {
                    o0: o1.start,
                    o1: o1.end,
                    o2: o2.end,
                    m0: m1.start,
                    a0: ins.start,
                    b0: ins.end,
                    m2: m2.end,
                })
            }
            (
                StreamSeg::Equal { orig: o1, mod_: m1 },
                StreamSeg::Delete { orig: del },
                StreamSeg::Equal { orig: o2, mod_: m2 },
            ) if !del.is_empty() && m1.end == m2.start && o1.end == del.start && del.end == o2.start => {
                Some(Kind::Del {
                    o0: o1.start,
                    a0: del.start,
                    b0: del.end,
                    o2: o2.end,
                    m0: m1.start,
                    m1: m1.end,
                    m2: m2.end,
                })
            }
            _ => None,
        };

        let Some(kind) = kind else { continue };

        match kind {
            Kind::Ins {
                o0,
                o1,
                o2,
                m0,
                a0,
                b0,
                m2,
            } => {
                let score_shift = |s: isize| -> (i32, isize) {
                    let a = (a0 as isize + s) as usize;
                    let b = (b0 as isize + s) as usize;
                    let o = (o1 as isize + s) as usize;
                    let mut sc = 0i32;
                    if is_block_boundary(mod_flat, a) {
                        sc += 4;
                    }
                    if is_block_boundary(mod_flat, b) {
                        sc += 4;
                    }
                    if is_block_boundary(orig_flat, o) {
                        sc += 2;
                    }
                    if o == o0 || o == o2 {
                        sc += 1;
                    }
                    (sc, -s.abs())
                };

                let mut best_s = 0isize;
                let mut best_key = score_shift(0);

                let prev_len = o1 - o0;
                for step in 1..=prev_len {
                    if mod_keys[b0 - step] != mod_keys[a0 - step] {
                        break;
                    }
                    let s = -(step as isize);
                    let k = score_shift(s);
                    if k > best_key {
                        best_key = k;
                        best_s = s;
                    }
                }

                let next_len = o2 - o1;
                for step in 1..=next_len {
                    if mod_keys[a0 + step - 1] != mod_keys[b0 + step - 1] {
                        break;
                    }
                    let s = step as isize;
                    let k = score_shift(s);
                    if k > best_key {
                        best_key = k;
                        best_s = s;
                    }
                }

                if best_s != 0 && best_key.0 > score_shift(0).0 {
                    let a = (a0 as isize + best_s) as usize;
                    let b = (b0 as isize + best_s) as usize;
                    let o = (o1 as isize + best_s) as usize;
                    segs[i - 1] = StreamSeg::Equal {
                        orig: o0..o,
                        mod_: m0..a,
                    };
                    segs[i] = StreamSeg::Insert { mod_: a..b };
                    segs[i + 1] = StreamSeg::Equal {
                        orig: o..o2,
                        mod_: b..m2,
                    };
                }
            }
            Kind::Del {
                o0,
                a0,
                b0,
                o2,
                m0,
                m1,
                m2,
            } => {
                let score_shift = |s: isize| -> (i32, isize) {
                    let a = (a0 as isize + s) as usize;
                    let b = (b0 as isize + s) as usize;
                    let m = (m1 as isize + s) as usize;
                    let mut sc = 0i32;
                    if is_block_boundary(orig_flat, a) {
                        sc += 4;
                    }
                    if is_block_boundary(orig_flat, b) {
                        sc += 4;
                    }
                    if is_block_boundary(mod_flat, m) {
                        sc += 2;
                    }
                    if m == m0 || m == m2 {
                        sc += 1;
                    }
                    (sc, -s.abs())
                };

                let mut best_s = 0isize;
                let mut best_key = score_shift(0);

                let prev_len = m1 - m0;
                for step in 1..=prev_len {
                    if orig_keys[b0 - step] != orig_keys[a0 - step] {
                        break;
                    }
                    let s = -(step as isize);
                    let k = score_shift(s);
                    if k > best_key {
                        best_key = k;
                        best_s = s;
                    }
                }

                let next_len = m2 - m1;
                for step in 1..=next_len {
                    if orig_keys[a0 + step - 1] != orig_keys[b0 + step - 1] {
                        break;
                    }
                    let s = step as isize;
                    let k = score_shift(s);
                    if k > best_key {
                        best_key = k;
                        best_s = s;
                    }
                }

                if best_s != 0 && best_key.0 > score_shift(0).0 {
                    let a = (a0 as isize + best_s) as usize;
                    let b = (b0 as isize + best_s) as usize;
                    let m = (m1 as isize + best_s) as usize;
                    segs[i - 1] = StreamSeg::Equal {
                        orig: o0..a,
                        mod_: m0..m,
                    };
                    segs[i] = StreamSeg::Delete { orig: a..b };
                    segs[i + 1] = StreamSeg::Equal {
                        orig: b..o2,
                        mod_: m..m2,
                    };
                }
            }
        }
    }

    segs.retain(|s| match s {
        StreamSeg::Equal { orig, .. } | StreamSeg::Delete { orig } => !orig.is_empty(),
        StreamSeg::Insert { mod_ } => !mod_.is_empty(),
        _ => true,
    });
    segs
}

fn diff_stream(
    orig_blocks: &[IrBlock],
    mod_blocks: &[IrBlock],
    stream_name: &str,
    next_move_id: &mut u32,
) -> (
    Vec<DiffHunk>,
    Vec<RenderedRedlineBlock>,
    u32,
    u32,
    u32,
    u32,
    u32,
) {
    let orig_flat = flatten_stream(orig_blocks);
    let mod_flat = flatten_stream(mod_blocks);

    let orig_keys: Vec<&str> = orig_flat.iter().map(|ft| ft.key.as_str()).collect();
    let mod_keys: Vec<&str> = mod_flat.iter().map(|ft| ft.key.as_str()).collect();

    let diff = TextDiff::configure()
        .algorithm(Algorithm::Myers)
        .diff_slices(&orig_keys, &mod_keys);

    let mut raw_segs: Vec<StreamSeg> = Vec::new();
    for op in diff.ops() {
        match op.tag() {
            DiffTag::Equal => raw_segs.push(StreamSeg::Equal {
                orig: op.old_range(),
                mod_: op.new_range(),
            }),
            DiffTag::Delete => raw_segs.push(StreamSeg::Delete {
                orig: op.old_range(),
            }),
            DiffTag::Insert => raw_segs.push(StreamSeg::Insert {
                mod_: op.new_range(),
            }),
            DiffTag::Replace => {
                raw_segs.push(StreamSeg::Delete {
                    orig: op.old_range(),
                });
                raw_segs.push(StreamSeg::Insert {
                    mod_: op.new_range(),
                });
            }
        }
    }

    let aligned_segs =
        align_segs_to_block_boundaries(raw_segs, &orig_flat, &mod_flat, &orig_keys, &mod_keys);
    let (final_segs, moves) = detect_moves(aligned_segs, &orig_keys, &mod_keys, next_move_id);

    let mut hunks = Vec::with_capacity(final_segs.len());
    let mut insertions = 0u32;
    let mut deletions = 0u32;

    for seg in &final_segs {
        let h = seg_to_hunk(seg, &orig_flat, &mod_flat, stream_name);
        match h.op.as_str() {
            "insert" => insertions += h.token_count,
            "delete" => deletions += h.token_count,
            _ => {}
        }
        hunks.push(h);
    }

    let rendered_blocks = build_rendered_blocks(
        &final_segs,
        orig_blocks,
        mod_blocks,
        &orig_flat,
        &mod_flat,
        stream_name,
    );

    (
        hunks,
        rendered_blocks,
        orig_flat.len() as u32,
        mod_flat.len() as u32,
        insertions,
        deletions,
        moves,
    )
}

fn fnv1a_shingle(tokens: &[&str]) -> u64 {
    let mut h: u64 = 0xcbf29ce484222325;
    for s in tokens {
        for &byte in s.as_bytes() {
            h ^= byte as u64;
            h = h.wrapping_mul(0x100000001b3);
        }
        h ^= 0x1f;
        h = h.wrapping_mul(0x100000001b3);
    }
    h
}

fn page_shingles(doc: &CanonicalDoc) -> Vec<HashSet<u64>> {
    let p_count = doc.page_count as usize;
    let mut body_by_page: Vec<Vec<String>> = vec![Vec::new(); p_count];
    let mut foot_by_page: Vec<Vec<String>> = vec![Vec::new(); p_count];

    for b in &doc.body_blocks {
        let iter: Box<dyn Iterator<Item = &IrToken>> = if b.kind == BlockKind::TableRow {
            if let Some(ref cells) = b.cells {
                Box::new(cells.iter().flat_map(|c| c.iter()))
            } else {
                Box::new(b.tokens.iter())
            }
        } else {
            Box::new(b.tokens.iter())
        };
        for t in iter {
            if t.page >= 1 && (t.page as usize) <= p_count {
                body_by_page[(t.page - 1) as usize].push(normalized_key(t));
            }
        }
    }

    for b in &doc.footnote_blocks {
        for t in &b.tokens {
            if t.page >= 1 && (t.page as usize) <= p_count {
                foot_by_page[(t.page - 1) as usize].push(normalized_key(t));
            }
        }
    }

    let mut out = Vec::with_capacity(p_count);
    for p in 0..p_count {
        let toks = if !body_by_page[p].is_empty() {
            &body_by_page[p]
        } else {
            &foot_by_page[p]
        };
        let mut set = HashSet::new();
        if toks.len() >= 3 {
            for w in toks.windows(3) {
                set.insert(fnv1a_shingle(&[w[0].as_str(), w[1].as_str(), w[2].as_str()]));
            }
        }
        if toks.len() < 8 && toks.len() >= 2 {
            for w in toks.windows(2) {
                set.insert(fnv1a_shingle(&[w[0].as_str(), w[1].as_str()]));
            }
        }
        if toks.len() <= 2 {
            for t in toks {
                set.insert(fnv1a_shingle(&[t.as_str()]));
            }
        }
        out.push(set);
    }
    out
}

pub fn build_page_map(orig: &CanonicalDoc, modified: &CanonicalDoc) -> Vec<PageMatch> {
    let p_orig = orig.page_count as usize;
    let p_mod = modified.page_count as usize;

    if p_orig == 0 && p_mod == 0 {
        return Vec::new();
    }
    if p_orig == 0 {
        return (1..=modified.page_count)
            .map(|m| PageMatch {
                orig_page: None,
                mod_page: Some(m),
                kind: "inserted_page".to_string(),
            })
            .collect();
    }
    if p_mod == 0 {
        return (1..=orig.page_count)
            .map(|o| PageMatch {
                orig_page: Some(o),
                mod_page: None,
                kind: "deleted_page".to_string(),
            })
            .collect();
    }

    // Handle single logical DOCX page gracefully against multi-page PDF without false skips
    if orig.source_kind == DocKind::Docx && modified.source_kind == DocKind::Pdf {
        let mut out = vec![PageMatch {
            orig_page: Some(1),
            mod_page: Some(1),
            kind: "matched".to_string(),
        }];
        for m in 2..=modified.page_count {
            out.push(PageMatch {
                orig_page: None,
                mod_page: Some(m),
                kind: "inserted_page".to_string(),
            });
        }
        return out;
    }
    if orig.source_kind == DocKind::Pdf && modified.source_kind == DocKind::Docx {
        let mut out = vec![PageMatch {
            orig_page: Some(1),
            mod_page: Some(1),
            kind: "matched".to_string(),
        }];
        for o in 2..=orig.page_count {
            out.push(PageMatch {
                orig_page: Some(o),
                mod_page: None,
                kind: "deleted_page".to_string(),
            });
        }
        return out;
    }

    let orig_shingles = page_shingles(orig);
    let mod_shingles = page_shingles(modified);

    // Document-frequency weights so unique anchor phrases break ties strongly
    let mut orig_df: HashMap<u64, usize> = HashMap::new();
    for s in &orig_shingles {
        for &h in s {
            *orig_df.entry(h).or_insert(0) += 1;
        }
    }
    let mut mod_df: HashMap<u64, usize> = HashMap::new();
    for s in &mod_shingles {
        for &h in s {
            *mod_df.entry(h).or_insert(0) += 1;
        }
    }

    let page_sim = |o_idx: usize, m_idx: usize| -> f64 {
        let os = &orig_shingles[o_idx];
        let ms = &mod_shingles[m_idx];
        if os.is_empty() && ms.is_empty() {
            // Two empty/0-word pages (e.g. wet-ink signature pages) align monotonically
            return 0.25;
        }
        if os.is_empty() || ms.is_empty() {
            return 0.0;
        }
        let mut inter_count = 0usize;
        let mut weighted_inter = 0.0f64;
        for &h in os {
            if ms.contains(&h) {
                inter_count += 1;
                let df = (*orig_df.get(&h).unwrap_or(&1)).max(*mod_df.get(&h).unwrap_or(&1));
                weighted_inter += if df == 1 { 3.0 } else { 1.0 / (df as f64) };
            }
        }
        if inter_count == 0 {
            return 0.0;
        }
        let union_count = os.len() + ms.len() - inter_count;
        let jaccard = (inter_count as f64) / (union_count as f64);
        let mut total_w = 0.0f64;
        for &h in os {
            let df = *orig_df.get(&h).unwrap_or(&1);
            total_w += if df == 1 { 3.0 } else { 1.0 / (df as f64) };
        }
        let anchor_score = (weighted_inter / total_w.max(1.0)).min(1.0);
        0.6 * jaccard + 0.4 * anchor_score
    };

    const MATCH_THRESHOLD: f64 = 0.12;
    const MATCH_BONUS: f64 = 0.05;

    let mut dp = vec![vec![0.0f64; p_mod + 1]; p_orig + 1];
    let mut choice = vec![vec![0u8; p_mod + 1]; p_orig + 1]; // 1 = del(i-1), 2 = ins(j-1), 3 = match

    for row in choice.iter_mut().skip(1) {
        row[0] = 1;
    }
    choice[0][1..].fill(2);

    for i in 1..=p_orig {
        for j in 1..=p_mod {
            let mut best = dp[i - 1][j];
            let mut act = 1u8;

            if dp[i][j - 1] > best {
                best = dp[i][j - 1];
                act = 2;
            }

            let sim = page_sim(i - 1, j - 1);
            if sim >= MATCH_THRESHOLD {
                let rel_o = (i as f64) / (p_orig as f64);
                let rel_m = (j as f64) / (p_mod as f64);
                let diag_tiebreak = 1e-4 * (rel_o - rel_m).abs();
                let score = dp[i - 1][j - 1] + sim + MATCH_BONUS - diag_tiebreak;
                if score > best {
                    best = score;
                    act = 3;
                }
            }

            dp[i][j] = best;
            choice[i][j] = act;
        }
    }

    let mut matches = Vec::new();
    let mut i = p_orig;
    let mut j = p_mod;
    while i > 0 || j > 0 {
        match choice[i][j] {
            3 => {
                matches.push(PageMatch {
                    orig_page: Some(i as u32),
                    mod_page: Some(j as u32),
                    kind: "matched".to_string(),
                });
                i -= 1;
                j -= 1;
            }
            1 => {
                matches.push(PageMatch {
                    orig_page: Some(i as u32),
                    mod_page: None,
                    kind: "deleted_page".to_string(),
                });
                i -= 1;
            }
            2 => {
                matches.push(PageMatch {
                    orig_page: None,
                    mod_page: Some(j as u32),
                    kind: "inserted_page".to_string(),
                });
                j -= 1;
            }
            _ => break,
        }
    }
    matches.reverse();
    matches
}

pub fn compare_canonical_docs(orig: &CanonicalDoc, modified: &CanonicalDoc) -> PdfCompareOutput {
    let mut next_move_id = 1u32;

    let (
        body_hunks,
        body_blocks,
        orig_body_cnt,
        mod_body_cnt,
        body_ins,
        body_del,
        body_moves,
    ) = diff_stream(&orig.body_blocks, &modified.body_blocks, "body", &mut next_move_id);

    let (
        footnote_hunks,
        footnote_blocks,
        orig_foot_cnt,
        mod_foot_cnt,
        foot_ins,
        foot_del,
        foot_moves,
    ) = diff_stream(
        &orig.footnote_blocks,
        &modified.footnote_blocks,
        "footnote",
        &mut next_move_id,
    );

    let page_map = build_page_map(orig, modified);

    let typography = modified
        .typography
        .clone()
        .or_else(|| orig.typography.clone());

    PdfCompareOutput {
        orig_tokens: orig_body_cnt + orig_foot_cnt,
        mod_tokens: mod_body_cnt + mod_foot_cnt,
        body_hunks,
        footnote_hunks,
        counts: DiffCounts {
            insertions: body_ins + foot_ins,
            deletions: body_del + foot_del,
            moves: body_moves + foot_moves,
        },
        page_map,
        body_blocks,
        footnote_blocks,
        typography,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ir::{make_tokens_for_text, make_tokens_for_text_with_font, BoxRect, DocTypography, TokenSource};

    fn para_block(id: u32, page: u32, text: &str) -> IrBlock {
        IrBlock {
            id,
            kind: BlockKind::Paragraph,
            level: None,
            cells: None,
            tokens: make_tokens_for_text(
                text,
                page,
                Some(&BoxRect {
                    page,
                    x: 72.0,
                    y: 100.0 + (id as f32) * 20.0,
                    w: 400.0,
                    h: 12.0,
                }),
                11.0,
                false,
                false,
                TokenSource::NativePdf,
                1.0,
            ),
            page,
            align: TextAlign::Left,
            indent_left_pt: 0.0,
            first_line_indent_pt: 0.0,
            space_before_pt: 0.0,
            space_after_pt: 0.0,
            line_height_pt: 0.0,
            font_size_pt: None,
        }
    }

    #[test]
    fn move_detection_splits_prefix_and_suffix_leftovers_without_losing_tokens() {
        let orig = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![
                para_block(
                    0,
                    1,
                    "Extra preface words. The Seller shall indemnify the Buyer fully.",
                ),
                para_block(
                    1,
                    1,
                    "Standard boilerplate covenants and general provisions remain completely unchanged in this agreement.",
                ),
            ],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 0,
            typography: None,
        };
        let modified = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![
                para_block(
                    0,
                    1,
                    "Standard boilerplate covenants and general provisions remain completely unchanged in this agreement.",
                ),
                para_block(
                    1,
                    1,
                    "The Seller shall indemnify the Buyer fully. Additional closing covenant.",
                ),
            ],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 0,
            typography: None,
        };

        let out = compare_canonical_docs(&orig, &modified);
        assert_eq!(out.counts.moves, 1);
        assert_eq!(out.counts.deletions, 4); // "Extra preface words ."
        assert_eq!(out.counts.insertions, 4); // ". Additional closing covenant"
        assert!(out
            .body_hunks
            .iter()
            .any(|h| h.op == "move_from" && h.move_id == Some(1)));
        assert!(out
            .body_hunks
            .iter()
            .any(|h| h.op == "move_to" && h.move_id == Some(1)));
        // Verify equal hunks carry both orig_boxes and mod_boxes
        for h in &out.body_hunks {
            match h.op.as_str() {
                "equal" => {
                    assert!(!h.orig_boxes.is_empty());
                    assert!(!h.mod_boxes.is_empty());
                }
                "delete" | "move_from" => {
                    assert!(!h.orig_boxes.is_empty());
                    assert!(h.mod_boxes.is_empty());
                }
                "insert" | "move_to" => {
                    assert!(h.orig_boxes.is_empty());
                    assert!(!h.mod_boxes.is_empty());
                }
                other => panic!("unexpected op {other}"),
            }
        }
    }

    #[test]
    fn move_detection_pairs_fuzzy_clause_above_85_percent_and_groups_rendered_blocks() {
        let orig = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![
                IrBlock {
                    id: 0,
                    kind: BlockKind::Heading,
                    level: Some(1),
                    cells: None,
                    tokens: make_tokens_for_text(
                        "ARTICLE ONE",
                        1,
                        Some(&BoxRect { page: 1, x: 72.0, y: 80.0, w: 120.0, h: 14.0 }),
                        14.0,
                        true,
                        false,
                        TokenSource::NativePdf,
                        1.0,
                    ),
                    page: 1,
                    align: TextAlign::Center,
                    indent_left_pt: 0.0,
                    first_line_indent_pt: 0.0,
                    space_before_pt: 0.0,
                    space_after_pt: 12.0,
                    line_height_pt: 16.0,
                    font_size_pt: Some(14.0),
                },
                para_block(
                    1,
                    1,
                    "The Buyer shall promptly deliver all required closing certificates at the closing date.",
                ),
                para_block(2, 1, "Deleted middle paragraph removed in full."),
                para_block(
                    3,
                    1,
                    "General governing law, exclusive venue, severability, and entire agreement provisions remain completely untouched in this section of the contract.",
                ),
            ],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 0,
            typography: None,
        };
        let modified = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![
                IrBlock {
                    id: 0,
                    kind: BlockKind::Heading,
                    level: Some(1),
                    cells: None,
                    tokens: make_tokens_for_text(
                        "Article One",
                        1,
                        Some(&BoxRect { page: 1, x: 72.0, y: 80.0, w: 120.0, h: 14.0 }),
                        14.0,
                        true,
                        false,
                        TokenSource::NativePdf,
                        1.0,
                    ),
                    page: 1,
                    align: TextAlign::Center,
                    indent_left_pt: 0.0,
                    first_line_indent_pt: 0.0,
                    space_before_pt: 0.0,
                    space_after_pt: 12.0,
                    line_height_pt: 16.0,
                    font_size_pt: Some(14.0),
                },
                para_block(
                    1,
                    1,
                    "General governing law, exclusive venue, severability, and entire agreement provisions remain completely untouched in this section of the contract.",
                ),
                para_block(
                    2,
                    1,
                    "The Buyer shall promptly deliver all necessary closing certificates at the closing date.",
                ),
            ],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 0,
            typography: None,
        };

        let out = compare_canonical_docs(&orig, &modified);
        // 13/14 = 92.8% >= 85% similarity across "required"->"necessary" inside moved clause
        assert_eq!(out.counts.moves, 1);
        // Only "Deleted middle paragraph removed in full ." (7 tokens) remains deleted
        assert_eq!(out.counts.deletions, 7);
        assert_eq!(out.counts.insertions, 0);
        assert_eq!(out.body_blocks[0].kind, "Heading");
        assert_eq!(out.body_blocks[0].align, TextAlign::Center);
        assert_eq!(out.body_blocks[0].font_size_pt, Some(14.0));
        assert_eq!(out.body_blocks[0].stream, "body");
        assert!(out
            .body_blocks
            .iter()
            .any(|b| b.hunks.iter().any(|h| h.op == "delete")));
    }

    #[test]
    fn page_map_handles_empty_and_docx_and_deleted_pages_without_panicking() {
        let empty = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 0,
            body_blocks: Vec::new(),
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 0,
            typography: None,
        };
        assert!(build_page_map(&empty, &empty).is_empty());

        let docx = CanonicalDoc {
            source_kind: DocKind::Docx,
            page_count: 1,
            body_blocks: vec![para_block(0, 1, "Contract clause one.")],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 4,
            typography: None,
        };
        let pdf_2p = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 2,
            body_blocks: vec![
                para_block(0, 1, "Contract clause one."),
                para_block(1, 2, "Second PDF page content."),
            ],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 8,
            typography: None,
        };
        let pm = build_page_map(&docx, &pdf_2p);
        assert_eq!(pm.len(), 2);
        assert_eq!(pm[0].kind, "matched");
        assert_eq!(pm[1].kind, "inserted_page");

        let pdf_1p = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![para_block(0, 1, "Contract clause one.")],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 4,
            typography: None,
        };
        let pm_del = build_page_map(&pdf_2p, &pdf_1p);
        assert_eq!(pm_del.len(), 2);
        assert_eq!(pm_del[0].kind, "matched");
        assert_eq!(pm_del[1].kind, "deleted_page");
    }

    #[test]
    fn currency_and_punctuation_diffs_are_never_ignored() {
        let orig = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![para_block(0, 1, "Pay $30,000 today.")],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 0,
            typography: None,
        };
        let modified = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![para_block(0, 1, "Pay £30,000 today,")],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 0,
            typography: None,
        };
        let out = compare_canonical_docs(&orig, &modified);
        assert_eq!(out.counts.deletions, 2); // "$" and "."
        assert_eq!(out.counts.insertions, 2); // "£" and ","
    }

    #[test]
    fn hunk_runs_preserve_inline_bold_and_concatenate_exactly_to_hunk_text() {
        let mut toks = make_tokens_for_text_with_font(
            "this \"",
            1,
            None,
            11.0,
            false,
            false,
            Some("Arial"),
            TokenSource::NativePdf,
            1.0,
        );
        toks.extend(make_tokens_for_text_with_font(
            "End User",
            1,
            None,
            11.0,
            true,
            false,
            Some("Arial"),
            TokenSource::NativePdf,
            1.0,
        ));
        toks.extend(make_tokens_for_text_with_font(
            "\" means any party.",
            1,
            None,
            11.0,
            false,
            false,
            Some("Arial"),
            TokenSource::NativePdf,
            1.0,
        ));
        let block = IrBlock {
            id: 0,
            kind: BlockKind::Paragraph,
            level: None,
            cells: None,
            tokens: toks,
            page: 1,
            align: TextAlign::Left,
            indent_left_pt: 36.0,
            first_line_indent_pt: 0.0,
            space_before_pt: 0.0,
            space_after_pt: 11.0,
            line_height_pt: 13.0,
            font_size_pt: Some(11.0),
        };
        let doc = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![block],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 8,
            typography: Some(DocTypography {
                body_font_family: "Arial".to_string(),
                ..DocTypography::default()
            }),
        };
        let out = compare_canonical_docs(&doc, &doc);
        assert_eq!(out.typography.as_ref().unwrap().body_font_family, "Arial");
        let hunk = &out.body_blocks[0].hunks[0];
        let joined: String = hunk.runs.iter().map(|r| r.text.as_str()).collect();
        assert_eq!(joined, hunk.text);
        assert!(hunk.runs.iter().any(|r| r.bold && r.text.contains("End User")));
        assert!(hunk.runs.iter().any(|r| !r.bold && r.text.contains("means")));
    }

    #[test]
    fn table_row_preserves_multi_column_cells_and_deletions_in_rendered_block() {
        let make_row = |col2: &str| IrBlock {
            id: 0,
            kind: BlockKind::TableRow,
            level: None,
            cells: Some(vec![
                make_tokens_for_text("Term", 1, None, 11.0, true, false, TokenSource::NativePdf, 1.0),
                make_tokens_for_text(col2, 1, None, 11.0, false, false, TokenSource::NativePdf, 1.0),
            ]),
            tokens: make_tokens_for_text(&format!("Term {col2}"), 1, None, 11.0, false, false, TokenSource::NativePdf, 1.0),
            page: 1,
            align: TextAlign::Left,
            indent_left_pt: 0.0,
            first_line_indent_pt: 0.0,
            space_before_pt: 0.0,
            space_after_pt: 6.0,
            line_height_pt: 14.0,
            font_size_pt: Some(11.0),
        };
        let orig = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![make_row("Thirty days.")],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 4,
            typography: None,
        };
        let modified = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![make_row("Fifteen days.")],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 4,
            typography: None,
        };
        let out = compare_canonical_docs(&orig, &modified);
        let row = &out.body_blocks[0];
        let cells = row.cells.as_ref().expect("TableRow must keep multi-column cells");
        assert_eq!(cells.len(), 2);
        assert_eq!(cells[0][0].text, "Term");
        assert!(cells[1].iter().any(|h| h.op == "delete" && h.text == "Thirty"));
        assert!(cells[1].iter().any(|h| h.op == "insert" && h.text == "Fifteen"));
        let flat_from_cells: Vec<&DiffHunk> = cells.iter().flatten().collect();
        assert_eq!(flat_from_cells.len(), row.hunks.len());
    }

    #[test]
    fn inserted_quoted_definition_aligns_to_block_boundary_without_stray_quote() {
        let make_def = |txt: &str| IrBlock {
            id: 0,
            kind: BlockKind::Paragraph,
            level: None,
            cells: None,
            tokens: make_tokens_for_text(txt, 1, None, 11.0, false, false, TokenSource::NativePdf, 1.0),
            page: 1,
            align: TextAlign::Left,
            indent_left_pt: 36.0,
            first_line_indent_pt: 0.0,
            space_before_pt: 0.0,
            space_after_pt: 11.0,
            line_height_pt: 13.0,
            font_size_pt: Some(11.0),
        };
        let orig = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![
                make_def("\"End User\" means any customer."),
            ],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 8,
            typography: None,
        };
        let modified = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![
                make_def("\"Contract Year\" means twelve months."),
                make_def("\"End User\" means any customer."),
            ],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 16,
            typography: None,
        };
        let out = compare_canonical_docs(&orig, &modified);
        assert_eq!(out.body_blocks.len(), 2);
        assert_eq!(out.body_blocks[0].hunks.len(), 1);
        assert_eq!(out.body_blocks[0].hunks[0].op, "insert");
        assert!(out.body_blocks[0].hunks[0].text.starts_with("\"Contract Year\""));
        assert_eq!(out.body_blocks[1].hunks.len(), 1);
        assert_eq!(out.body_blocks[1].hunks[0].op, "equal");
        assert_eq!(out.body_blocks[1].hunks[0].text, "\"End User\" means any customer.");
    }

    #[test]
    fn quote_spacing_avoids_interior_spaces_in_runs_and_text() {
        let block = IrBlock {
            id: 0,
            kind: BlockKind::Paragraph,
            level: None,
            cells: None,
            tokens: make_tokens_for_text(
                "THIS MASTER SERVICES AGREEMENT (this \"Agreement\") and \"End User\" \"Fees\" apply.",
                1,
                None,
                11.0,
                false,
                false,
                TokenSource::NativePdf,
                1.0,
            ),
            page: 1,
            align: TextAlign::Left,
            indent_left_pt: 0.0,
            first_line_indent_pt: 0.0,
            space_before_pt: 0.0,
            space_after_pt: 11.0,
            line_height_pt: 13.0,
            font_size_pt: Some(11.0),
        };
        let doc = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 1,
            body_blocks: vec![block],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 20,
            typography: None,
        };
        let out = compare_canonical_docs(&doc, &doc);
        let text = &out.body_blocks[0].hunks[0].text;
        assert!(text.contains("(this \"Agreement\")"), "got: {text}");
        assert!(text.contains("\"End User\""), "got: {text}");
        assert!(text.contains("\"Fees\""), "got: {text}");
    }
}
