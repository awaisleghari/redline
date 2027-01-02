//! Table HTML emitter: colgroup, borders/shading, gridSpan/vMerge, header rows, cantSplit, exact heights, nested tables.

use crate::render_html::inline::RenderCtx;
use crate::render_html::numbering::NumberingState;
use crate::render_html::styles::{
    fmt_pt, is_hex6, parse_bool_on, parse_twips_pt, Borders, CellMargins, RunStyle,
};
use crate::xml_tree::XmlElement;

struct RawCell<'a> {
    tc: &'a XmlElement,
    col_start: usize,
    col_span: usize,
    v_merge: VMergeState,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum VMergeState {
    None,
    Restart,
    Continue,
}

fn collect_rows_rec<'a>(container: &'a XmlElement, out: &mut Vec<&'a XmlElement>) {
    for el in container.child_elements() {
        match el.local() {
            "tr" => out.push(el),
            "sdt" => {
                if let Some(sc) = el.first_child("sdtContent") {
                    collect_rows_rec(sc, out);
                }
            }
            "customXml" | "smartTag" | "ins" | "moveTo" => collect_rows_rec(el, out),
            _ => {}
        }
    }
}

fn collect_cells_rec<'a>(container: &'a XmlElement, out: &mut Vec<&'a XmlElement>) {
    for el in container.child_elements() {
        match el.local() {
            "tc" => out.push(el),
            "sdt" => {
                if let Some(sc) = el.first_child("sdtContent") {
                    collect_cells_rec(sc, out);
                }
            }
            "customXml" | "smartTag" | "ins" | "moveTo" => collect_cells_rec(el, out),
            _ => {}
        }
    }
}

fn tc_col_span(tc: &XmlElement) -> usize {
    tc.first_child("tcPr")
        .and_then(|tp| tp.first_child("gridSpan"))
        .and_then(|gs| gs.get_w_attr("val"))
        .and_then(|s| s.parse::<usize>().ok())
        .filter(|&n| n >= 1)
        .unwrap_or(1)
}

fn tc_vmerge(tc: &XmlElement) -> VMergeState {
    let Some(vm) = tc.first_child("tcPr").and_then(|tp| tp.first_child("vMerge")) else {
        return VMergeState::None;
    };
    match vm.get_w_attr("val") {
        Some("restart") => VMergeState::Restart,
        _ => VMergeState::Continue,
    }
}

pub fn emit_table(
    ctx: &mut RenderCtx<'_>,
    numbering: &mut NumberingState,
    tbl: &XmlElement,
    out: &mut String,
    emit_cell_content: fn(
        &mut RenderCtx<'_>,
        &mut NumberingState,
        &XmlElement,
        &[XmlElement],
        Option<&RunStyle>,
        &mut String,
    ),
) {
    let tbl_pr = tbl.first_child("tblPr");
    let tbl_style_id = tbl_pr
        .and_then(|tp| tp.first_child("tblStyle"))
        .and_then(|s| s.get_w_attr("val"));
    let tbl_style = ctx.styles.resolve_table_style(tbl_style_id);

    let mut borders = tbl_style.borders.clone();
    let mut cell_margins = tbl_style.cell_margins.clone();
    let mut tbl_ind_pt = tbl_style.tbl_ind_pt;
    let mut tbl_layout = tbl_style.tbl_layout.clone();
    let mut align = "left";
    let mut bidi = false;
    let mut tbl_width_pt: Option<f64> = None;
    let mut tbl_width_is_dxa = false;
    let mut tbl_look_first_row = false;

    if let Some(tp) = tbl_pr {
        if let Some(b) = tp.first_child("tblBorders") {
            borders.merge_from(b, &ctx.styles.theme);
        }
        if let Some(m) = tp.first_child("tblCellMar") {
            cell_margins.merge_from(m);
        }
        if let Some(ind) = tp.first_child("tblInd") {
            let ty = ind.get_w_attr("type").unwrap_or("dxa");
            if ty == "dxa" || ty.is_empty() {
                if let Some(pt) = ind.get_w_attr("w").and_then(parse_twips_pt) {
                    tbl_ind_pt = Some(pt);
                }
            }
        }
        if let Some(lay) = tp.first_child("tblLayout") {
            if let Some(ty) = lay.get_w_attr("type") {
                tbl_layout = Some(ty.to_string());
            }
        }
        if let Some(jc) = tp.first_child("jc").and_then(|x| x.get_w_attr("val")) {
            align = match jc {
                "center" => "center",
                "right" | "end" => "right",
                _ => "left",
            };
        }
        if tp.first_child("bidiVisual").is_some_and(parse_bool_on) {
            bidi = true;
        }
        if let Some(tw) = tp.first_child("tblW") {
            let ty = tw.get_w_attr("type").unwrap_or("dxa");
            if let Some(w_str) = tw.get_w_attr("w") {
                if ty == "dxa" {
                    tbl_width_is_dxa = true;
                    tbl_width_pt = parse_twips_pt(w_str).filter(|&v| v > 0.0);
                } else if ty == "pct" {
                    if let Ok(pct) = w_str.trim().parse::<f64>() {
                        if pct > 0.0 {
                            tbl_width_pt = Some((pct / 5000.0) * ctx.content_width_pt);
                        }
                    }
                }
            }
        }
        if let Some(look) = tp.first_child("tblLook") {
            if look.get_w_attr("firstRow").is_some_and(|v| v == "1" || v == "true") {
                tbl_look_first_row = true;
            } else if let Some(hex) = look.get_w_attr("val") {
                if let Ok(bits) = u32::from_str_radix(hex, 16) {
                    tbl_look_first_row = (bits & 0x0020) != 0;
                }
            }
        }
    }

    let mut grid_cols_pt: Vec<f64> = tbl
        .first_child("tblGrid")
        .map(|g| {
            g.child_elements()
                .filter(|c| c.local() == "gridCol")
                .filter_map(|c| c.get_w_attr("w").and_then(parse_twips_pt))
                .collect()
        })
        .unwrap_or_default();

    let mut raw_rows = Vec::new();
    collect_rows_rec(tbl, &mut raw_rows);
    if raw_rows.is_empty() {
        return;
    }

    let mut parsed_rows: Vec<Vec<RawCell<'_>>> = Vec::with_capacity(raw_rows.len());
    let mut row_grid_edges: Vec<(usize, usize)> = Vec::with_capacity(raw_rows.len());
    let mut max_cols = grid_cols_pt.len();
    for tr in &raw_rows {
        let tr_pr = tr.first_child("trPr");
        let grid_before = tr_pr
            .and_then(|tp| tp.first_child("gridBefore"))
            .and_then(|x| x.get_w_attr("val"))
            .and_then(|s| s.parse::<usize>().ok())
            .unwrap_or(0);
        let grid_after = tr_pr
            .and_then(|tp| tp.first_child("gridAfter"))
            .and_then(|x| x.get_w_attr("val"))
            .and_then(|s| s.parse::<usize>().ok())
            .unwrap_or(0);
        let mut tcs = Vec::new();
        collect_cells_rec(tr, &mut tcs);
        let mut col = grid_before;
        let mut row_cells = Vec::with_capacity(tcs.len());
        for tc in tcs {
            let span = tc_col_span(tc);
            let vm = tc_vmerge(tc);
            row_cells.push(RawCell {
                tc,
                col_start: col,
                col_span: span,
                v_merge: vm,
            });
            col += span;
        }
        let total_cols = col + grid_after;
        if total_cols > max_cols {
            max_cols = total_cols;
        }
        row_grid_edges.push((grid_before, grid_after));
        parsed_rows.push(row_cells);
    }

    if grid_cols_pt.is_empty() && max_cols > 0 {
        let total = tbl_width_pt.unwrap_or(ctx.content_width_pt).max(60.0);
        grid_cols_pt = vec![total / (max_cols as f64); max_cols];
    }

    // Two-pass rowspan calculation for vMerge="restart" followed by empty vMerge="continue".
    // Only cells explicitly covered by a restart rowspan are marked covered; uncovered
    // continue cells (broken by text or mismatched gridSpan) are emitted as normal cells.
    let mut rowspans: Vec<Vec<usize>> = parsed_rows
        .iter()
        .map(|r| vec![1; r.len()])
        .collect();
    let mut covered: Vec<Vec<bool>> = parsed_rows
        .iter()
        .map(|r| vec![false; r.len()])
        .collect();
    for ri in 0..parsed_rows.len() {
        for ci in 0..parsed_rows[ri].len() {
            if parsed_rows[ri][ci].v_merge == VMergeState::Restart && !covered[ri][ci] {
                let target_col = parsed_rows[ri][ci].col_start;
                let target_span = parsed_rows[ri][ci].col_span;
                let mut span = 1usize;
                for (r2, row_cells) in parsed_rows.iter().enumerate().skip(ri + 1) {
                    let cont = row_cells.iter().enumerate().find(|(c2, c)| {
                        !covered[r2][*c2]
                            && c.col_start == target_col
                            && c.col_span == target_span
                            && c.v_merge == VMergeState::Continue
                    });
                    if let Some((c2, cell)) = cont {
                        if !cell.tc.word_text().trim().is_empty() {
                            break;
                        }
                        covered[r2][c2] = true;
                        span += 1;
                    } else {
                        break;
                    }
                }
                rowspans[ri][ci] = span;
            }
        }
    }

    let tbl_width_pct = tbl_pr
        .and_then(|tp| tp.first_child("tblW"))
        .is_some_and(|tw| tw.get_w_attr("type") == Some("pct"));
    let sum_cols: f64 = grid_cols_pt.iter().sum();
    let is_fixed_width = tbl_layout.as_deref() == Some("fixed")
        || (tbl_width_is_dxa && tbl_width_pt.is_some_and(|w| w > ctx.content_width_pt + 2.0))
        || (sum_cols > ctx.content_width_pt + 2.0
            && !tbl_width_pct
            && tbl_layout.as_deref() != Some("autofit"));

    let mut tbl_decls = vec![
        "border-collapse: collapse".to_string(),
        "table-layout: fixed".to_string(),
        "box-sizing: border-box".to_string(),
    ];
    let eff_width = if is_fixed_width {
        let w = sum_cols.max(tbl_width_pt.unwrap_or(0.0));
        if w > 0.0 {
            Some(w)
        } else {
            tbl_width_pt
        }
    } else {
        tbl_width_pt.or(if sum_cols > 0.0 { Some(sum_cols) } else { None })
    };
    if let Some(tw) = eff_width {
        tbl_decls.push(format!("width: {}pt", fmt_pt(tw)));
    }
    if align == "left" {
        if let Some(ind) = tbl_ind_pt {
            if ind.abs() > 0.05 {
                tbl_decls.push(format!("margin-left: {}pt", fmt_pt(ind)));
            }
        }
    }
    let tbl_cls = ctx.css.class_for("table", "t", tbl_decls.join("; "));

    out.push_str(r#"<div align=""#);
    out.push_str(align);
    out.push_str(r#""><table dir=""#);
    out.push_str(if bidi { "rtl" } else { "ltr" });
    out.push('"');
    if is_fixed_width {
        out.push_str(r#" data-docx-fixed-width="true""#);
    }
    out.push_str(r#" class=""#);
    out.push_str(&tbl_cls);
    out.push_str(r#"">"#);

    if !grid_cols_pt.is_empty() {
        out.push_str("<colgroup>");
        for w in &grid_cols_pt {
            out.push_str(&format!(r#"<col style="width: {}pt;" />"#, fmt_pt(*w)));
        }
        out.push_str("</colgroup>");
    }

    let pad_top = cell_margins.top.unwrap_or(1.0);
    let pad_right = cell_margins.right.unwrap_or(5.4);
    let pad_bottom = cell_margins.bottom.unwrap_or(1.0);
    let pad_left = cell_margins.left.unwrap_or(5.4);

    let last_row_idx = parsed_rows.len().saturating_sub(1);
    for (ri, tr) in raw_rows.iter().enumerate() {
        let tr_pr = tr.first_child("trPr");
        let is_header = tr_pr
            .and_then(|tp| tp.first_child("tblHeader"))
            .is_some_and(parse_bool_on);
        let cant_split = tr_pr
            .and_then(|tp| tp.first_child("cantSplit"))
            .is_some_and(parse_bool_on);
        let tr_height = tr_pr.and_then(|tp| tp.first_child("trHeight")).and_then(|th| {
            let pt = th.get_w_attr("val").and_then(parse_twips_pt)?;
            let rule = th.get_w_attr("hRule").unwrap_or("atLeast");
            Some((pt, rule))
        });

        out.push_str("<tr");
        if is_header {
            out.push_str(r#" data-docx-header-row="true""#);
        }
        if cant_split {
            out.push_str(r#" data-docx-cant-split="true""#);
        }
        if let Some((pt, rule)) = tr_height {
            if rule == "exact" {
                out.push_str(r#" data-docx-row-height-rule="exact""#);
                out.push_str(&format!(r#" style="height: {}pt;""#, fmt_pt(pt)));
            } else if pt > 0.0 {
                out.push_str(r#" data-docx-row-height-rule="atLeast""#);
                out.push_str(&format!(r#" style="height: {}pt;""#, fmt_pt(pt)));
            }
        }
        out.push('>');

        let use_first_row_style = tbl_look_first_row && ri == 0;
        let cell_rstyle = if !tbl_style.rpr_chain.is_empty()
            || (use_first_row_style && tbl_style.first_row_rpr.is_some())
        {
            let mut rs = RunStyle::default();
            for rpr in &tbl_style.rpr_chain {
                rs.apply_rpr(rpr, &ctx.styles.theme);
            }
            if use_first_row_style {
                if let Some(rpr) = &tbl_style.first_row_rpr {
                    rs.apply_rpr(rpr, &ctx.styles.theme);
                }
            }
            Some(rs)
        } else {
            None
        };

        let (grid_before, grid_after) = row_grid_edges[ri];
        if grid_before > 0 {
            out.push_str(&format!(r#"<td colspan="{grid_before}"></td>"#));
        }

        let row_cells = &parsed_rows[ri];
        for (ci, cell) in row_cells.iter().enumerate() {
            if covered[ri][ci] {
                continue;
            }
            let tc_pr = cell.tc.first_child("tcPr");
            let mut cb = Borders::default();
            if ri == 0 {
                cb.top = borders.top.clone();
            } else {
                cb.top = borders.inside_h.clone();
            }
            if ri == last_row_idx || (ri + rowspans[ri][ci] - 1 == last_row_idx) {
                cb.bottom = borders.bottom.clone();
            } else {
                cb.bottom = borders.inside_h.clone();
            }
            if cell.col_start == 0 {
                cb.left = borders.left.clone();
            } else {
                cb.left = borders.inside_v.clone();
            }
            if cell.col_start + cell.col_span >= max_cols {
                cb.right = borders.right.clone();
            } else {
                cb.right = borders.inside_v.clone();
            }
            if use_first_row_style && tbl_style.first_row_borders.bottom.is_some() {
                cb.bottom = tbl_style.first_row_borders.bottom.clone();
            }

            let mut bg = if use_first_row_style {
                tbl_style.first_row_bg.clone().or_else(|| tbl_style.bg_color.clone())
            } else {
                tbl_style.bg_color.clone()
            };
            let mut valign = "top";
            let mut cm = CellMargins {
                top: Some(pad_top),
                right: Some(pad_right),
                bottom: Some(pad_bottom),
                left: Some(pad_left),
            };
            if let Some(tp) = tc_pr {
                if let Some(tb) = tp.first_child("tcBorders") {
                    cb.merge_from(tb, &ctx.styles.theme);
                }
                if let Some(tm) = tp.first_child("tcMar") {
                    cm.merge_from(tm);
                }
                if let Some(shd) = tp.first_child("shd") {
                    if let Some(fill) = shd.get_w_attr("fill") {
                        if fill.eq_ignore_ascii_case("auto") || fill.eq_ignore_ascii_case("none") {
                            bg = None;
                        } else if is_hex6(fill) {
                            bg = Some(fill.to_ascii_uppercase());
                        }
                    } else if let Some(tc_col) = shd.get_w_attr("themeFill") {
                        if let Some(hex) = ctx.styles.theme.resolve_color(tc_col) {
                            bg = Some(hex);
                        }
                    }
                }
                if let Some(va) = tp.first_child("vAlign").and_then(|x| x.get_w_attr("val")) {
                    valign = match va {
                        "center" => "middle",
                        "bottom" => "bottom",
                        _ => "top",
                    };
                }
            }

            let mut cd = vec![
                "box-sizing: border-box".to_string(),
                format!("vertical-align: {valign}"),
                format!(
                    "padding: {}pt {}pt {}pt {}pt",
                    fmt_pt(cm.top.unwrap_or(1.0)),
                    fmt_pt(cm.right.unwrap_or(5.4)),
                    fmt_pt(cm.bottom.unwrap_or(1.0)),
                    fmt_pt(cm.left.unwrap_or(5.4))
                ),
            ];
            if let Some(b) = &cb.top {
                cd.push(format!("border-top: {}", b.to_css()));
            }
            if let Some(b) = &cb.right {
                cd.push(format!("border-right: {}", b.to_css()));
            }
            if let Some(b) = &cb.bottom {
                cd.push(format!("border-bottom: {}", b.to_css()));
            }
            if let Some(b) = &cb.left {
                cd.push(format!("border-left: {}", b.to_css()));
            }
            if let Some(fill) = &bg {
                cd.push(format!("background-color: #{fill}"));
            }
            let td_cls = ctx.css.class_for("td", "c", cd.join("; "));
            out.push_str("<td");
            if cell.col_span > 1 {
                out.push_str(&format!(r#" colspan="{}""#, cell.col_span));
            }
            if rowspans[ri][ci] > 1 {
                out.push_str(&format!(r#" rowspan="{}""#, rowspans[ri][ci]));
            }
            out.push_str(r#" class=""#);
            out.push_str(&td_cls);
            out.push_str(r#"">"#);
            let saved_cw = ctx.content_width_pt;
            let saved_bg = ctx.cell_bg_color.clone();
            ctx.cell_bg_color = bg.clone();
            let cell_outer_w: f64 = (cell.col_start..cell.col_start + cell.col_span)
                .filter_map(|k| grid_cols_pt.get(k).copied())
                .sum();
            if cell_outer_w > 0.0 {
                let h_pad = cm.left.unwrap_or(5.4) + cm.right.unwrap_or(5.4);
                ctx.content_width_pt = (cell_outer_w - h_pad).max(36.0);
            }
            emit_cell_content(ctx, numbering, cell.tc, &tbl_style.ppr_chain, cell_rstyle.as_ref(), out);
            ctx.content_width_pt = saved_cw;
            ctx.cell_bg_color = saved_bg;
            out.push_str("</td>");
        }
        if grid_after > 0 {
            out.push_str(&format!(r#"<td colspan="{grid_after}"></td>"#));
        }
        out.push_str("</tr>");
    }
    out.push_str("</table></div>");
}
