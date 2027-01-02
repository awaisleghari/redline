//! Native Rust DOCX -> HTML renderer compatible with `docxodus`'s JS `PaginationEngine`
//! and Redline's `src/app/redline-view.ts` sanitizer and stop-numbering contract.

mod base64;
mod inline;
mod numbering;
mod styles;
mod table;

use crate::package::{resolve_target, DocxPackage};
use crate::render_html::inline::{
    approx_text_width_pt, emit_math, emit_para_inlines, emit_styled_span_with_bg,
    format_note_marker_html, is_para_fully_vanished, BreakBefore, NoteDisplayMaps, NoteLabel,
    RenderCtx, TabLayout,
};
use crate::render_html::numbering::{format_num, NumberingState};
use crate::render_html::styles::{
    esc_attr, esc_html, fmt_pt, parse_bool_on, parse_twips_pt, sanitize_class_token, CssRegistry,
    RenderStyles, RunStyle,
};
use crate::render_html::table::emit_table;
use crate::xml_tree::XmlElement;
use std::collections::BTreeMap;

#[derive(Debug, Clone, Default)]
struct NotePr {
    num_fmt: Option<String>,
    num_start: Option<i64>,
    num_restart: Option<String>,
}

impl NotePr {
    fn from_xml(el: &XmlElement) -> Self {
        Self {
            num_fmt: el
                .first_child("numFmt")
                .and_then(|n| n.get_w_attr("val"))
                .filter(|s| !s.is_empty())
                .map(String::from),
            num_start: el
                .first_child("numStart")
                .and_then(|n| n.get_w_attr("val"))
                .and_then(|s| s.parse::<i64>().ok()),
            num_restart: el
                .first_child("numRestart")
                .and_then(|n| n.get_w_attr("val"))
                .filter(|s| !s.is_empty())
                .map(String::from),
        }
    }

    fn resolve<'a>(&'a self, fallback: &'a NotePr, default_fmt: &'a str) -> (&'a str, i64, &'a str) {
        let fmt = self
            .num_fmt
            .as_deref()
            .or(fallback.num_fmt.as_deref())
            .unwrap_or(default_fmt);
        let start = self.num_start.or(fallback.num_start).unwrap_or(1);
        let restart = self
            .num_restart
            .as_deref()
            .or(fallback.num_restart.as_deref())
            .unwrap_or("continuous");
        (fmt, start, restart)
    }
}

#[derive(Debug, Clone)]
struct SectionGeom {
    page_width_pt: f64,
    page_height_pt: f64,
    margin_top_pt: f64,
    margin_right_pt: f64,
    margin_bottom_pt: f64,
    margin_left_pt: f64,
    header_dist_pt: f64,
    footer_dist_pt: f64,
    section_type: Option<String>,
    page_num_start: Option<i64>,
    page_num_fmt: Option<String>,
    cols: Option<usize>,
    col_gap_pt: Option<f64>,
    title_pg: bool,
    fn_pr: NotePr,
    en_pr: NotePr,
    header_refs: BTreeMap<String, String>,
    footer_refs: BTreeMap<String, String>,
}

impl Default for SectionGeom {
    fn default() -> Self {
        Self {
            page_width_pt: 612.0,
            page_height_pt: 792.0,
            margin_top_pt: 72.0,
            margin_right_pt: 72.0,
            margin_bottom_pt: 72.0,
            margin_left_pt: 72.0,
            header_dist_pt: 36.0,
            footer_dist_pt: 36.0,
            section_type: None,
            page_num_start: None,
            page_num_fmt: None,
            cols: None,
            col_gap_pt: None,
            title_pg: false,
            fn_pr: NotePr::default(),
            en_pr: NotePr::default(),
            header_refs: BTreeMap::new(),
            footer_refs: BTreeMap::new(),
        }
    }
}

impl SectionGeom {
    fn content_width_pt(&self) -> f64 {
        (self.page_width_pt - self.margin_left_pt - self.margin_right_pt).max(12.0)
    }

    fn content_height_pt(&self) -> f64 {
        (self.page_height_pt - self.margin_top_pt - self.margin_bottom_pt).max(12.0)
    }

    fn from_sect_pr(sect: &XmlElement) -> Self {
        let mut g = Self::default();
        if let Some(pg_sz) = sect.first_child("pgSz") {
            let mut w = pg_sz.get_w_attr("w").and_then(parse_twips_pt).unwrap_or(612.0);
            let mut h = pg_sz.get_w_attr("h").and_then(parse_twips_pt).unwrap_or(792.0);
            if pg_sz.get_w_attr("orient") == Some("landscape") && w < h {
                std::mem::swap(&mut w, &mut h);
            }
            if w > 0.0 {
                g.page_width_pt = w;
            }
            if h > 0.0 {
                g.page_height_pt = h;
            }
        }
        if let Some(pg_mar) = sect.first_child("pgMar") {
            if let Some(v) = pg_mar.get_w_attr("top").and_then(parse_twips_pt) {
                g.margin_top_pt = v.abs();
            }
            if let Some(v) = pg_mar.get_w_attr("right").and_then(parse_twips_pt) {
                g.margin_right_pt = v.abs();
            }
            if let Some(v) = pg_mar.get_w_attr("bottom").and_then(parse_twips_pt) {
                g.margin_bottom_pt = v.abs();
            }
            if let Some(v) = pg_mar.get_w_attr("left").and_then(parse_twips_pt) {
                g.margin_left_pt = v.abs();
            }
            if let Some(v) = pg_mar.get_w_attr("header").and_then(parse_twips_pt) {
                g.header_dist_pt = v.abs();
            }
            if let Some(v) = pg_mar.get_w_attr("footer").and_then(parse_twips_pt) {
                g.footer_dist_pt = v.abs();
            }
        }
        if let Some(ty) = sect.first_child("type").and_then(|x| x.get_w_attr("val")) {
            g.section_type = Some(ty.to_string());
        }
        if let Some(pn) = sect.first_child("pgNumType") {
            g.page_num_start = pn.get_w_attr("start").and_then(|s| s.parse::<i64>().ok());
            g.page_num_fmt = pn.get_w_attr("fmt").map(String::from);
        }
        if let Some(cols) = sect.first_child("cols") {
            if let Some(n) = cols
                .get_w_attr("num")
                .and_then(|s| s.parse::<usize>().ok())
                .filter(|&n| n > 1)
            {
                g.cols = Some(n);
                g.col_gap_pt = cols
                    .get_w_attr("space")
                    .and_then(parse_twips_pt)
                    .or(Some(36.0));
            }
        }
        g.title_pg = sect.first_child("titlePg").is_some_and(parse_bool_on);
        if let Some(fp) = sect.first_child("footnotePr") {
            g.fn_pr = NotePr::from_xml(fp);
        }
        if let Some(ep) = sect.first_child("endnotePr") {
            g.en_pr = NotePr::from_xml(ep);
        }
        for c in sect.child_elements() {
            if c.local() == "headerReference" || c.local() == "footerReference" {
                let ty = c.get_w_attr("type").unwrap_or("default").to_string();
                let rid = c
                    .get_attr("r:id")
                    .or_else(|| c.get_attr("id"))
                    .or_else(|| {
                        c.attrs
                            .iter()
                            .find(|(k, _)| k.ends_with(":id"))
                            .map(|(_, v)| v.as_str())
                    });
                if let Some(id) = rid {
                    if c.local() == "headerReference" {
                        g.header_refs.insert(ty, id.to_string());
                    } else {
                        g.footer_refs.insert(ty, id.to_string());
                    }
                }
            }
        }
        g
    }
}

struct BodySection<'a> {
    blocks: Vec<&'a XmlElement>,
    geom: SectionGeom,
}

fn main_document_part(pkg: &DocxPackage) -> Result<String, String> {
    if let Some(rel) = pkg
        .relationships_of_type("", "officeDocument")
        .into_iter()
        .next()
    {
        let target = resolve_target("", &rel.target);
        if let Some(name) = pkg.resolve_name(&target) {
            return Ok(name);
        }
    }
    pkg.resolve_name("word/document.xml")
        .ok_or_else(|| "missing word/document.xml".to_string())
}

struct DocSettings {
    compat: String,
    even_odd: bool,
    fn_pr: NotePr,
    en_pr: NotePr,
    default_tab_stop_pt: f64,
}

fn read_settings(pkg: &DocxPackage, main_part: &str) -> DocSettings {
    let mut s = DocSettings {
        compat: "15".to_string(),
        even_odd: false,
        fn_pr: NotePr::default(),
        en_pr: NotePr::default(),
        default_tab_stop_pt: 36.0,
    };
    let Some(rel) = pkg
        .relationships_of_type(main_part, "settings")
        .into_iter()
        .next()
    else {
        return s;
    };
    let path = resolve_target(main_part, &rel.target);
    let Ok(doc) = pkg.parse_xml(&path) else {
        return s;
    };
    if doc.root.first_child("evenAndOddHeaders").is_some_and(parse_bool_on) {
        s.even_odd = true;
    }
    if let Some(pt) = doc
        .root
        .first_child("defaultTabStop")
        .and_then(|n| n.get_w_attr("val"))
        .and_then(parse_twips_pt)
    {
        if pt > 1.0 {
            s.default_tab_stop_pt = pt;
        }
    }
    if let Some(p) = doc.root.first_child("footnotePr") {
        s.fn_pr = NotePr::from_xml(p);
    }
    if let Some(p) = doc.root.first_child("endnotePr") {
        s.en_pr = NotePr::from_xml(p);
    }
    if let Some(cm) = doc.root.first_child("compat") {
        for cs in cm.child_elements() {
            if cs.local() == "compatSetting" && cs.get_w_attr("name") == Some("compatibilityMode") {
                if let Some(v) = cs.get_w_attr("val") {
                    s.compat = v.to_string();
                }
            }
        }
    }
    s
}

fn collect_body_blocks<'a>(el: &'a XmlElement, out: &mut Vec<&'a XmlElement>) {
    for c in el.child_elements() {
        match c.local() {
            "sdt" => {
                if let Some(sc) = c.first_child("sdtContent") {
                    collect_body_blocks(sc, out);
                }
            }
            "customXml" | "smartTag" | "ins" | "moveTo" => collect_body_blocks(c, out),
            "sectPr" => {}
            _ => out.push(c),
        }
    }
}

fn split_sections<'a>(body: &'a XmlElement) -> Vec<BodySection<'a>> {
    let mut all_blocks = Vec::new();
    collect_body_blocks(body, &mut all_blocks);
    let mut sections = Vec::new();
    let mut cur: Vec<&'a XmlElement> = Vec::new();
    for blk in all_blocks {
        let sect_opt = if blk.local() == "p" {
            blk.first_child("pPr").and_then(|ppr| ppr.first_child("sectPr"))
        } else {
            None
        };
        cur.push(blk);
        if let Some(sect) = sect_opt {
            sections.push(BodySection {
                blocks: std::mem::take(&mut cur),
                geom: SectionGeom::from_sect_pr(sect),
            });
        }
    }
    let final_geom = body
        .first_child("sectPr")
        .map(SectionGeom::from_sect_pr)
        .unwrap_or_default();
    if !cur.is_empty() || sections.is_empty() {
        sections.push(BodySection {
            blocks: cur,
            geom: final_geom,
        });
    } else if let Some(last) = sections.last_mut() {
        // Guard: body sectPr after a trailing empty section belongs to final section.
        let _ = last;
    }
    sections
}

fn is_special_note(el: &XmlElement) -> bool {
    let ty = el.get_w_attr("type").unwrap_or("");
    matches!(ty, "separator" | "continuationSeparator" | "continuationNotice")
}

struct ParaContext<'a> {
    table_ppr: &'a [XmlElement],
    table_rpr: Option<&'a RunStyle>,
    same_prev_style: bool,
    same_next_style: bool,
    is_section_mark: bool,
}

fn render_paragraph(
    ctx: &mut RenderCtx<'_>,
    numbering: &mut NumberingState,
    p: &XmlElement,
    pctx: ParaContext<'_>,
    out: &mut String,
) {
    let ppr = p.first_child("pPr");
    let (style_id, mut ps, mark_rs, (style_left_ov, style_first_ov)) =
        ctx.styles.resolve_para_base(ppr, pctx.table_ppr, pctx.table_rpr);
    let base_run = ctx.styles.resolve_para_base_run(style_id.as_deref(), pctx.table_rpr);

    // Check direct numPr first, then pStyle numPr.
    let direct_num_id = ppr
        .and_then(|x| x.first_child("numPr"))
        .and_then(|np| np.first_child("numId"))
        .and_then(|x| x.get_w_attr("val"));
    let direct_ilvl = ppr
        .and_then(|x| x.first_child("numPr"))
        .and_then(|np| np.first_child("ilvl"))
        .and_then(|x| x.get_w_attr("val"))
        .and_then(|s| s.parse::<i64>().ok());
    let is_direct_num = (direct_num_id.is_some() && direct_num_id != Some("0"))
        || (direct_ilvl.is_some()
            && direct_num_id.is_none()
            && style_id
                .as_deref()
                .and_then(|sid| ctx.styles.num_pr_for_style(sid).0)
                .is_some_and(|nid| nid != "0"));

    let (eff_num_id, eff_ilvl) = if let Some(nid) = direct_num_id {
        if nid == "0" {
            (None, None)
        } else {
            let il = direct_ilvl.or_else(|| {
                style_id
                    .as_deref()
                    .and_then(|sid| ctx.styles.num_pr_for_style(sid).1)
            });
            (Some(nid.to_string()), il)
        }
    } else if let Some(sid) = style_id.as_deref() {
        let (snid, silvl) = ctx.styles.num_pr_for_style(sid);
        if snid.as_deref() == Some("0") {
            (None, None)
        } else {
            (snid, direct_ilvl.or(silvl))
        }
    } else {
        (None, None)
    };

    // Word still advances list counters on vanished numbered paragraphs (and Checker mirrors this).
    let marker = numbering.next_marker(eff_num_id.as_deref(), eff_ilvl);

    if is_para_fully_vanished(ctx.styles, p, &base_run, &mark_rs) && !pctx.is_section_mark {
        return;
    }

    // Item 8 precedence:
    // - Direct numbering: style -> list level -> direct pPr
    // - Style-based numbering: style (if child/same style sets ind at >= numPr style, it wins) -> direct pPr
    if let Some(m) = &marker {
        if is_direct_num || !style_left_ov {
            if let Some(l) = m.indent_left_pt {
                ps.indent_left_pt = Some(l);
            }
        }
        if is_direct_num || !style_first_ov {
            if let Some(fl) = m.indent_first_pt.or_else(|| m.indent_hanging_pt.map(|h| -h)) {
                ps.indent_first_pt = Some(fl);
            }
        }
        for ts in &m.tab_stops {
            ps.tab_stops.retain(|s| (s.pos_pt - ts.pos_pt).abs() > 0.5);
            ps.tab_stops.push(ts.clone());
        }
        ps.tab_stops
            .sort_by(|a, b| a.pos_pt.partial_cmp(&b.pos_pt).unwrap_or(std::cmp::Ordering::Equal));
    }

    if let Some(dp) = ppr {
        ps.apply_ppr(dp, &ctx.styles.theme);
    }

    // Item 15: collapse inner vertical margins for adjacent same-style contextualSpacing paragraphs.
    if ps.contextual_spacing == Some(true) {
        if pctx.same_prev_style {
            ps.space_before_pt = Some(0.0);
        }
        if pctx.same_next_style {
            ps.space_after_pt = Some(0.0);
        }
    }

    let para_eff_bg: Option<String> = ps
        .bg_color
        .as_deref()
        .or(ctx.cell_bg_color.as_deref())
        .or(ctx.box_bg_color.as_deref())
        .map(String::from);

    let left_pt = ps.indent_left_pt.unwrap_or(0.0);
    let first_pt = ps.indent_first_pt.unwrap_or(0.0);
    let mut marker_html = String::new();
    let mut start_x_pt = left_pt + first_pt;

    if let Some(m) = &marker {
        let mut m_run = base_run.clone();
        if let Some(lvl_rpr) = &m.rpr {
            m_run.apply_rpr(lvl_rpr, &ctx.styles.theme);
        }
        // Paragraph-mark change colours/strike/underline apply to the automatic marker.
        if let Some(mr) = ppr.and_then(|x| x.first_child("rPr")) {
            m_run.apply_rpr(mr, &ctx.styles.theme);
        }
        let m_font_pt = m_run.font_size_pt.unwrap_or(10.0);
        let m_w_pt = approx_text_width_pt(&m.text, m_font_pt);
        let after_m_x = left_pt + first_pt + m_w_pt;
        let m_cls = ctx.css.class_for("span", "r", m_run.to_css_decls_with_bg(para_eff_bg.as_deref()));
        marker_html.push_str(r#"<span data-list-marker="true"><span data-list-marker="true" class=""#);
        marker_html.push_str(&m_cls);
        marker_html.push_str(r#"">"#);
        esc_html(&m.text, &mut marker_html);
        marker_html.push_str("</span>");
        match m.suff.as_str() {
            "space" => {
                marker_html.push_str(r#"<span data-list-marker="true"> </span>"#);
                start_x_pt = after_m_x + m_font_pt * 0.28;
            }
            "nothing" => {
                start_x_pt = after_m_x;
            }
            _ => {
                let target_x = if first_pt < -0.5 && after_m_x < left_pt - 0.5 {
                    left_pt
                } else if let Some(ts) = ps.tab_stops.iter().find(|s| s.pos_pt > after_m_x + 0.5) {
                    ts.pos_pt
                } else {
                    let def = ctx.default_tab_stop_pt.max(1.0);
                    let next_k = ((after_m_x / def) + 1e-6).floor() + 1.0;
                    next_k * def
                };
                let gap_pt = (target_x - after_m_x).max(3.0);
                let gap_in = gap_pt / 72.0;
                marker_html.push_str(&format!(
                    r#"<span data-list-marker="true" data-list-marker-tab="true" style="display: inline-block; height: 0; width: {}pt" data-docx-tab="left" data-docx-tab-pos="{}" data-docx-tab-width="{gap_in:.3}"></span>"#,
                    fmt_pt(gap_pt),
                    fmt_pt(target_x),
                ));
                start_x_pt = after_m_x + gap_pt;
            }
        }
        marker_html.push_str("</span>");
    }

    let tab_layout = TabLayout {
        stops: &ps.tab_stops,
        left_indent_pt: left_pt,
        first_indent_pt: first_pt,
        start_x_pt,
        content_width_pt: ctx.content_width_pt,
    };
    let segments = emit_para_inlines(ctx, p, &base_run, &tab_layout, para_eff_bg.as_deref());

    let mut para_strut_run = base_run.clone();
    if mark_rs.font_family.is_some() {
        para_strut_run.font_family = mark_rs.font_family.clone();
    }
    if mark_rs.cs_font_family.is_some() {
        para_strut_run.cs_font_family = mark_rs.cs_font_family.clone();
    }
    if mark_rs.rtl.is_some() {
        para_strut_run.rtl = mark_rs.rtl;
    }
    if mark_rs.font_size_pt.is_some() {
        para_strut_run.font_size_pt = mark_rs.font_size_pt;
    }
    let seg_count = segments.len();
    let last_seg = seg_count.saturating_sub(1);

    for (seg_idx, seg) in segments.into_iter().enumerate() {
        let has_marker = seg_idx == 0 && marker.is_some();
        let is_sec_seg = pctx.is_section_mark && seg_idx == last_seg;
        // Follow-up 17: a column break in a one-column section acts as a page break.
        let eff_break = if seg.break_before == BreakBefore::Column && !ctx.is_multi_column {
            BreakBefore::Page
        } else {
            seg.break_before
        };
        let is_col_break = eff_break == BreakBefore::Column;

        if seg_idx > 0 && eff_break == BreakBefore::Page {
            out.push_str(r#"<div class="page-break" data-page-break="true"></div>"#);
        }

        // Skip phantom empty paragraph created after a trailing hard page/column break.
        if seg_count > 1 && seg.html.is_empty() && seg.hoisted.is_empty() && seg.hoisted_before.is_empty() && !has_marker && !is_sec_seg && !is_col_break {
            continue;
        }

        for float_block in seg.hoisted_before {
            out.push_str(&float_block);
        }

        let seg_max_font = seg
            .max_run_font_pt
            .max(base_run.font_size_pt.unwrap_or(10.0));
        let p_cls = ctx.css.class_for(
            "",
            "p",
            ps.to_css_decls(&para_strut_run, marker.is_some(), seg_max_font, is_col_break),
        );

        let emit_p = !seg.html.is_empty() || has_marker || is_sec_seg || is_col_break || seg.hoisted.is_empty();
        if emit_p {
            let p_tag = if ctx.in_textbox_anchor { "span" } else { "p" };
            out.push_str(&format!(r#"<{p_tag} dir=""#));
            out.push_str(if ps.bidi == Some(true) { "rtl" } else { "ltr" });
            out.push('"');
            if ctx.in_textbox_anchor {
                out.push_str(r#" data-docx-textbox-paragraph="true" style="display: block;""#);
            }
            if let Some(scope) = &ctx.anchor_scope {
                ctx.next_anchor_id += 1;
                out.push_str(&format!(r#" data-source-anchor-id="p:{scope}:{}""#, ctx.next_anchor_id));
            }
            if is_sec_seg {
                out.push_str(r#" data-section-mark="true""#);
            }
            if seg_idx == 0 && ps.page_break_before == Some(true) {
                out.push_str(r#" data-page-break-before="true""#);
            }
            if is_col_break {
                out.push_str(r#" data-column-break-before="true""#);
            }
            if ps.keep_next == Some(true) {
                out.push_str(r#" data-keep-with-next="true""#);
            }
            if ps.keep_lines == Some(true) {
                out.push_str(r#" data-keep-lines="true""#);
            }
            if ps.widow_control == Some(false) {
                out.push_str(r#" data-widow-control="false""#);
            }
            if let Some(sid) = &style_id {
                out.push_str(r#" data-paragraph-style=""#);
                esc_attr(sid, out);
                out.push('"');
            }
            if !ps.tab_stops.is_empty() && seg.html.contains("data-docx-tab") {
                out.push_str(r#" data-docx-tabs=""#);
                for (ti, s) in ps.tab_stops.iter().enumerate() {
                    if ti > 0 {
                        out.push(',');
                    }
                    out.push_str(&format!("{}:", fmt_pt(s.pos_pt)));
                    esc_attr(&s.align, out);
                    out.push(':');
                    if let Some(ld) = &s.leader {
                        esc_attr(ld, out);
                    }
                }
                out.push('"');
                if first_pt < -0.5 {
                    out.push_str(r#" data-docx-hanging="1""#);
                }
            }
            out.push_str(r#" class=""#);
            if let Some(sid) = &style_id {
                out.push_str("docx-");
                out.push_str(&sanitize_class_token(sid));
                out.push(' ');
            }
            if ps.auto_line_spacing.is_some_and(|m| (m - 1.0).abs() > 0.01) {
                out.push_str("docx-auto-lh ");
            }
            out.push_str(&p_cls);
            out.push_str(r#"">"#);

            let mut injected_note_marker = false;
            if seg_idx == 0 {
                if !marker_html.is_empty() {
                    out.push_str(&marker_html);
                }
                if let Some((kind, label, emitted)) = ctx.active_note_marker.as_mut() {
                    if !*emitted {
                        out.push_str(&format_note_marker_html(kind, label, None));
                        *emitted = true;
                        injected_note_marker = true;
                    }
                }
            }

            if seg.html.is_empty() && !has_marker && !injected_note_marker && seg.hoisted.is_empty() {
                // Preserve line height of empty Word spacer paragraphs and carry paragraph-mark
                // change styling so empty inserted/deleted paragraphs don't split multi-paragraph stops.
                if mark_rs.is_hidden() {
                    out.push_str("&#xA0;");
                } else {
                    emit_styled_span_with_bg(ctx, None, &mark_rs, para_eff_bg.as_deref(), "\u{00A0}", out);
                }
            } else {
                out.push_str(&seg.html);
            }
            out.push_str(&format!("</{p_tag}>"));
        }

        for block in seg.hoisted {
            out.push_str(&block);
        }
    }
}

fn is_non_visual_block(el: &XmlElement) -> bool {
    matches!(
        el.local(),
        "bookmarkStart"
            | "bookmarkEnd"
            | "commentRangeStart"
            | "commentRangeEnd"
            | "proofErr"
            | "permStart"
            | "permEnd"
            | "sectPr"
            | "tcPr"
    )
}

fn render_block_list(
    ctx: &mut RenderCtx<'_>,
    numbering: &mut NumberingState,
    blocks: &[&XmlElement],
    table_ppr: &[XmlElement],
    table_rpr: Option<&RunStyle>,
    mark_last_section: bool,
    out: &mut String,
) {
    let vis_indices: Vec<usize> = blocks
        .iter()
        .enumerate()
        .filter(|(_, el)| !is_non_visual_block(el))
        .map(|(i, _)| i)
        .collect();
    let styles: Vec<Option<String>> = vis_indices
        .iter()
        .map(|&i| {
            let el = blocks[i];
            if el.local() == "p" {
                ctx.styles.effective_style_id(el.first_child("pPr"))
            } else {
                None
            }
        })
        .collect();
    let last_blk_idx = blocks.len().saturating_sub(1);
    for (vi, &bi) in vis_indices.iter().enumerate() {
        let el = blocks[bi];
        let cur_st = &styles[vi];
        let same_prev = cur_st.is_some() && vi > 0 && &styles[vi - 1] == cur_st;
        let same_next = cur_st.is_some() && vi + 1 < styles.len() && &styles[vi + 1] == cur_st;
        let is_sec_mark = mark_last_section && bi == last_blk_idx && el.local() == "p";
        render_block_with_numbering(
            ctx,
            numbering,
            el,
            ParaContext {
                table_ppr,
                table_rpr,
                same_prev_style: same_prev,
                same_next_style: same_next,
                is_section_mark: is_sec_mark,
            },
            out,
        );
    }
}

fn render_block_with_numbering(
    ctx: &mut RenderCtx<'_>,
    numbering: &mut NumberingState,
    el: &XmlElement,
    pctx: ParaContext<'_>,
    out: &mut String,
) {
    match el.local() {
        "p" => render_paragraph(ctx, numbering, el, pctx, out),
        "tbl" => emit_table(ctx, numbering, el, out, emit_cell_children),
        "sdt" => {
            if let Some(sc) = el.first_child("sdtContent") {
                let kids: Vec<&XmlElement> = sc.child_elements().collect();
                render_block_list(ctx, numbering, &kids, pctx.table_ppr, pctx.table_rpr, false, out);
            }
        }
        "customXml" | "smartTag" | "ins" | "moveTo" => {
            let kids: Vec<&XmlElement> = el.child_elements().collect();
            render_block_list(ctx, numbering, &kids, pctx.table_ppr, pctx.table_rpr, false, out);
        }
        "oMathPara" | "oMath" => {
            emit_math(el, true, out);
        }
        "bookmarkStart" | "bookmarkEnd" | "commentRangeStart" | "commentRangeEnd" | "proofErr"
        | "permStart" | "permEnd" | "sectPr" => {}
        _ => {
            // Never drop words silently for unknown block elements.
            let txt = el.word_text();
            if !txt.trim().is_empty() {
                out.push_str("<p>");
                esc_html(&txt, out);
                out.push_str("</p>");
            }
        }
    }
}

/// Callback adapter for nested blocks (e.g. text boxes) that shouldn't mutate body list counters.
fn render_isolated_block(ctx: &mut RenderCtx<'_>, el: &XmlElement, out: &mut String) {
    let mut local_num = ctx.numbering_template.clone_definitions();
    render_block_with_numbering(
        ctx,
        &mut local_num,
        el,
        ParaContext {
            table_ppr: &[],
            table_rpr: None,
            same_prev_style: false,
            same_next_style: false,
            is_section_mark: false,
        },
        out,
    );
}

fn emit_cell_children(
    ctx: &mut RenderCtx<'_>,
    numbering: &mut NumberingState,
    tc: &XmlElement,
    table_ppr: &[XmlElement],
    table_rpr: Option<&RunStyle>,
    out: &mut String,
) {
    let kids: Vec<&XmlElement> = tc.child_elements().filter(|ch| ch.local() != "tcPr").collect();
    render_block_list(ctx, numbering, &kids, table_ppr, table_rpr, false, out);
}

struct HfTarget<'a> {
    part_path: &'a str,
    content_width_pt: f64,
    content_height_pt: f64,
    page_width_pt: f64,
    page_height_pt: f64,
    margin_left_pt: f64,
    margin_right_pt: f64,
    margin_top_pt: f64,
    margin_bottom_pt: f64,
    header_dist_pt: f64,
    footer_dist_pt: f64,
    hf_kind: &'static str,
    notes: NoteDisplayMaps<'a>,
    default_tab_stop_pt: f64,
    section_idx: usize,
    hf_type: &'a str,
}

fn emit_hf_part(
    pkg: &DocxPackage,
    styles: &RenderStyles,
    numbering_template: &NumberingState,
    css: &mut CssRegistry,
    target: HfTarget<'_>,
    out: &mut String,
) {
    let Ok(doc) = pkg.parse_xml(target.part_path) else {
        return;
    };
    let mut numbering = numbering_template.clone_definitions();
    let mut ctx = RenderCtx::new(
        pkg,
        target.part_path,
        styles,
        numbering_template,
        css,
        target.notes,
        target.content_width_pt,
        render_isolated_block,
    );
    ctx.default_tab_stop_pt = target.default_tab_stop_pt;
    ctx.content_height_pt = target.content_height_pt;
    ctx.page_width_pt = target.page_width_pt;
    ctx.page_height_pt = target.page_height_pt;
    ctx.margin_left_pt = target.margin_left_pt;
    ctx.margin_right_pt = target.margin_right_pt;
    ctx.margin_top_pt = target.margin_top_pt;
    ctx.margin_bottom_pt = target.margin_bottom_pt;
    ctx.header_dist_pt = target.header_dist_pt;
    ctx.footer_dist_pt = target.footer_dist_pt;
    ctx.in_hf = true;
    ctx.hf_kind = Some(target.hf_kind);
    out.push_str(&format!(
        r#"<div data-section="{}" data-hf-type="{}">"#,
        target.section_idx, target.hf_type
    ));
    let mut blocks = Vec::new();
    collect_body_blocks(&doc.root, &mut blocks);
    render_block_list(&mut ctx, &mut numbering, &blocks, &[], None, false, out);
    out.push_str("</div>");
}

fn collect_note_refs(el: &XmlElement, tag: &str, out: &mut Vec<(String, bool)>) {
    if el.local() == "AlternateContent" {
        if let Some(choice) = el.first_child("Choice") {
            collect_note_refs(choice, tag, out);
        } else if let Some(fallback) = el.first_child("Fallback") {
            collect_note_refs(fallback, tag, out);
        }
        return;
    }
    for c in el.child_elements() {
        if c.local() == tag {
            if let Some(id) = c.get_w_attr("id") {
                let custom = c
                    .get_w_attr("customMarkFollows")
                    .is_some_and(|v| !matches!(v.to_ascii_lowercase().as_str(), "0" | "false" | "off"));
                if !out.iter().any(|(x, _)| x == id) {
                    out.push((id.to_string(), custom));
                }
            }
        }
        collect_note_refs(c, tag, out);
    }
}

fn emit_section_open(geom: &SectionGeom, idx: usize, doc_fn_pr: &NotePr, doc_en_pr: &NotePr, out: &mut String) {
    out.push_str(&format!(
        r#"<div data-section-index="{idx}" data-page-width="{}" data-page-height="{}" data-content-width="{}" data-content-height="{}" data-margin-top="{}" data-margin-right="{}" data-margin-bottom="{}" data-margin-left="{}" data-header-height="{}" data-footer-height="{}""#,
        fmt_pt(geom.page_width_pt),
        fmt_pt(geom.page_height_pt),
        fmt_pt(geom.content_width_pt()),
        fmt_pt(geom.content_height_pt()),
        fmt_pt(geom.margin_top_pt),
        fmt_pt(geom.margin_right_pt),
        fmt_pt(geom.margin_bottom_pt),
        fmt_pt(geom.margin_left_pt),
        fmt_pt(geom.header_dist_pt),
        fmt_pt(geom.footer_dist_pt),
    ));
    if let Some(ty) = &geom.section_type {
        out.push_str(r#" data-section-type=""#);
        esc_attr(ty, out);
        out.push('"');
    }
    if let Some(st) = geom.page_num_start {
        out.push_str(&format!(r#" data-page-num-start="{st}""#));
    }
    if let Some(fmt) = &geom.page_num_fmt {
        out.push_str(r#" data-page-num-fmt=""#);
        esc_attr(fmt, out);
        out.push('"');
    }
    let (fn_fmt, fn_start, fn_restart) = geom.fn_pr.resolve(doc_fn_pr, "decimal");
    if fn_restart == "eachPage" {
        out.push_str(r#" data-fn-restart="eachPage" data-fn-start=""#);
        out.push_str(&fn_start.to_string());
        out.push_str(r#"" data-fn-fmt=""#);
        esc_attr(fn_fmt, out);
        out.push('"');
    }
    let (en_fmt, en_start, en_restart) = geom.en_pr.resolve(doc_en_pr, "lowerRoman");
    if en_restart == "eachPage" {
        out.push_str(r#" data-en-restart="eachPage" data-en-start=""#);
        out.push_str(&en_start.to_string());
        out.push_str(r#"" data-en-fmt=""#);
        esc_attr(en_fmt, out);
        out.push('"');
    }
    if let Some(cols) = geom.cols {
        out.push_str(&format!(r#" data-cols="{cols}""#));
        if let Some(gap) = geom.col_gap_pt {
            out.push_str(&format!(r#" data-col-gap="{}""#, fmt_pt(gap)));
        }
    }
    out.push('>');
}

const BASE_CSS: &str = "\
body { margin: 0; padding: 0; background: #FFFFFF; color: #000000; font-family: 'Times New Roman', serif; font-kerning: none; font-variant-ligatures: none; overflow-wrap: break-word; }\n\
.page-box { background: #FFFFFF; color: #000000; box-sizing: border-box; }\n\
p, [data-docx-textbox-paragraph] { margin: 0; padding: 0; white-space: pre-wrap; overflow-wrap: break-word; }\n\
.docx-auto-lh > span { line-height: calc(1lh * var(--docx-auto-line-spacing)); position: relative; top: min(0px, calc(1lh * (1 / var(--docx-auto-line-spacing) - 1) / 2)); }\n\
table { border-collapse: collapse; }\n\
img { display: inline-block; vertical-align: baseline; }\n\
div.page-break { height: 0; margin: 0; padding: 0; }\n\
.page-footnotes { font-size: 9pt; line-height: 1.2; }\n\
.footnote-item p { margin: 0; }\n\
.footnote-number, .endnote-number { vertical-align: super; font-size: 0.7em; line-height: 0; }\n\
.footnote-separator-line hr { width: 144pt; margin: 4pt 0 2pt 0; border: none; border-top: 0.75pt solid #000000; }\n\
section.endnotes hr { width: 144pt; margin: 12pt 0 4pt 0; border: none; border-top: 0.75pt solid #000000; }\n\
section.endnotes ol { margin: 0; padding-left: 18pt; }\n\
section.endnotes li p { margin: 0; }\n\
.docx-textbox, [data-docx-textbox] { display: block; text-align: left; text-indent: 0; line-height: normal; font-size: 10pt; }\n\
.docx-textbox-nowrap, .docx-textbox-nowrap p, .docx-textbox-nowrap [data-docx-textbox-paragraph] { white-space: nowrap; overflow-wrap: normal; }\n\
.docx-math { font-style: italic; }\n\
.docx-math-block { display: block; text-align: center; margin: 4pt 0; }\n\
.docx-math-frac { display: inline-flex; flex-direction: column; align-items: center; vertical-align: middle; font-size: 0.85em; line-height: 1.05; margin: 0 1pt; }\n\
.docx-math-num { border-bottom: 0.75pt solid currentColor; padding: 0 2pt 1pt 2pt; }\n\
.docx-math-den { padding: 1pt 2pt 0 2pt; }\n\
.docx-math-radicand { border-top: 0.6pt solid currentColor; padding-top: 0.5pt; }\n\
.docx-math-nary { font-style: normal; font-size: 1.15em; }\n\
";

fn assign_section_note_labels(
    sections: &[BodySection<'_>],
    note_doc: Option<&crate::xml_tree::XmlDoc>,
    note_tag: &str,
    ref_tag: &str,
    doc_pr: &NotePr,
    default_fmt: &str,
    get_sec_pr: fn(&SectionGeom) -> &NotePr,
) -> (Vec<(String, NoteLabel)>, BTreeMap<String, NoteLabel>) {
    let mut ordered = Vec::new();
    let mut map = BTreeMap::new();
    let Some(nd) = note_doc else {
        return (ordered, map);
    };
    let valid_ids: std::collections::BTreeSet<String> = nd
        .root
        .child_elements()
        .filter(|e| e.local() == note_tag && !is_special_note(e))
        .filter_map(|e| e.get_w_attr("id").map(String::from))
        .collect();

    let mut counter: i64 = doc_pr.num_start.unwrap_or(1);
    for (idx, sec) in sections.iter().enumerate() {
        let sec_pr = get_sec_pr(&sec.geom);
        let (eff_fmt, eff_start, eff_restart) = sec_pr.resolve(doc_pr, default_fmt);
        if idx == 0 || eff_restart == "eachSect" || eff_restart == "eachPage" || sec_pr.num_start.is_some() {
            counter = eff_start;
        }
        let mut refs = Vec::new();
        for blk in &sec.blocks {
            collect_note_refs(blk, ref_tag, &mut refs);
        }
        for (id, custom) in refs {
            if !valid_ids.contains(&id) || map.contains_key(&id) {
                continue;
            }
            let label = if custom {
                NoteLabel::Custom
            } else {
                let n = counter;
                counter += 1;
                NoteLabel::Auto {
                    num: n,
                    label: format_num(n, eff_fmt),
                }
            };
            map.insert(id.clone(), label.clone());
            ordered.push((id, label));
        }
    }
    let (tail_fmt, _, _) = sections
        .last()
        .map_or_else(|| doc_pr.resolve(doc_pr, default_fmt), |s| get_sec_pr(&s.geom).resolve(doc_pr, default_fmt));
    for e in nd.root.child_elements() {
        if e.local() == note_tag && !is_special_note(e) {
            if let Some(id) = e.get_w_attr("id") {
                if !map.contains_key(id) {
                    let n = counter;
                    counter += 1;
                    let label = NoteLabel::Auto {
                        num: n,
                        label: format_num(n, tail_fmt),
                    };
                    map.insert(id.to_string(), label.clone());
                    ordered.push((id.to_string(), label));
                }
            }
        }
    }
    (ordered, map)
}

pub fn render_docx_to_html_bytes(bytes: &[u8]) -> Result<String, String> {
    let pkg = DocxPackage::from_bytes(bytes)?;
    let main_part = main_document_part(&pkg)?;
    let doc = pkg.parse_xml(&main_part)?;
    let Some(body) = doc.root.first_child("body") else {
        return Err("word/document.xml has no w:body".to_string());
    };

    let settings = read_settings(&pkg, &main_part);
    let compat_mode = settings.compat;
    let even_and_odd = settings.even_odd;
    let doc_fn_pr = settings.fn_pr;
    let doc_en_pr = settings.en_pr;
    let default_tab_stop_pt = settings.default_tab_stop_pt;
    let styles = RenderStyles::from_package(&pkg, &main_part);
    let mut numbering = NumberingState::from_package(&pkg, &main_part);
    let numbering_template = numbering.clone_definitions();
    let mut css = CssRegistry::default();

    // Build main rels lookup for header/footer part resolution.
    let mut main_rels = BTreeMap::new();
    for r in pkg.relationships(&main_part) {
        if !r.external {
            main_rels.insert(r.id, resolve_target(&main_part, &r.target));
        }
    }

    let sections = split_sections(body);

    // Read footnotes & endnotes parts and assign per-section display numbers honoring customMarkFollows.
    let fn_part = pkg
        .relationships_of_type(&main_part, "footnotes")
        .into_iter()
        .next()
        .and_then(|r| pkg.resolve_name(&resolve_target(&main_part, &r.target)));
    let fn_doc = fn_part.as_deref().and_then(|p| pkg.parse_xml(p).ok());
    let (fn_ordered, fn_display) = assign_section_note_labels(
        &sections,
        fn_doc.as_ref(),
        "footnote",
        "footnoteReference",
        &doc_fn_pr,
        "decimal",
        |g| &g.fn_pr,
    );

    let en_part = pkg
        .relationships_of_type(&main_part, "endnotes")
        .into_iter()
        .next()
        .and_then(|r| pkg.resolve_name(&resolve_target(&main_part, &r.target)));
    let en_doc = en_part.as_deref().and_then(|p| pkg.parse_xml(p).ok());
    let (en_ordered, en_display) = assign_section_note_labels(
        &sections,
        en_doc.as_ref(),
        "endnote",
        "endnoteReference",
        &doc_en_pr,
        "lowerRoman",
        |g| &g.en_pr,
    );

    let mut body_html = String::with_capacity(16 * 1024);

    let notes = NoteDisplayMaps {
        footnotes: &fn_display,
        endnotes: &en_display,
    };

    // Emit #pagination-hf-registry honoring titlePg, evenAndOddHeaders, and cross-section inheritance.
    let mut hf_in_force: BTreeMap<String, String> = BTreeMap::new();
    let mut hf_registry_html = String::new();
    for (idx, sec) in sections.iter().enumerate() {
        for (ty, rid) in &sec.geom.header_refs {
            if let Some(path) = main_rels.get(rid) {
                hf_in_force.insert(format!("header-{ty}"), path.clone());
            }
        }
        for (ty, rid) in &sec.geom.footer_refs {
            if let Some(path) = main_rels.get(rid) {
                hf_in_force.insert(format!("footer-{ty}"), path.clone());
            }
        }
        let cw = sec.geom.content_width_pt();
        let mut slots: Vec<&str> = vec!["header-default", "footer-default"];
        if sec.geom.title_pg {
            slots.push("header-first");
            slots.push("footer-first");
        }
        if even_and_odd {
            slots.push("header-even");
            slots.push("footer-even");
        }
        for slot in slots {
            if let Some(path) = hf_in_force.get(slot) {
                emit_hf_part(
                    &pkg,
                    &styles,
                    &numbering_template,
                    &mut css,
                    HfTarget {
                        part_path: path,
                        content_width_pt: cw,
                        content_height_pt: sec.geom.content_height_pt(),
                        page_width_pt: sec.geom.page_width_pt,
                        page_height_pt: sec.geom.page_height_pt,
                        margin_left_pt: sec.geom.margin_left_pt,
                        margin_right_pt: sec.geom.margin_right_pt,
                        margin_top_pt: sec.geom.margin_top_pt,
                        margin_bottom_pt: sec.geom.margin_bottom_pt,
                        header_dist_pt: sec.geom.header_dist_pt,
                        footer_dist_pt: sec.geom.footer_dist_pt,
                        hf_kind: if slot.starts_with("footer") { "footer" } else { "header" },
                        notes,
                        default_tab_stop_pt,
                        section_idx: idx,
                        hf_type: slot,
                    },
                    &mut hf_registry_html,
                );
            } else if matches!(
                slot,
                "header-first" | "footer-first" | "header-even" | "footer-even"
            ) {
                hf_registry_html.push_str(&format!(
                    r#"<div data-section="{idx}" data-hf-type="{slot}"></div>"#
                ));
            }
        }
    }
    if !hf_registry_html.is_empty() {
        body_html.push_str(r#"<div id="pagination-hf-registry" style="display:none">"#);
        body_html.push_str(&hf_registry_html);
        body_html.push_str("</div>");
    }

    // Emit #pagination-footnote-registry in body reference order.
    if let (Some(fp), Some(fd)) = (&fn_part, &fn_doc) {
        if !fn_ordered.is_empty() {
            body_html.push_str(r#"<div id="pagination-footnote-registry" style="display:none">"#);
            body_html.push_str(r#"<div class="footnote-separator-story footnote-separator-normal footnote-separator-line" data-footnote-separator="normal"><hr data-footnote-separator-rule="separator" /></div>"#);
            body_html.push_str(r#"<div class="footnote-separator-story footnote-separator-continuation footnote-separator-line" data-footnote-separator="continuation"><hr data-footnote-separator-rule="continuationSeparator" /></div>"#);
            let mut fn_ctx = RenderCtx::new(
                &pkg,
                fp,
                &styles,
                &numbering_template,
                &mut css,
                notes,
                sections.first().map_or(468.0, |s| s.geom.content_width_pt()),
                render_isolated_block,
            );
            fn_ctx.default_tab_stop_pt = default_tab_stop_pt;
            for (id, note_label) in &fn_ordered {
                let Some(fn_el) = fd
                    .root
                    .child_elements()
                    .find(|e| e.local() == "footnote" && e.get_w_attr("id") == Some(id.as_str()))
                else {
                    continue;
                };
                body_html.push_str(r#"<div data-footnote-id=""#);
                esc_attr(id, &mut body_html);
                match note_label {
                    NoteLabel::Custom => {
                        body_html.push_str(r#"" data-custom-mark="true" class="footnote-item"><span class="footnote-content">"#);
                        fn_ctx.active_note_marker = None;
                    }
                    NoteLabel::Auto { label, .. } => {
                        body_html.push_str(r#"" data-display-number=""#);
                        esc_attr(label, &mut body_html);
                        body_html.push_str(r#"" class="footnote-item"><span class="footnote-content">"#);
                        fn_ctx.active_note_marker = Some(("footnote", label.clone(), false));
                    }
                }
                let mut fn_num = numbering_template.clone_definitions();
                let mut blocks = Vec::new();
                collect_body_blocks(fn_el, &mut blocks);
                let wrote_p = blocks.iter().any(|b| b.local() == "p");
                render_block_list(&mut fn_ctx, &mut fn_num, &blocks, &[], None, false, &mut body_html);
                if !wrote_p {
                    if let NoteLabel::Auto { label, .. } = note_label {
                        body_html.push_str("<p>");
                        body_html.push_str(&format_note_marker_html("footnote", label, None));
                        body_html.push_str("</p>");
                    }
                }
                fn_ctx.active_note_marker = None;
                body_html.push_str("</span></div>");
            }
            body_html.push_str("</div>");
        }
    }

    // Emit body sections.
    let last_sec_idx = sections.len().saturating_sub(1);
    for (idx, sec) in sections.iter().enumerate() {
        emit_section_open(&sec.geom, idx, &doc_fn_pr, &doc_en_pr, &mut body_html);
        let mut ctx = RenderCtx::new(
            &pkg,
            &main_part,
            &styles,
            &numbering_template,
            &mut css,
            notes,
            sec.geom.content_width_pt(),
            render_isolated_block,
        );
        ctx.default_tab_stop_pt = default_tab_stop_pt;
        ctx.content_height_pt = sec.geom.content_height_pt();
        ctx.page_width_pt = sec.geom.page_width_pt;
        ctx.page_height_pt = sec.geom.page_height_pt;
        ctx.margin_left_pt = sec.geom.margin_left_pt;
        ctx.margin_right_pt = sec.geom.margin_right_pt;
        ctx.margin_top_pt = sec.geom.margin_top_pt;
        ctx.margin_bottom_pt = sec.geom.margin_bottom_pt;
        ctx.header_dist_pt = sec.geom.header_dist_pt;
        ctx.footer_dist_pt = sec.geom.footer_dist_pt;
        ctx.is_multi_column = sec.geom.cols.is_some_and(|n| n > 1);
        ctx.anchor_scope = Some(format!("body-s{idx}"));
        render_block_list(
            &mut ctx,
            &mut numbering,
            &sec.blocks,
            &[],
            None,
            idx < last_sec_idx,
            &mut body_html,
        );

        // Emit endnotes at the end of the final section in measureSafeEndnoteBlocks-compatible shape.
        if idx == last_sec_idx {
            if let (Some(ep), Some(ed)) = (&en_part, &en_doc) {
                if !en_ordered.is_empty() {
                    let mut en_ctx = RenderCtx::new(
                        &pkg,
                        ep,
                        &styles,
                        &numbering_template,
                        &mut css,
                        notes,
                        sec.geom.content_width_pt(),
                        render_isolated_block,
                    );
                    en_ctx.default_tab_stop_pt = default_tab_stop_pt;
                    let (en_fmt_eff, _, _) = sec.geom.en_pr.resolve(&doc_en_pr, "lowerRoman");
                    let ol_type = match en_fmt_eff {
                        "lowerRoman" => "lower-roman",
                        "upperRoman" => "upper-roman",
                        "lowerLetter" => "lower-alpha",
                        "upperLetter" => "upper-alpha",
                        _ => "decimal",
                    };
                    body_html.push_str(&format!(r#"<section class="endnotes"><hr /><ol style="list-style-type: {ol_type};">"#));
                    for (id, note_label) in &en_ordered {
                        let Some(en_el) = ed
                            .root
                            .child_elements()
                            .find(|e| e.local() == "endnote" && e.get_w_attr("id") == Some(id.as_str()))
                        else {
                            continue;
                        };
                        body_html.push_str(r#"<li id="en-"#);
                        esc_attr(id, &mut body_html);
                        match note_label {
                            NoteLabel::Custom => {
                                body_html.push_str(r#"" data-custom-mark="true" style="list-style-type: none">"#);
                                en_ctx.active_note_marker = None;
                            }
                            NoteLabel::Auto { num, label } => {
                                body_html.push_str(&format!(r#"" value="{num}" data-endnote-number=""#));
                                esc_attr(label, &mut body_html);
                                body_html.push_str(r#"">"#);
                                en_ctx.active_note_marker = Some(("endnote", label.clone(), false));
                            }
                        }
                        let mut en_num = numbering_template.clone_definitions();
                        let mut blocks = Vec::new();
                        collect_body_blocks(en_el, &mut blocks);
                        let p_blocks: Vec<&XmlElement> =
                            blocks.into_iter().filter(|b| b.local() == "p").collect();
                        if p_blocks.is_empty() {
                            if let NoteLabel::Auto { label, .. } = note_label {
                                body_html.push_str("<p>");
                                body_html.push_str(&format_note_marker_html("endnote", label, None));
                                body_html.push_str("</p>");
                            }
                        } else {
                            render_block_list(&mut en_ctx, &mut en_num, &p_blocks, &[], None, false, &mut body_html);
                        }
                        en_ctx.active_note_marker = None;
                        body_html.push_str("</li>");
                    }
                    body_html.push_str("</ol></section>");
                }
            }
        }
        body_html.push_str("</div>");
    }

    let mut html = String::with_capacity(body_html.len() + 4096);
    html.push_str("<!DOCTYPE html><html><head><meta charset=\"UTF-8\"><style>\n");
    html.push_str(BASE_CSS);
    css.emit_css(&mut html);
    html.push_str("</style></head><body data-docx-compatibility-mode=\"");
    esc_attr(&compat_mode, &mut html);
    html.push_str(&format!(
        r#""><div id="pagination-staging" class="page-staging" data-docx-renderer="rust" data-docx-compatibility-mode="{}" data-docx-default-tab="{}">"#,
        {
            let mut e = String::new();
            esc_attr(&compat_mode, &mut e);
            e
        },
        fmt_pt(default_tab_stop_pt),
    ));
    html.push_str(&body_html);
    html.push_str("</div><div id=\"pagination-container\" class=\"page-container\"></div></body></html>");
    Ok(html)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;
    use zip::write::SimpleFileOptions;
    use zip::ZipWriter;

    fn make_docx(body: &str) -> Vec<u8> {
        let mut cur = std::io::Cursor::new(Vec::new());
        {
            let mut z = ZipWriter::new(&mut cur);
            let o = SimpleFileOptions::default();
            z.start_file("[Content_Types].xml", o).unwrap();
            z.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#).unwrap();
            z.start_file("_rels/.rels", o).unwrap();
            z.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#).unwrap();
            z.start_file("word/document.xml", o).unwrap();
            let doc = format!(r#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#);
            z.write_all(doc.as_bytes()).unwrap();
            z.finish().unwrap();
        }
        cur.into_inner()
    }

    #[test]
    fn escapes_html_and_preserves_unknown_wrapper_words() {
        let docx = make_docx(
            r#"<w:p><w:r><w:t>&lt;script&gt;bad&lt;/script&gt;</w:t></w:r><w:mystery><w:r><w:t> Kept</w:t></w:r></w:mystery></w:p><w:sectPr/>"#,
        );
        let html = render_docx_to_html_bytes(&docx).unwrap();
        assert!(!html.contains("<script>"));
        assert!(html.contains("&lt;script&gt;bad&lt;/script&gt;"));
        assert!(html.contains("Kept"));
        assert!(html.contains(r#"id="pagination-staging""#));
        assert!(html.contains(r#"id="pagination-container""#));
    }
}
