//! Native Rust DOCX -> HTML renderer compatible with `docxodus`'s JS `PaginationEngine`
//! and Redline's `src/app/redline-view.ts` sanitizer and stop-numbering contract.

mod base64;
mod inline;
mod numbering;
mod styles;
mod table;

use crate::package::{resolve_target, DocxPackage};
use crate::render_html::inline::{emit_para_inlines, emit_styled_span, NoteDisplayMaps, RenderCtx};
use crate::render_html::numbering::NumberingState;
use crate::render_html::styles::{
    esc_attr, esc_html, fmt_pt, parse_bool_on, parse_twips_pt, sanitize_class_token, CssRegistry,
    RenderStyles, RunStyle,
};
use crate::render_html::table::emit_table;
use crate::xml_tree::XmlElement;
use std::collections::BTreeMap;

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

fn read_settings(pkg: &DocxPackage, main_part: &str) -> (String, bool) {
    let mut compat = "15".to_string();
    let mut even_odd = false;
    let Some(rel) = pkg
        .relationships_of_type(main_part, "settings")
        .into_iter()
        .next()
    else {
        return (compat, even_odd);
    };
    let path = resolve_target(main_part, &rel.target);
    let Ok(doc) = pkg.parse_xml(&path) else {
        return (compat, even_odd);
    };
    if doc.root.first_child("evenAndOddHeaders").is_some_and(parse_bool_on) {
        even_odd = true;
    }
    if let Some(cm) = doc.root.first_child("compat") {
        for s in cm.child_elements() {
            if s.local() == "compatSetting" && s.get_w_attr("name") == Some("compatibilityMode") {
                if let Some(v) = s.get_w_attr("val") {
                    compat = v.to_string();
                }
            }
        }
    }
    (compat, even_odd)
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
    let id = el.get_w_attr("id").unwrap_or("");
    matches!(ty, "separator" | "continuationSeparator" | "continuationNotice")
        || matches!(id, "-1" | "0")
}

fn render_paragraph(
    ctx: &mut RenderCtx<'_>,
    numbering: &mut NumberingState,
    p: &XmlElement,
    table_rpr: Option<&RunStyle>,
    is_section_mark: bool,
    out: &mut String,
) {
    let ppr = p.first_child("pPr");
    let (style_id, mut ps, mark_rs) = ctx.styles.resolve_para(ppr, table_rpr);
    let base_run = ctx.styles.resolve_para_base_run(style_id.as_deref(), table_rpr);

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
        ctx.styles.num_pr_for_style(sid)
    } else {
        (None, None)
    };

    let segments = emit_para_inlines(ctx, p, &base_run);
    if mark_rs.is_hidden()
        && !is_section_mark
        && segments
            .iter()
            .all(|s| s.html.is_empty() && s.hoisted.is_empty())
    {
        return;
    }

    let marker = numbering.next_marker(eff_num_id.as_deref(), eff_ilvl);

    if let Some(m) = &marker {
        if ps.indent_left_pt.is_none() {
            ps.indent_left_pt = m.indent_left_pt;
        }
        if ps.indent_first_pt.is_none() {
            ps.indent_first_pt = m.indent_hanging_pt.map(|h| -h);
        }
    }

    let mut para_strut_run = base_run.clone();
    if mark_rs.font_family.is_some() {
        para_strut_run.font_family = mark_rs.font_family.clone();
    }
    if mark_rs.font_size_pt.is_some() {
        para_strut_run.font_size_pt = mark_rs.font_size_pt;
    }
    let p_cls = ctx.css.class_for("p", "p", ps.to_css_decls(&para_strut_run, marker.is_some()));
    let seg_count = segments.len();
    let last_seg = seg_count.saturating_sub(1);

    for (seg_idx, seg) in segments.into_iter().enumerate() {
        let has_marker = seg_idx == 0 && marker.is_some();
        let is_sec_seg = is_section_mark && seg_idx == last_seg;

        if seg_idx > 0 {
            out.push_str(r#"<div class="page-break" data-page-break="true"></div>"#);
        }

        // Skip phantom empty paragraph created after a trailing hard page break.
        if seg_count > 1 && seg.html.is_empty() && seg.hoisted.is_empty() && !has_marker && !is_sec_seg {
            continue;
        }

        let emit_p = !seg.html.is_empty() || has_marker || is_sec_seg || seg.hoisted.is_empty();
        if emit_p {
            out.push_str(r#"<p dir=""#);
            out.push_str(if ps.bidi == Some(true) { "rtl" } else { "ltr" });
            out.push('"');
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

            if seg_idx == 0 {
                if let Some(m) = &marker {
                    let mut m_run = base_run.clone();
                    if let Some(lvl_rpr) = &m.rpr {
                        m_run.apply_rpr(lvl_rpr, &ctx.styles.theme);
                    }
                    // Paragraph-mark change colours/strike/underline apply to the automatic marker.
                    if let Some(mr) = ppr.and_then(|x| x.first_child("rPr")) {
                        m_run.apply_rpr(mr, &ctx.styles.theme);
                    }
                    let _ = &mark_rs;
                    let m_cls = ctx.css.class_for("span", "r", m_run.to_css_decls());
                    out.push_str(r#"<span data-list-marker="true"><span data-list-marker="true" class=""#);
                    out.push_str(&m_cls);
                    out.push_str(r#"">"#);
                    esc_html(&m.text, out);
                    out.push_str("</span>");
                    match m.suff.as_str() {
                        "space" => out.push_str(r#"<span data-list-marker="true"> </span>"#),
                        "nothing" => {}
                        _ => out.push_str(
                            r#"<span data-list-marker="true"><span data-docx-tab="left" data-docx-tab-width="0.250"> </span></span>"#,
                        ),
                    }
                    out.push_str("</span>");
                }
            }

            if seg.html.is_empty() && !has_marker && seg.hoisted.is_empty() {
                // Preserve line height of empty Word spacer paragraphs and carry paragraph-mark
                // change styling so empty inserted/deleted paragraphs don't split multi-paragraph stops.
                if mark_rs.is_hidden() {
                    out.push_str("&#xA0;");
                } else {
                    emit_styled_span(ctx, None, &mark_rs, "\u{00A0}", out);
                }
            } else {
                out.push_str(&seg.html);
            }
            out.push_str("</p>");
        }

        for block in seg.hoisted {
            out.push_str(&block);
        }
    }
}

fn render_block_with_numbering(
    ctx: &mut RenderCtx<'_>,
    numbering: &mut NumberingState,
    el: &XmlElement,
    table_rpr: Option<&RunStyle>,
    is_section_mark: bool,
    out: &mut String,
) {
    match el.local() {
        "p" => render_paragraph(ctx, numbering, el, table_rpr, is_section_mark, out),
        "tbl" => emit_table(ctx, numbering, el, out, emit_cell_children),
        "sdt" => {
            if let Some(sc) = el.first_child("sdtContent") {
                for ch in sc.child_elements() {
                    render_block_with_numbering(ctx, numbering, ch, table_rpr, false, out);
                }
            }
        }
        "customXml" | "smartTag" | "ins" | "moveTo" => {
            for ch in el.child_elements() {
                render_block_with_numbering(ctx, numbering, ch, table_rpr, false, out);
            }
        }
        "oMathPara" | "oMath" => {
            out.push_str(r#"<div data-docx-math="true" class="docx-math">"#);
            esc_html(&el.word_text(), out);
            out.push_str("</div>");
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
    render_block_with_numbering(ctx, &mut local_num, el, None, false, out);
}

fn emit_cell_children(
    ctx: &mut RenderCtx<'_>,
    numbering: &mut NumberingState,
    tc: &XmlElement,
    table_rpr: Option<&RunStyle>,
    out: &mut String,
) {
    for ch in tc.child_elements() {
        if ch.local() == "tcPr" {
            continue;
        }
        render_block_with_numbering(ctx, numbering, ch, table_rpr, false, out);
    }
}

struct HfTarget<'a> {
    part_path: &'a str,
    content_width_pt: f64,
    notes: NoteDisplayMaps<'a>,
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
    out.push_str(&format!(
        r#"<div data-section="{}" data-hf-type="{}">"#,
        target.section_idx, target.hf_type
    ));
    let mut blocks = Vec::new();
    collect_body_blocks(&doc.root, &mut blocks);
    for blk in blocks {
        render_block_with_numbering(&mut ctx, &mut numbering, blk, None, false, out);
    }
    out.push_str("</div>");
}

fn collect_note_order(body: &XmlElement, tag: &str, out: &mut Vec<String>) {
    if body.local() == "AlternateContent" {
        if let Some(choice) = body.first_child("Choice") {
            collect_note_order(choice, tag, out);
        } else if let Some(fallback) = body.first_child("Fallback") {
            collect_note_order(fallback, tag, out);
        }
        return;
    }
    for el in body.child_elements() {
        if el.local() == tag {
            if let Some(id) = el.get_w_attr("id") {
                if !out.iter().any(|x| x == id) {
                    out.push(id.to_string());
                }
            }
        }
        collect_note_order(el, tag, out);
    }
}

fn emit_section_open(geom: &SectionGeom, idx: usize, out: &mut String) {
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
    if let Some(cols) = geom.cols {
        out.push_str(&format!(r#" data-cols="{cols}""#));
        if let Some(gap) = geom.col_gap_pt {
            out.push_str(&format!(r#" data-col-gap="{}""#, fmt_pt(gap)));
        }
    }
    out.push('>');
}

const BASE_CSS: &str = "\
body { margin: 0; padding: 0; background: #FFFFFF; color: #000000; font-family: 'Times New Roman', serif; overflow-wrap: break-word; font-kerning: none; font-variant-ligatures: none; }\n\
.page-box { background: #FFFFFF; color: #000000; box-sizing: border-box; }\n\
p { margin: 0; padding: 0; overflow-wrap: break-word; }\n\
p.docx-auto-lh > span { line-height: calc(1lh * var(--docx-auto-line-spacing)); position: relative; top: min(0px, calc(1lh * (1 / var(--docx-auto-line-spacing) - 1) / 2)); }\n\
table { border-collapse: collapse; }\n\
img { display: inline-block; vertical-align: baseline; }\n\
div.page-break { height: 0; margin: 0; padding: 0; }\n\
.page-footnotes { font-size: 9pt; line-height: 1.2; }\n\
.footnote-item p { margin: 0; }\n\
.footnote-separator-line hr { width: 144pt; margin: 4pt 0 2pt 0; border: none; border-top: 0.75pt solid #000000; }\n\
section.endnotes hr { width: 144pt; margin: 12pt 0 4pt 0; border: none; border-top: 0.75pt solid #000000; }\n\
section.endnotes ol { margin: 0; padding-left: 18pt; }\n\
section.endnotes li p { margin: 0; }\n\
.docx-textbox { display: block; }\n\
.docx-math { font-style: italic; }\n\
";

pub fn render_docx_to_html_bytes(bytes: &[u8]) -> Result<String, String> {
    let pkg = DocxPackage::from_bytes(bytes)?;
    let main_part = main_document_part(&pkg)?;
    let doc = pkg.parse_xml(&main_part)?;
    let Some(body) = doc.root.first_child("body") else {
        return Err("word/document.xml has no w:body".to_string());
    };

    let (compat_mode, even_and_odd) = read_settings(&pkg, &main_part);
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

    // Read footnotes & endnotes parts and assign sequential display numbers in body reference order.
    let fn_part = pkg
        .relationships_of_type(&main_part, "footnotes")
        .into_iter()
        .next()
        .and_then(|r| pkg.resolve_name(&resolve_target(&main_part, &r.target)));
    let fn_doc = fn_part.as_deref().and_then(|p| pkg.parse_xml(p).ok());
    let mut fn_order = Vec::new();
    collect_note_order(body, "footnoteReference", &mut fn_order);
    let mut fn_display = BTreeMap::new();
    if let Some(fd) = &fn_doc {
        let mut num = 1usize;
        for id in &fn_order {
            if fd
                .root
                .child_elements()
                .any(|e| e.local() == "footnote" && e.get_w_attr("id") == Some(id.as_str()) && !is_special_note(e))
            {
                fn_display.insert(id.clone(), num);
                num += 1;
            }
        }
        for e in fd.root.child_elements() {
            if e.local() == "footnote" && !is_special_note(e) {
                if let Some(id) = e.get_w_attr("id") {
                    if !fn_display.contains_key(id) {
                        fn_display.insert(id.to_string(), num);
                        num += 1;
                    }
                }
            }
        }
    }

    let en_part = pkg
        .relationships_of_type(&main_part, "endnotes")
        .into_iter()
        .next()
        .and_then(|r| pkg.resolve_name(&resolve_target(&main_part, &r.target)));
    let en_doc = en_part.as_deref().and_then(|p| pkg.parse_xml(p).ok());
    let mut en_order = Vec::new();
    collect_note_order(body, "endnoteReference", &mut en_order);
    let mut en_display = BTreeMap::new();
    if let Some(ed) = &en_doc {
        let mut num = 1usize;
        for id in &en_order {
            if ed
                .root
                .child_elements()
                .any(|e| e.local() == "endnote" && e.get_w_attr("id") == Some(id.as_str()) && !is_special_note(e))
            {
                en_display.insert(id.clone(), num);
                num += 1;
            }
        }
        for e in ed.root.child_elements() {
            if e.local() == "endnote" && !is_special_note(e) {
                if let Some(id) = e.get_w_attr("id") {
                    if !en_display.contains_key(id) {
                        en_display.insert(id.to_string(), num);
                        num += 1;
                    }
                }
            }
        }
    }

    let sections = split_sections(body);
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
                        notes,
                        section_idx: idx,
                        hf_type: slot,
                    },
                    &mut hf_registry_html,
                );
            }
        }
    }
    if !hf_registry_html.is_empty() {
        body_html.push_str(r#"<div id="pagination-hf-registry" style="display:none">"#);
        body_html.push_str(&hf_registry_html);
        body_html.push_str("</div>");
    }

    // Emit #pagination-footnote-registry in body display order.
    if let (Some(fp), Some(fd)) = (&fn_part, &fn_doc) {
        if !fn_display.is_empty() {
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
            let mut fn_items: Vec<(usize, &String)> =
                fn_display.iter().map(|(id, &d)| (d, id)).collect();
            fn_items.sort_by_key(|(d, _)| *d);
            for (disp, id) in fn_items {
                let Some(fn_el) = fd
                    .root
                    .child_elements()
                    .find(|e| e.local() == "footnote" && e.get_w_attr("id") == Some(id.as_str()))
                else {
                    continue;
                };
                body_html.push_str(r#"<div data-footnote-id=""#);
                esc_attr(id, &mut body_html);
                body_html.push_str(&format!(r#"" data-display-number="{disp}" class="footnote-item">"#));
                let mut fn_num = numbering_template.clone_definitions();
                let mut blocks = Vec::new();
                collect_body_blocks(fn_el, &mut blocks);
                for blk in blocks {
                    render_block_with_numbering(&mut fn_ctx, &mut fn_num, blk, None, false, &mut body_html);
                }
                body_html.push_str("</div>");
            }
            body_html.push_str("</div>");
        }
    }

    // Emit body sections.
    let last_sec_idx = sections.len().saturating_sub(1);
    for (idx, sec) in sections.iter().enumerate() {
        emit_section_open(&sec.geom, idx, &mut body_html);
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
        ctx.anchor_scope = Some(format!("body-s{idx}"));
        let last_blk_idx = sec.blocks.len().saturating_sub(1);
        for (bi, blk) in sec.blocks.iter().enumerate() {
            let is_sec_mark = idx < last_sec_idx && bi == last_blk_idx && blk.local() == "p";
            render_block_with_numbering(&mut ctx, &mut numbering, blk, None, is_sec_mark, &mut body_html);
        }

        // Emit endnotes at the end of the final section in measureSafeEndnoteBlocks-compatible shape.
        if idx == last_sec_idx {
            if let (Some(ep), Some(ed)) = (&en_part, &en_doc) {
                if !en_display.is_empty() {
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
                    let mut items: Vec<(usize, &String)> =
                        en_display.iter().map(|(id, &d)| (d, id)).collect();
                    items.sort_by_key(|(d, _)| *d);
                    body_html.push_str(r#"<section class="endnotes"><hr /><ol>"#);
                    for (disp, id) in items {
                        let Some(en_el) = ed
                            .root
                            .child_elements()
                            .find(|e| e.local() == "endnote" && e.get_w_attr("id") == Some(id.as_str()))
                        else {
                            continue;
                        };
                        body_html.push_str(&format!(r#"<li data-endnote-number="{disp}">"#));
                        let mut en_num = numbering_template.clone_definitions();
                        let mut blocks = Vec::new();
                        collect_body_blocks(en_el, &mut blocks);
                        let mut wrote_p = false;
                        for blk in blocks {
                            if blk.local() == "p" {
                                render_paragraph(&mut en_ctx, &mut en_num, blk, None, false, &mut body_html);
                                wrote_p = true;
                            }
                        }
                        if !wrote_p {
                            body_html.push_str("<p></p>");
                        }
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
    html.push_str("\"><div id=\"pagination-staging\" class=\"page-staging\" data-docx-compatibility-mode=\"");
    esc_attr(&compat_mode, &mut html);
    html.push_str("\">");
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
