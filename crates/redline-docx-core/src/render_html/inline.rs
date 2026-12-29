//! Paragraph inline content rendering: runs, fields, tabs, breaks, images, text boxes, math, links.

use crate::package::{resolve_target, DocxPackage};
use crate::render_html::base64::encode_base64;
use crate::render_html::numbering::NumberingState;
use crate::render_html::styles::{
    esc_attr, esc_html, fmt_pt, sanitize_class_token, CssRegistry, RenderStyles, RunStyle,
};
use crate::xml_tree::{XmlElement, XmlNode};
use std::collections::BTreeMap;

/// A paragraph segment between explicit hard page breaks, plus any block-level
/// elements (text boxes, display math) hoisted outside `<p>` for valid HTML5.
#[derive(Debug, Default)]
pub struct ParaSegment {
    pub html: String,
    pub hoisted: Vec<String>,
}

/// Active field state while scanning `w:fldChar` sequences within a paragraph.
#[derive(Debug, Clone)]
struct FieldFrame {
    in_result: bool,
    instr: String,
    emitted_kind: Option<String>,
    emitted_format: Option<String>,
}

#[derive(Clone, Copy)]
pub struct NoteDisplayMaps<'a> {
    pub footnotes: &'a BTreeMap<String, usize>,
    pub endnotes: &'a BTreeMap<String, usize>,
}

pub struct RenderCtx<'a> {
    pub pkg: &'a DocxPackage,
    pub styles: &'a RenderStyles,
    pub numbering_template: &'a NumberingState,
    pub css: &'a mut CssRegistry,
    pub footnote_display: &'a BTreeMap<String, usize>,
    pub endnote_display: &'a BTreeMap<String, usize>,
    pub rels_map: BTreeMap<String, String>,
    pub media_cache: BTreeMap<String, String>,
    pub content_width_pt: f64,
    pub render_block_fn: fn(&mut RenderCtx<'_>, &XmlElement, &mut String),
    pub anchor_scope: Option<String>,
    pub next_anchor_id: usize,
}

impl<'a> RenderCtx<'a> {
    #[allow(clippy::too_many_arguments)]
    pub fn new(
        pkg: &'a DocxPackage,
        part_name: &str,
        styles: &'a RenderStyles,
        numbering_template: &'a NumberingState,
        css: &'a mut CssRegistry,
        notes: NoteDisplayMaps<'a>,
        content_width_pt: f64,
        render_block_fn: fn(&mut RenderCtx<'_>, &XmlElement, &mut String),
    ) -> Self {
        let mut rels_map = BTreeMap::new();
        for r in pkg.relationships(part_name) {
            if !r.external {
                rels_map.insert(r.id, resolve_target(part_name, &r.target));
            }
        }
        Self {
            pkg,
            styles,
            numbering_template,
            css,
            footnote_display: notes.footnotes,
            endnote_display: notes.endnotes,
            rels_map,
            media_cache: BTreeMap::new(),
            content_width_pt,
            render_block_fn,
            anchor_scope: None,
            next_anchor_id: 0,
        }
    }

    pub fn image_data_url(&mut self, rel_id: &str) -> Option<String> {
        let target = self.rels_map.get(rel_id)?.clone();
        if let Some(cached) = self.media_cache.get(&target) {
            return Some(cached.clone());
        }
        let lower = target.to_ascii_lowercase();
        let mime = if lower.ends_with(".png") {
            "image/png"
        } else if lower.ends_with(".jpg") || lower.ends_with(".jpeg") {
            "image/jpeg"
        } else if lower.ends_with(".gif") {
            "image/gif"
        } else if lower.ends_with(".webp") {
            "image/webp"
        } else if lower.ends_with(".bmp") {
            "image/bmp"
        } else {
            return None; // Skip WMF/EMF/SVG safely (buildRedline rejects non-raster data URLs).
        };
        let bytes = self.pkg.get(&target)?;
        // Cap inline image encoding at 8 MiB per image to protect browser memory.
        if bytes.len() > 8 * 1024 * 1024 {
            return None;
        }
        let url = format!("data:{mime};base64,{}", encode_base64(bytes));
        self.media_cache.insert(target, url.clone());
        Some(url)
    }
}

fn parse_field_instr(instr: &str) -> (Option<String>, Option<String>) {
    let trimmed = instr.trim();
    if trimmed.is_empty() {
        return (None, None);
    }
    let mut parts = trimmed.split_whitespace();
    let keyword = parts.next().unwrap_or("").to_ascii_uppercase();
    let field_kind = match keyword.as_str() {
        "PAGE" => Some("PAGE".to_string()),
        "NUMPAGES" => Some("NUMPAGES".to_string()),
        "SECTIONPAGES" => Some("SECTIONPAGES".to_string()),
        "STYLEREF" => Some("STYLEREF".to_string()),
        _ => None,
    };
    let mut field_fmt = None;
    let tokens: Vec<&str> = trimmed.split_whitespace().collect();
    for i in 0..tokens.len() {
        if tokens[i].eq_ignore_ascii_case("\\*") && i + 1 < tokens.len() {
            let fmt = tokens[i + 1].to_ascii_lowercase();
            let mapped = match fmt.as_str() {
                "roman" => {
                    if tokens[i + 1].chars().any(|c| c.is_ascii_uppercase()) {
                        Some("ROMAN")
                    } else {
                        Some("roman")
                    }
                }
                "alphabetic" => {
                    if tokens[i + 1].chars().any(|c| c.is_ascii_uppercase()) {
                        Some("ALPHABETIC")
                    } else {
                        Some("alphabetic")
                    }
                }
                "arabic" => Some("arabic"),
                _ => None,
            };
            if let Some(m) = mapped {
                field_fmt = Some(m.to_string());
            }
        }
    }
    (field_kind, field_fmt)
}

fn emu_to_pt(emu: &str) -> Option<f64> {
    emu.trim().parse::<f64>().ok().map(|v| v / 12700.0)
}

fn parse_vml_dim_pt(style: &str, prop: &str) -> Option<f64> {
    for part in style.split(';') {
        let Some((k, v)) = part.split_once(':') else {
            continue;
        };
        if !k.trim().eq_ignore_ascii_case(prop) {
            continue;
        }
        let v = v.trim().to_ascii_lowercase();
        if let Some(n) = v.strip_suffix("pt") {
            return n.trim().parse::<f64>().ok();
        }
        if let Some(n) = v.strip_suffix("in") {
            return n.trim().parse::<f64>().ok().map(|x| x * 72.0);
        }
        if let Some(n) = v.strip_suffix("cm") {
            return n.trim().parse::<f64>().ok().map(|x| x * 28.3465);
        }
        if let Some(n) = v.strip_suffix("px") {
            return n.trim().parse::<f64>().ok().map(|x| x * 0.75);
        }
    }
    None
}

fn find_blip_embed(el: &XmlElement) -> Option<String> {
    if el.local() == "blip" {
        if let Some(id) = el.get_attr("r:embed").or_else(|| el.get_attr("embed")) {
            return Some(id.to_string());
        }
        for (k, v) in &el.attrs {
            if k.ends_with(":embed") {
                return Some(v.clone());
            }
        }
    }
    for c in el.child_elements() {
        if let Some(found) = find_blip_embed(c) {
            return Some(found);
        }
    }
    None
}

fn find_descr(el: &XmlElement) -> Option<String> {
    if el.local() == "cNvPr" {
        if let Some(d) = el.get_attr("descr").or_else(|| el.get_attr("title")) {
            if !d.is_empty() {
                return Some(d.to_string());
            }
        }
    }
    for c in el.child_elements() {
        if let Some(found) = find_descr(c) {
            return Some(found);
        }
    }
    None
}

fn find_extent_pt(el: &XmlElement) -> (Option<f64>, Option<f64>) {
    if el.local() == "extent" {
        let w = el.get_attr("cx").and_then(emu_to_pt);
        let h = el.get_attr("cy").and_then(emu_to_pt);
        if w.is_some() || h.is_some() {
            return (w, h);
        }
    }
    for c in el.child_elements() {
        let (w, h) = find_extent_pt(c);
        if w.is_some() || h.is_some() {
            return (w, h);
        }
    }
    (None, None)
}

fn find_txbx_content(el: &XmlElement) -> Vec<&XmlElement> {
    let mut out = Vec::new();
    fn walk<'a>(node: &'a XmlElement, out: &mut Vec<&'a XmlElement>) {
        if node.local() == "txbxContent" {
            out.push(node);
            return;
        }
        if node.local() == "AlternateContent" {
            if let Some(choice) = node.first_child("Choice") {
                walk(choice, out);
                if !out.is_empty() {
                    return;
                }
            }
            if let Some(fb) = node.first_child("Fallback") {
                walk(fb, out);
            }
            return;
        }
        for c in node.child_elements() {
            walk(c, out);
        }
    }
    walk(el, &mut out);
    out
}

fn element_has_textbox_or_drawing(el: &XmlElement) -> bool {
    matches!(el.local(), "txbxContent" | "drawing" | "pict" | "imagedata" | "blip")
        || el.child_elements().any(element_has_textbox_or_drawing)
}

pub(crate) fn emit_styled_span(
    ctx: &mut RenderCtx<'_>,
    rstyle_id: Option<&str>,
    run_style: &RunStyle,
    text: &str,
    out: &mut String,
) {
    if text.is_empty() {
        return;
    }
    let decls = run_style.to_css_decls();
    let cls = ctx.css.class_for("span", "r", decls);
    out.push_str("<span");
    if run_style.rtl == Some(true) {
        out.push_str(r#" dir="rtl""#);
    }
    out.push_str(r#" class=""#);
    if let Some(rsid) = rstyle_id {
        out.push_str("docx-");
        out.push_str(&sanitize_class_token(rsid));
        out.push(' ');
    }
    out.push_str(&cls);
    out.push_str(r#"">"#);
    esc_html(text, out);
    out.push_str("</span>");
}

fn render_textbox_html(ctx: &mut RenderCtx<'_>, txbx: &XmlElement) -> String {
    let mut tb = String::from(r#"<div data-docx-textbox="true" class="docx-textbox">"#);
    for child in txbx.child_elements() {
        (ctx.render_block_fn)(ctx, child, &mut tb);
    }
    tb.push_str("</div>");
    tb
}

fn emit_math(el: &XmlElement, is_block: bool, out: &mut String) {
    let tag = if is_block { "div" } else { "span" };
    out.push('<');
    out.push_str(tag);
    out.push_str(r#" data-docx-math="true" class="docx-math">"#);
    fn collect_math_text(node: &XmlElement, out: &mut String) {
        for ch in &node.children {
            match ch {
                XmlNode::Element(e) => {
                    if e.local() == "t" {
                        esc_html(&e.text_content(), out);
                    } else if e.local() == "f" {
                        if let Some(num) = e.first_child("num") {
                            collect_math_text(num, out);
                        }
                        out.push('/');
                        if let Some(den) = e.first_child("den") {
                            collect_math_text(den, out);
                        }
                    } else if e.local() == "sup" {
                        out.push_str("<sup>");
                        collect_math_text(e, out);
                        out.push_str("</sup>");
                    } else if e.local() == "sub" {
                        out.push_str("<sub>");
                        collect_math_text(e, out);
                        out.push_str("</sub>");
                    } else {
                        collect_math_text(e, out);
                    }
                }
                XmlNode::Text(_) | XmlNode::CData(_) => {}
                _ => {}
            }
        }
    }
    collect_math_text(el, out);
    out.push_str("</");
    out.push_str(tag);
    out.push('>');
}

fn emit_drawing(ctx: &mut RenderCtx<'_>, el: &XmlElement, seg: &mut ParaSegment) {
    let boxes = find_txbx_content(el);
    if !boxes.is_empty() {
        for tb in boxes {
            seg.hoisted.push(render_textbox_html(ctx, tb));
        }
        return;
    }
    let out = &mut seg.html;
    if let Some(embed) = find_blip_embed(el) {
        if let Some(data_url) = ctx.image_data_url(&embed) {
            let (mut w, mut h) = find_extent_pt(el);
            if let Some(wp) = w {
                if wp > ctx.content_width_pt && ctx.content_width_pt > 20.0 {
                    let ratio = ctx.content_width_pt / wp;
                    w = Some(ctx.content_width_pt);
                    h = h.map(|hv| hv * ratio);
                }
            }
            out.push_str(r#"<img src=""#);
            out.push_str(&data_url);
            out.push('"');
            if let Some(descr) = find_descr(el) {
                out.push_str(r#" alt=""#);
                esc_attr(&descr, out);
                out.push('"');
            } else {
                out.push_str(r#" alt="""#);
            }
            if w.is_some() || h.is_some() {
                out.push_str(r#" style=""#);
                if let Some(wp) = w {
                    out.push_str(&format!("width: {}pt; ", fmt_pt(wp)));
                }
                if let Some(hp) = h {
                    out.push_str(&format!("height: {}pt; ", fmt_pt(hp)));
                }
                out.push_str(r#"max-width: 100%;""#);
            }
            out.push_str(" />");
        }
    }
}

fn emit_pict(ctx: &mut RenderCtx<'_>, el: &XmlElement, seg: &mut ParaSegment) {
    let boxes = find_txbx_content(el);
    if !boxes.is_empty() {
        for tb in boxes {
            seg.hoisted.push(render_textbox_html(ctx, tb));
        }
        return;
    }
    let out = &mut seg.html;
    fn find_imagedata(node: &XmlElement) -> Option<(String, Option<String>)> {
        if node.local() == "imagedata" {
            let rid = node
                .get_attr("r:id")
                .or_else(|| node.get_attr("id"))
                .or_else(|| {
                    node.attrs
                        .iter()
                        .find(|(k, _)| k.ends_with(":id"))
                        .map(|(_, v)| v.as_str())
                })
                .map(String::from);
            if let Some(id) = rid {
                return Some((id, None));
            }
        }
        let st = node.get_attr("style").map(String::from);
        for c in node.child_elements() {
            if let Some((id, inner_st)) = find_imagedata(c) {
                return Some((id, inner_st.or_else(|| st.clone())));
            }
        }
        None
    }
    if let Some((rid, style_opt)) = find_imagedata(el) {
        if let Some(data_url) = ctx.image_data_url(&rid) {
            out.push_str(r#"<img src=""#);
            out.push_str(&data_url);
            out.push_str(r#"" alt="""#);
            if let Some(st) = style_opt {
                let mut w = parse_vml_dim_pt(&st, "width");
                let mut h = parse_vml_dim_pt(&st, "height");
                if let Some(wp) = w {
                    if wp > ctx.content_width_pt && ctx.content_width_pt > 20.0 {
                        let ratio = ctx.content_width_pt / wp;
                        w = Some(ctx.content_width_pt);
                        h = h.map(|hv| hv * ratio);
                    }
                }
                if w.is_some() || h.is_some() {
                    out.push_str(r#" style=""#);
                    if let Some(wp) = w {
                        out.push_str(&format!("width: {}pt; ", fmt_pt(wp)));
                    }
                    if let Some(hp) = h {
                        out.push_str(&format!("height: {}pt; ", fmt_pt(hp)));
                    }
                    out.push_str(r#"max-width: 100%;""#);
                }
            }
            out.push_str(" />");
        }
    }
}

/// Emit paragraph inline children, returning `Vec<ParaSegment>` split segments whenever an explicit
/// hard page break (`<w:br w:type="page"/>`) is encountered inside the paragraph.
pub fn emit_para_inlines(
    ctx: &mut RenderCtx<'_>,
    p: &XmlElement,
    base_run: &RunStyle,
) -> Vec<ParaSegment> {
    let mut segments: Vec<ParaSegment> = vec![ParaSegment::default()];
    let mut field_stack: Vec<FieldFrame> = Vec::new();
    let mut cur_field_open = false;

    fn close_field_span(cur_field_open: &mut bool, buf: &mut String) {
        if *cur_field_open {
            buf.push_str("</span>");
            *cur_field_open = false;
        }
    }

    fn walk_inline(
        ctx: &mut RenderCtx<'_>,
        container: &XmlElement,
        base_run: &RunStyle,
        field_stack: &mut Vec<FieldFrame>,
        cur_field_open: &mut bool,
        segments: &mut Vec<ParaSegment>,
    ) {
        for node in &container.children {
            let XmlNode::Element(el) = node else {
                continue;
            };
            match el.local() {
                "pPr" | "rPr" | "sdtPr" | "sdtEndPr" | "customXmlPr" | "smartTagPr"
                | "fldData" | "bookmarkStart" | "bookmarkEnd" | "commentRangeStart"
                | "commentRangeEnd" | "proofErr" | "permStart" | "permEnd"
                | "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart"
                | "moveToRangeEnd" | "customXmlInsRangeStart" | "customXmlInsRangeEnd"
                | "customXmlDelRangeStart" | "customXmlDelRangeEnd"
                | "customXmlMoveFromRangeStart" | "customXmlMoveFromRangeEnd"
                | "customXmlMoveToRangeStart" | "customXmlMoveToRangeEnd" => {}
                "AlternateContent" => {
                    let choice = el.first_child("Choice");
                    let fallback = el.first_child("Fallback");
                    if let Some(ch) = choice {
                        if element_has_textbox_or_drawing(ch) {
                            walk_inline(ctx, ch, base_run, field_stack, cur_field_open, segments);
                            continue;
                        }
                    }
                    if let Some(fb) = fallback {
                        walk_inline(ctx, fb, base_run, field_stack, cur_field_open, segments);
                    }
                }
                "hyperlink" => {
                    segments.last_mut().unwrap().html.push_str("<a>");
                    walk_inline(ctx, el, base_run, field_stack, cur_field_open, segments);
                    segments.last_mut().unwrap().html.push_str("</a>");
                }
                "sdt" => {
                    if let Some(sc) = el.first_child("sdtContent") {
                        walk_inline(ctx, sc, base_run, field_stack, cur_field_open, segments);
                    }
                }
                "fldSimple" => {
                    let instr = el.get_w_attr("instr").unwrap_or("");
                    let (kind, fmt) = parse_field_instr(instr);
                    if let Some(k) = kind {
                        let buf = &mut segments.last_mut().unwrap().html;
                        buf.push_str(r#"<span data-field=""#);
                        esc_attr(&k, buf);
                        buf.push('"');
                        if let Some(f) = fmt {
                            buf.push_str(r#" data-field-format=""#);
                            esc_attr(&f, buf);
                            buf.push('"');
                        }
                        buf.push('>');
                        walk_inline(ctx, el, base_run, field_stack, cur_field_open, segments);
                        segments.last_mut().unwrap().html.push_str("</span>");
                    } else {
                        walk_inline(ctx, el, base_run, field_stack, cur_field_open, segments);
                    }
                }
                "oMath" => {
                    emit_math(el, false, &mut segments.last_mut().unwrap().html);
                }
                "oMathPara" => {
                    let mut m = String::new();
                    emit_math(el, true, &mut m);
                    segments.last_mut().unwrap().hoisted.push(m);
                }
                "r" => {
                    let (rstyle_id, run_style) = ctx.styles.resolve_run(base_run, el.first_child("rPr"));
                    let hidden = run_style.is_hidden();
                    let mut text_buf = String::new();
                    let flush_text = |ctx: &mut RenderCtx<'_>,
                                      text_buf: &mut String,
                                      buf: &mut String| {
                        if !text_buf.is_empty() && !hidden {
                            emit_styled_span(ctx, rstyle_id.as_deref(), &run_style, text_buf, buf);
                        }
                        text_buf.clear();
                    };

                    for child in &el.children {
                        let XmlNode::Element(rc) = child else {
                            continue;
                        };
                        match rc.local() {
                            "rPr" | "lastRenderedPageBreak" => {}
                            "fldChar" => {
                                flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                                match rc.get_w_attr("fldCharType").unwrap_or("") {
                                    "begin" => {
                                        field_stack.push(FieldFrame {
                                            in_result: false,
                                            instr: String::new(),
                                            emitted_kind: None,
                                            emitted_format: None,
                                        });
                                    }
                                    "separate" => {
                                        if let Some(frame) = field_stack.last_mut() {
                                            frame.in_result = true;
                                            let (k, f) = parse_field_instr(&frame.instr);
                                            frame.emitted_kind = k.clone();
                                            frame.emitted_format = f.clone();
                                            if let Some(kind) = k {
                                                let buf = &mut segments.last_mut().unwrap().html;
                                                buf.push_str(r#"<span data-field=""#);
                                                esc_attr(&kind, buf);
                                                buf.push('"');
                                                if let Some(fmt) = f {
                                                    buf.push_str(r#" data-field-format=""#);
                                                    esc_attr(&fmt, buf);
                                                    buf.push('"');
                                                }
                                                buf.push('>');
                                                *cur_field_open = true;
                                            }
                                        }
                                    }
                                    "end" => {
                                        if let Some(frame) = field_stack.pop() {
                                            if frame.emitted_kind.is_some() {
                                                close_field_span(cur_field_open, &mut segments.last_mut().unwrap().html);
                                            }
                                        }
                                    }
                                    _ => {}
                                }
                            }
                            "instrText" | "delInstrText" => {
                                if let Some(frame) = field_stack.last_mut() {
                                    if !frame.in_result {
                                        frame.instr.push_str(&rc.text_content());
                                    }
                                }
                            }
                            "t" | "delText" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr {
                                    text_buf.push_str(&rc.text_content());
                                }
                            }
                            "tab" | "ptab" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr && !hidden {
                                    flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                                    let cls = ctx.css.class_for("span", "r", run_style.to_css_decls());
                                    let buf = &mut segments.last_mut().unwrap().html;
                                    let align = rc.get_w_attr("alignment").unwrap_or("left");
                                    buf.push_str(r#"<span data-docx-tab=""#);
                                    esc_attr(align, buf);
                                    buf.push_str(r#"" data-docx-tab-width="0.500""#);
                                    if let Some(leader) = rc.get_w_attr("leader") {
                                        if leader != "none" {
                                            buf.push_str(r#" data-docx-tab-leader=""#);
                                            esc_attr(leader, buf);
                                            buf.push('"');
                                        }
                                    }
                                    buf.push_str(r#" class=""#);
                                    if let Some(rsid) = rstyle_id.as_deref() {
                                        buf.push_str("docx-");
                                        buf.push_str(&sanitize_class_token(rsid));
                                        buf.push(' ');
                                    }
                                    buf.push_str(&cls);
                                    buf.push_str(r#"">&emsp;</span>"#);
                                }
                            }
                            "noBreakHyphen" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr {
                                    text_buf.push('\u{2011}');
                                }
                            }
                            "softHyphen" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr {
                                    text_buf.push('\u{00AD}');
                                }
                            }
                            "br" | "cr" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr {
                                    flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                                    if rc.get_w_attr("type") == Some("page") {
                                        segments.push(ParaSegment::default());
                                    } else if !hidden {
                                        segments.last_mut().unwrap().html.push_str("<br />");
                                    }
                                }
                            }
                            "pgNum" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr && !hidden {
                                    flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                                    segments
                                        .last_mut()
                                        .unwrap()
                                        .html
                                        .push_str(r#"<span data-legacy-page-number="true" data-field="PAGE">1</span>"#);
                                }
                            }
                            "footnoteReference" => {
                                if !hidden {
                                    flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                                    if let Some(id) = rc.get_w_attr("id") {
                                        let disp = ctx.footnote_display.get(id).copied().unwrap_or(1);
                                        let cls = ctx.css.class_for("a", "r", run_style.to_css_decls());
                                        let buf = &mut segments.last_mut().unwrap().html;
                                        buf.push_str(r#"<a class="footnote-ref "#);
                                        buf.push_str(&cls);
                                        buf.push_str(r#"" data-footnote-id=""#);
                                        esc_attr(id, buf);
                                        buf.push_str(&format!(r#""><sup>{disp}</sup></a>"#));
                                    }
                                }
                            }
                            "endnoteReference" => {
                                if !hidden {
                                    flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                                    if let Some(id) = rc.get_w_attr("id") {
                                        let disp = ctx.endnote_display.get(id).copied().unwrap_or(1);
                                        let cls = ctx.css.class_for("a", "r", run_style.to_css_decls());
                                        let buf = &mut segments.last_mut().unwrap().html;
                                        buf.push_str(r#"<a class="endnote-ref "#);
                                        buf.push_str(&cls);
                                        buf.push_str(r#"" data-endnote-number=""#);
                                        buf.push_str(&disp.to_string());
                                        buf.push_str(&format!(r#""><sup>{disp}</sup></a>"#));
                                    }
                                }
                            }
                            "drawing" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr && !hidden {
                                    flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                                    emit_drawing(ctx, rc, segments.last_mut().unwrap());
                                }
                            }
                            "pict" | "object" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr && !hidden {
                                    flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                                    emit_pict(ctx, rc, segments.last_mut().unwrap());
                                }
                            }
                            "AlternateContent" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr && !hidden {
                                    flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                                    let choice = rc.first_child("Choice");
                                    let fallback = rc.first_child("Fallback");
                                    let pick = if let Some(ch) = choice {
                                        if element_has_textbox_or_drawing(ch) {
                                            Some(ch)
                                        } else {
                                            fallback.or(Some(ch))
                                        }
                                    } else {
                                        fallback
                                    };
                                    if let Some(picked) = pick {
                                        for sub in picked.child_elements() {
                                            match sub.local() {
                                                "drawing" => emit_drawing(ctx, sub, segments.last_mut().unwrap()),
                                                "pict" | "object" => emit_pict(ctx, sub, segments.last_mut().unwrap()),
                                                _ => walk_inline(ctx, sub, base_run, field_stack, cur_field_open, segments),
                                            }
                                        }
                                    }
                                }
                            }
                            "sym" => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr {
                                    if let Some(ch_hex) = rc.get_w_attr("char") {
                                        if let Ok(code) = u32::from_str_radix(ch_hex, 16) {
                                            if code == 0xF0B7 || code == 0xB7 {
                                                text_buf.push('•');
                                            } else if let Some(c) = char::from_u32(code) {
                                                if code < 0xF000 {
                                                    text_buf.push(c);
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                            "footnoteRef" | "endnoteRef" | "separator" | "continuationSeparator" => {}
                            _ => {
                                let in_instr = field_stack.iter().any(|f| !f.in_result);
                                if !in_instr {
                                    let t = rc.text_content();
                                    if !t.is_empty() {
                                        text_buf.push_str(&t);
                                    }
                                }
                            }
                        }
                    }
                    flush_text(ctx, &mut text_buf, &mut segments.last_mut().unwrap().html);
                }
                _ => {
                    // Never drop words silently: recurse through unknown wrappers.
                    walk_inline(ctx, el, base_run, field_stack, cur_field_open, segments);
                }
            }
        }
    }

    walk_inline(ctx, p, base_run, &mut field_stack, &mut cur_field_open, &mut segments);
    close_field_span(&mut cur_field_open, &mut segments.last_mut().unwrap().html);
    segments
}
