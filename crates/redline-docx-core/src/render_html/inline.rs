//! Paragraph inline content rendering: runs, fields, tabs, breaks, images, text boxes, math, links.

use crate::package::{resolve_target, DocxPackage};
use crate::render_html::base64::encode_base64;
use crate::render_html::numbering::NumberingState;
use crate::render_html::styles::{
    esc_attr, esc_html, fmt_pt, sanitize_class_token, CssRegistry, RenderStyles, RunStyle, TabStop,
};
use crate::xml_tree::{XmlElement, XmlNode};
use std::collections::BTreeMap;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum BreakBefore {
    #[default]
    None,
    Page,
    Column,
}

/// A paragraph segment between explicit hard page/column breaks, plus any block-level
/// elements (text boxes, display math) hoisted outside `<p>` for valid HTML5.
#[derive(Debug, Default)]
pub struct ParaSegment {
    pub html: String,
    pub hoisted: Vec<String>,
    pub break_before: BreakBefore,
    pub max_run_font_pt: f64,
}

/// Paragraph tab-stop layout context passed into `emit_para_inlines`.
pub struct TabLayout<'a> {
    pub stops: &'a [TabStop],
    pub left_indent_pt: f64,
    pub first_indent_pt: f64,
    pub start_x_pt: f64,
    pub content_width_pt: f64,
}

/// Active field state while scanning `w:fldChar` sequences within a paragraph.
#[derive(Debug, Clone)]
struct FieldFrame {
    in_result: bool,
    interleaved: bool,
    instr: String,
    emitted_kind: Option<String>,
    emitted_format: Option<String>,
}

#[derive(Clone, Copy)]
pub struct NoteDisplayMaps<'a> {
    pub footnotes: &'a BTreeMap<String, usize>,
    pub endnotes: &'a BTreeMap<String, usize>,
    pub footnote_fmt: &'a str,
    pub endnote_fmt: &'a str,
}

pub struct RenderCtx<'a> {
    pub pkg: &'a DocxPackage,
    pub styles: &'a RenderStyles,
    pub numbering_template: &'a NumberingState,
    pub css: &'a mut CssRegistry,
    pub footnote_display: &'a BTreeMap<String, usize>,
    pub endnote_display: &'a BTreeMap<String, usize>,
    pub footnote_fmt: &'a str,
    pub endnote_fmt: &'a str,
    pub default_tab_stop_pt: f64,
    /// When rendering inside a footnote/endnote body: `(kind, display_label, emitted)`.
    pub active_note_marker: Option<(&'static str, String, bool)>,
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
            footnote_fmt: notes.footnote_fmt,
            endnote_fmt: notes.endnote_fmt,
            default_tab_stop_pt: 36.0,
            active_note_marker: None,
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

pub(crate) fn emit_math(el: &XmlElement, is_block: bool, out: &mut String) {
    out.push_str(if is_block {
        r#"<span data-docx-math="true" class="docx-math docx-math-block">"#
    } else {
        r#"<span data-docx-math="true" class="docx-math">"#
    });
    fn collect_math_text(node: &XmlElement, out: &mut String) {
        for ch in &node.children {
            match ch {
                XmlNode::Element(e) => {
                    if e.local() == "t" {
                        esc_html(&e.text_content(), out);
                    } else if e.local() == "br" {
                        out.push_str("<br />");
                    } else if e.local() == "f" {
                        out.push_str(r#"<span class="docx-math-frac"><span class="docx-math-num">"#);
                        if let Some(num) = e.first_child("num") {
                            collect_math_text(num, out);
                        }
                        out.push_str(r#"</span><span class="docx-math-den">"#);
                        if let Some(den) = e.first_child("den") {
                            collect_math_text(den, out);
                        }
                        out.push_str("</span></span>");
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
    out.push_str("</span>");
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

/// Scan `w:fldChar` events in document order to flag `begin` frames that are interleaved
/// (e.g. `begin, begin, separate, separate, end, end`) rather than strictly nested.
fn detect_interleaved_begins(root: &XmlElement) -> Vec<bool> {
    let mut flags: Vec<bool> = Vec::new();
    let mut stack: Vec<(usize, bool)> = Vec::new();
    fn walk(el: &XmlElement, flags: &mut Vec<bool>, stack: &mut Vec<(usize, bool)>) {
        if el.local() == "fldChar" {
            match el.get_w_attr("fldCharType").unwrap_or("") {
                "begin" => {
                    let idx = flags.len();
                    flags.push(false);
                    stack.push((idx, false));
                }
                "separate" => {
                    if let Some((top_idx, true)) = stack.last().copied() {
                        if let Some((outer_idx, in_res)) = stack.iter_mut().rev().find(|(_, r)| !*r) {
                            *in_res = true;
                            flags[*outer_idx] = true;
                            flags[top_idx] = true;
                        }
                    } else if let Some((_, in_res)) = stack.last_mut() {
                        *in_res = true;
                    }
                }
                "end" => {
                    stack.pop();
                }
                _ => {}
            }
            return;
        }
        for child in &el.children {
            if let XmlNode::Element(sub) = child {
                walk(sub, flags, stack);
            }
        }
    }
    walk(root, &mut flags, &mut stack);
    flags
}

pub fn format_note_marker_html(kind: &str, label: &str, run_cls: Option<&str>) -> String {
    let mut s = String::with_capacity(96);
    if kind == "endnote" {
        s.push_str(r#"<span class="endnote-number"#);
        if let Some(c) = run_cls {
            s.push(' ');
            s.push_str(c);
        }
        s.push_str(r#"" data-endnote-number="true" data-note-run="true"><span>"#);
    } else {
        s.push_str(r#"<span class="footnote-number"#);
        if let Some(c) = run_cls {
            s.push(' ');
            s.push_str(c);
        }
        s.push_str(r#"" data-note-run="true"><span>"#);
    }
    esc_html(label, &mut s);
    s.push_str("</span></span>");
    s
}

fn map_sym_char(font: &str, raw_code: u32) -> (String, bool) {
    let low = raw_code & 0xFF;
    let fl = font.trim().to_ascii_lowercase();
    let is_wingdings = fl == "wingdings" || fl == "wingdings 2" || fl == "wingdings 3";
    let is_symbol = fl == "symbol";
    let mapped = if fl == "wingdings 2" {
        match low {
            0x50 | 0x52 => Some('✓'),
            0x4F | 0x51 | 0x53 => Some('✗'),
            0xA3 => Some('☐'),
            0x54 => Some('☒'),
            0x55 => Some('☑'),
            0xA2 => Some('•'),
            0xA0 | 0xA4 | 0xA5 | 0xA6 | 0xA7 => Some('▪'),
            _ => None,
        }
    } else if fl == "wingdings 3" {
        match low {
            0x67 | 0x70 | 0x80 | 0xAE => Some('→'),
            0x66 | 0x6F | 0x7F | 0xAC => Some('←'),
            0x68 | 0x71 | 0x81 | 0xAD => Some('↑'),
            0x69 | 0x72 | 0x82 | 0xAF => Some('↓'),
            0x7D | 0x83 => Some('▸'),
            0x7C => Some('◂'),
            0x7E => Some('▾'),
            0x7B => Some('▴'),
            _ => None,
        }
    } else if is_wingdings {
        match low {
            0xFE => Some('☑'),
            0xFD => Some('☒'),
            0xFC => Some('✓'),
            0xFB => Some('✗'),
            0xA8 | 0x6F => Some('☐'),
            0x6C | 0x9F | 0xB7 => Some('●'),
            0x6D | 0x6E | 0xA7 | 0xA0 => Some('▪'),
            0x70 | 0x71 | 0x75 | 0x76 => Some('◆'),
            0x77 | 0x78 => Some('❖'),
            0x72 | 0x73 => Some('▲'),
            0x74 => Some('▼'),
            0xD8 | 0xE0 | 0xE8 | 0xF0 | 0xAE => Some('→'),
            0xD7 | 0xDF | 0xE7 | 0xEF | 0xAC => Some('←'),
            0xD9 | 0xE1 | 0xE9 | 0xF1 | 0xAD => Some('↑'),
            0xDA | 0xE2 | 0xEA | 0xF2 | 0xAF => Some('↓'),
            0xF3 | 0xF4 => Some('↔'),
            0x2B => Some('✉'),
            0x28 | 0x29 => Some('☎'),
            0x36 => Some('★'),
            0x4A => Some('☺'),
            0x4B => Some('😐'),
            0x4C => Some('☹'),
            0x2D | 0x96 => Some('–'),
            0x97 => Some('—'),
            _ => None,
        }
    } else if is_symbol {
        match low {
            0xB7 => Some('•'),
            0x6F => Some('◦'),
            0x2D => Some('−'),
            0xA3 => Some('≤'),
            0xB3 => Some('≥'),
            0xB1 => Some('±'),
            0xB4 => Some('×'),
            0xB8 => Some('÷'),
            0xB9 => Some('≠'),
            0xBB => Some('≈'),
            0xB0 => Some('°'),
            0xAC => Some('←'),
            0xAD => Some('↑'),
            0xAE => Some('→'),
            0xAF => Some('↓'),
            0xAB => Some('↔'),
            0xD2 | 0xE2 => Some('®'),
            0xD3 | 0xE3 => Some('©'),
            0xD4 | 0xE4 => Some('™'),
            0xA7 => Some('♣'),
            0xA8 => Some('♦'),
            0xA9 => Some('♥'),
            0xAA => Some('♠'),
            0xBE => Some('—'),
            0xC4 => Some('⊗'),
            0xC5 => Some('⊕'),
            0xA5 => Some('∞'),
            0xD6 => Some('√'),
            _ => None,
        }
    } else if fl == "webdings" {
        match low {
            0x61 => Some('✓'),
            0x72 => Some('✗'),
            0x63 | 0x67 => Some('▪'),
            0x3D => Some('●'),
            0x34 | 0x38 => Some('→'),
            0x33 | 0x37 => Some('←'),
            0x35 => Some('↑'),
            0x36 => Some('↓'),
            _ => None,
        }
    } else {
        match low {
            0xB7 => Some('•'),
            _ => None,
        }
    };
    if let Some(ch) = mapped {
        return (ch.to_string(), true);
    }
    if raw_code >= 0xF000 {
        ("□".to_string(), true)
    } else if let Some(ch) = char::from_u32(raw_code) {
        (ch.to_string(), true)
    } else {
        ("□".to_string(), true)
    }
}

pub fn approx_text_width_pt(text: &str, font_size_pt: f64) -> f64 {
    approx_text_width_pt_styled(text, font_size_pt, false)
}

pub fn approx_text_width_pt_styled(text: &str, font_size_pt: f64, bold: bool) -> f64 {
    let sz = font_size_pt.max(1.0);
    let mut units = 0.0;
    for ch in text.chars() {
        units += match ch {
            'i' | 'l' | 'I' | '!' | '|' | '.' | ',' | ':' | ';' | '\'' | '`' => 0.27,
            'f' | 'j' | 'r' | 't' | ' ' | '-' | '(' | ')' | '[' | ']' => 0.28,
            'm' | 'w' | 'M' | 'W' | 'Q' | 'G' | 'O' => 0.82,
            c if c.is_ascii_uppercase() => 0.70,
            c if c.is_ascii_digit() => 0.56,
            _ => 0.55,
        };
    }
    if bold {
        units *= 1.08;
    }
    units * sz
}

/// Fast pre-check so visible paragraphs can resolve list numbering before `emit_para_inlines`
/// without advancing counters for fully-vanished paragraphs.
pub fn is_para_fully_vanished(
    styles: &RenderStyles,
    p: &XmlElement,
    base_run: &RunStyle,
    mark_rs: &RunStyle,
) -> bool {
    if !mark_rs.is_hidden() {
        return false;
    }
    fn has_visible_content(
        styles: &RenderStyles,
        el: &XmlElement,
        base_run: &RunStyle,
    ) -> bool {
        for node in &el.children {
            let XmlNode::Element(c) = node else {
                continue;
            };
            match c.local() {
                "pPr" | "rPr" | "sdtPr" | "sdtEndPr" | "customXmlPr" | "smartTagPr"
                | "fldData" | "bookmarkStart" | "bookmarkEnd" | "commentRangeStart"
                | "commentRangeEnd" | "proofErr" | "permStart" | "permEnd"
                | "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart"
                | "moveToRangeEnd" | "customXmlInsRangeStart" | "customXmlInsRangeEnd"
                | "customXmlDelRangeStart" | "customXmlDelRangeEnd"
                | "customXmlMoveFromRangeStart" | "customXmlMoveFromRangeEnd"
                | "customXmlMoveToRangeStart" | "customXmlMoveToRangeEnd" => {}
                "r" => {
                    let (_, rs) = styles.resolve_run(base_run, c.first_child("rPr"));
                    if !rs.is_hidden() {
                        for rc in c.child_elements() {
                            match rc.local() {
                                "rPr" | "lastRenderedPageBreak" | "fldChar" | "instrText"
                                | "delInstrText" | "footnoteRef" | "endnoteRef" => {}
                                "t" | "delText" => {
                                    if !rc.text_content().is_empty() {
                                        return true;
                                    }
                                }
                                _ => return true,
                            }
                        }
                    }
                }
                "oMath" | "oMathPara" => return true,
                "sdt" => {
                    if let Some(sc) = c.first_child("sdtContent") {
                        if has_visible_content(styles, sc, base_run) {
                            return true;
                        }
                    }
                }
                _ => {
                    if has_visible_content(styles, c, base_run) {
                        return true;
                    }
                }
            }
        }
        false
    }
    !has_visible_content(styles, p, base_run)
}

#[derive(Debug, Clone)]
struct PendingTab {
    token: String,
    is_ptab: bool,
    ptab_align: String,
    ptab_leader: Option<String>,
    /// Text width accumulated BEFORE this tab on the current line (since line start or previous tab).
    w_before_pt: f64,
    /// Estimated text width following this tab up to next tab / line break / segment end.
    w_after_pt: f64,
    /// Estimated width before first decimal point ('.') after this tab, for decimal alignment.
    w_after_dec_pt: f64,
    line_idx: usize,
    font_pt: f64,
    run_cls: String,
}

fn resolve_segment_tabs(
    seg: &mut ParaSegment,
    tabs: &[PendingTab],
    layout: &TabLayout<'_>,
    default_tab_stop_pt: f64,
) {
    if tabs.is_empty() {
        return;
    }
    let def_stop = if default_tab_stop_pt > 1.0 {
        default_tab_stop_pt
    } else {
        36.0
    };
    let mut cur_x = layout.start_x_pt;
    let mut cur_line = 0usize;
    let mut resolved = Vec::with_capacity(tabs.len());

    let find_next_stop = |x: f64, line_idx: usize| -> (String, f64, Option<String>) {
        // Hanging-indent stop acts as an implicit left stop on the first line when before left indent.
        let hanging_stop = if line_idx == 0 && layout.first_indent_pt < -0.5 && x < layout.left_indent_pt - 0.5 {
            Some(layout.left_indent_pt)
        } else {
            None
        };
        let explicit = layout
            .stops
            .iter()
            .find(|s| s.pos_pt > x + 0.5)
            .map(|s| (s.align.clone(), s.pos_pt, s.leader.clone()));
        match (hanging_stop, explicit) {
            (Some(hs), Some((_al, pos, _ld))) if hs <= pos + 0.5 => ("left".to_string(), hs, None),
            (Some(hs), None) => ("left".to_string(), hs, None),
            (_, Some(exp)) => exp,
            (None, None) => {
                let next_k = ((x / def_stop) + 1e-6).floor() + 1.0;
                ("left".to_string(), (next_k * def_stop).max(x + 6.0), None)
            }
        }
    };

    for t in tabs {
        if t.line_idx != cur_line {
            cur_line = t.line_idx;
            cur_x = layout.left_indent_pt;
        }
        cur_x += t.w_before_pt;
        let (align, target_pos, leader) = if t.is_ptab {
            let max_x = layout.content_width_pt.max(cur_x + 12.0);
            let pos = match t.ptab_align.as_str() {
                "center" => (layout.left_indent_pt + max_x) / 2.0,
                "right" => max_x,
                _ => max_x,
            };
            (t.ptab_align.clone(), pos, t.ptab_leader.clone())
        } else {
            find_next_stop(cur_x, cur_line)
        };
        let max_x = layout.content_width_pt.max(cur_x + 4.0);
        let eff_target = if matches!(align.as_str(), "right" | "end" | "center" | "decimal") {
            target_pos.min(max_x)
        } else {
            target_pos
        };
        let raw_gap = match align.as_str() {
            "right" | "end" => eff_target - cur_x - t.w_after_pt - ((cur_x + t.w_after_pt) * 0.06 + 4.0),
            "center" => eff_target - cur_x - (t.w_after_pt * 0.5) - (t.w_after_pt * 0.04 + 2.0),
            "decimal" => eff_target - cur_x - t.w_after_dec_pt - (t.w_after_dec_pt * 0.04 + 2.0),
            _ => eff_target - cur_x,
        };
        let max_gap = (layout.content_width_pt - cur_x - t.w_after_pt).max(t.font_pt * 0.25);
        let gap_pt = raw_gap.max(t.font_pt * 0.25).min(max_gap);
        cur_x += gap_pt;

        let leader_css = match leader.as_deref() {
            Some("dot") => "; border-bottom: 1px dotted currentColor",
            Some("hyphen") | Some("middleDot") => "; border-bottom: 1px dashed currentColor",
            Some("underscore") | Some("heavy") => "; border-bottom: 1px solid currentColor",
            _ => "",
        };
        let leader_attr = match leader.as_deref() {
            Some(l) if l != "none" => format!(r#" data-docx-tab-leader="{}""#, {
                let mut e = String::new();
                esc_attr(l, &mut e);
                e
            }),
            _ => String::new(),
        };
        let mut align_esc = String::new();
        esc_attr(&align, &mut align_esc);
        let width_in = gap_pt / 72.0;
        let replacement = format!(
            r#"<span style="display: inline-flex; align-items: baseline; text-indent: 0; width: {}pt" class="{}"><span data-docx-tab="{align_esc}" data-docx-tab-width="{width_in:.3}"{leader_attr} style="width: 100%; height: 0{leader_css}"></span></span>"#,
            fmt_pt(gap_pt),
            t.run_cls,
        );
        resolved.push((t.token.as_str(), replacement));
    }

    for (tok, repl) in resolved {
        if let Some(pos) = seg.html.find(tok) {
            seg.html.replace_range(pos..pos + tok.len(), &repl);
        }
    }
}

struct InlineWalkState<'a> {
    field_stack: Vec<FieldFrame>,
    cur_field_open: bool,
    interleaved_flags: &'a [bool],
    begin_cursor: usize,
    seg_tabs: Vec<Vec<PendingTab>>,
    cur_chunk_w: f64,
    cur_chunk_dec_w: Option<f64>,
    cur_line_idx: usize,
    next_tab_id: usize,
}

impl<'a> InlineWalkState<'a> {
    fn close_pending_tab_after(&mut self) {
        if let Some(tabs) = self.seg_tabs.last_mut() {
            if let Some(last) = tabs.last_mut() {
                last.w_after_pt = self.cur_chunk_w;
                last.w_after_dec_w_set(self.cur_chunk_dec_w.unwrap_or(self.cur_chunk_w));
            }
        }
    }

    fn record_text(&mut self, text: &str, font_pt: f64, bold: bool) {
        if self.cur_chunk_dec_w.is_none() {
            if let Some(idx) = text.find('.') {
                self.cur_chunk_dec_w = Some(
                    self.cur_chunk_w + approx_text_width_pt_styled(&text[..idx], font_pt, bold),
                );
            }
        }
        self.cur_chunk_w += approx_text_width_pt_styled(text, font_pt, bold);
    }

    fn reset_line(&mut self) {
        self.close_pending_tab_after();
        self.cur_chunk_w = 0.0;
        self.cur_chunk_dec_w = None;
        self.cur_line_idx += 1;
    }

    fn push_segment(&mut self, segments: &mut Vec<ParaSegment>, break_before: BreakBefore) {
        self.close_pending_tab_after();
        self.cur_chunk_w = 0.0;
        self.cur_chunk_dec_w = None;
        self.cur_line_idx = 0;
        segments.push(ParaSegment {
            break_before,
            ..ParaSegment::default()
        });
        self.seg_tabs.push(Vec::new());
    }
}

impl PendingTab {
    fn w_after_dec_w_set(&mut self, v: f64) {
        self.w_after_dec_pt = v;
    }
}

/// Emit paragraph inline children, returning `Vec<ParaSegment>` split segments whenever an explicit
/// hard page break (`<w:br w:type="page"/>`) or column break (`<w:br w:type="column"/>`) is encountered.
pub fn emit_para_inlines(
    ctx: &mut RenderCtx<'_>,
    p: &XmlElement,
    base_run: &RunStyle,
    tab_layout: &TabLayout<'_>,
) -> Vec<ParaSegment> {
    let mut segments: Vec<ParaSegment> = vec![ParaSegment::default()];
    let interleaved_flags = detect_interleaved_begins(p);
    let mut st = InlineWalkState {
        field_stack: Vec::new(),
        cur_field_open: false,
        interleaved_flags: &interleaved_flags,
        begin_cursor: 0,
        seg_tabs: vec![Vec::new()],
        cur_chunk_w: 0.0,
        cur_chunk_dec_w: None,
        cur_line_idx: 0,
        next_tab_id: 0,
    };

    fn close_field_span(cur_field_open: &mut bool, buf: &mut String) {
        if *cur_field_open {
            buf.push_str("</span>");
            *cur_field_open = false;
        }
    }

    fn is_in_instr(field_stack: &[FieldFrame]) -> bool {
        field_stack.iter().any(|f| !f.in_result && !f.interleaved)
            || field_stack.last().is_some_and(|f| !f.in_result)
    }

    fn walk_inline(
        ctx: &mut RenderCtx<'_>,
        container: &XmlElement,
        base_run: &RunStyle,
        st: &mut InlineWalkState<'_>,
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
                            walk_inline(ctx, ch, base_run, st, segments);
                            continue;
                        }
                    }
                    if let Some(fb) = fallback {
                        walk_inline(ctx, fb, base_run, st, segments);
                    }
                }
                "hyperlink" => {
                    segments.last_mut().unwrap().html.push_str("<a>");
                    walk_inline(ctx, el, base_run, st, segments);
                    segments.last_mut().unwrap().html.push_str("</a>");
                }
                "sdt" => {
                    if let Some(sc) = el.first_child("sdtContent") {
                        walk_inline(ctx, sc, base_run, st, segments);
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
                        walk_inline(ctx, el, base_run, st, segments);
                        segments.last_mut().unwrap().html.push_str("</span>");
                    } else {
                        walk_inline(ctx, el, base_run, st, segments);
                    }
                }
                "oMath" => {
                    emit_math(el, false, &mut segments.last_mut().unwrap().html);
                }
                "oMathPara" => {
                    emit_math(el, true, &mut segments.last_mut().unwrap().html);
                }
                "r" => {
                    let (rstyle_id, run_style) = ctx.styles.resolve_run(base_run, el.first_child("rPr"));
                    let hidden = run_style.is_hidden();
                    let run_font_pt = run_style.font_size_pt.unwrap_or(10.0);
                    let mut text_buf = String::new();
                    let flush_text = |ctx: &mut RenderCtx<'_>,
                                      st: &mut InlineWalkState<'_>,
                                      text_buf: &mut String,
                                      seg: &mut ParaSegment| {
                        if !text_buf.is_empty() && !hidden {
                            st.record_text(text_buf, run_font_pt, run_style.bold == Some(true));
                            if run_font_pt > seg.max_run_font_pt {
                                seg.max_run_font_pt = run_font_pt;
                            }
                            emit_styled_span(ctx, rstyle_id.as_deref(), &run_style, text_buf, &mut seg.html);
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
                                flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                match rc.get_w_attr("fldCharType").unwrap_or("") {
                                    "begin" => {
                                        let is_inter = st.interleaved_flags.get(st.begin_cursor).copied().unwrap_or(false);
                                        st.begin_cursor += 1;
                                        st.field_stack.push(FieldFrame {
                                            in_result: false,
                                            interleaved: is_inter,
                                            instr: String::new(),
                                            emitted_kind: None,
                                            emitted_format: None,
                                        });
                                    }
                                    "separate" => {
                                        if let Some(frame) = st.field_stack.iter_mut().rev().find(|f| !f.in_result) {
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
                                                st.cur_field_open = true;
                                            }
                                        }
                                    }
                                    "end" => {
                                        if let Some(frame) = st.field_stack.pop() {
                                            if frame.emitted_kind.is_some() {
                                                close_field_span(&mut st.cur_field_open, &mut segments.last_mut().unwrap().html);
                                            } else if !frame.in_result {
                                                let (k, f) = parse_field_instr(&frame.instr);
                                                if let Some(kind) = k {
                                                    if matches!(kind.as_str(), "PAGE" | "NUMPAGES" | "SECTIONPAGES") {
                                                        let buf = &mut segments.last_mut().unwrap().html;
                                                        buf.push_str(r#"<span data-field=""#);
                                                        esc_attr(&kind, buf);
                                                        buf.push('"');
                                                        if let Some(fmt) = f {
                                                            buf.push_str(r#" data-field-format=""#);
                                                            esc_attr(&fmt, buf);
                                                            buf.push('"');
                                                        }
                                                        buf.push_str("></span>");
                                                    }
                                                }
                                            }
                                        }
                                    }
                                    _ => {}
                                }
                            }
                            "instrText" | "delInstrText" => {
                                if let Some(frame) = st.field_stack.last_mut() {
                                    if !frame.in_result {
                                        frame.instr.push_str(&rc.text_content());
                                    }
                                }
                            }
                            "t" | "delText" => {
                                if !is_in_instr(&st.field_stack) {
                                    text_buf.push_str(&rc.text_content());
                                }
                            }
                            "tab" | "ptab" => {
                                if !is_in_instr(&st.field_stack) && !hidden {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    st.close_pending_tab_after();
                                    let is_ptab = rc.local() == "ptab";
                                    let ptab_align = rc.get_w_attr("alignment").unwrap_or("left").to_string();
                                    let ptab_leader = rc
                                        .get_w_attr("leader")
                                        .filter(|l| *l != "none")
                                        .map(String::from);
                                    let cls = ctx.css.class_for("span", "r", run_style.to_css_decls());
                                    let token = format!("\u{E000}T{}\u{E001}", st.next_tab_id);
                                    st.next_tab_id += 1;
                                    segments.last_mut().unwrap().html.push_str(&token);
                                    st.seg_tabs.last_mut().unwrap().push(PendingTab {
                                        token,
                                        is_ptab,
                                        ptab_align,
                                        ptab_leader,
                                        w_before_pt: st.cur_chunk_w,
                                        w_after_pt: 0.0,
                                        w_after_dec_pt: 0.0,
                                        line_idx: st.cur_line_idx,
                                        font_pt: run_font_pt,
                                        run_cls: cls,
                                    });
                                    st.cur_chunk_w = 0.0;
                                    st.cur_chunk_dec_w = None;
                                }
                            }
                            "noBreakHyphen" => {
                                if !is_in_instr(&st.field_stack) {
                                    text_buf.push('\u{2011}');
                                }
                            }
                            "softHyphen" => {
                                if !is_in_instr(&st.field_stack) {
                                    text_buf.push('\u{00AD}');
                                }
                            }
                            "br" | "cr" => {
                                if !is_in_instr(&st.field_stack) {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    match rc.get_w_attr("type") {
                                        Some("page") => st.push_segment(segments, BreakBefore::Page),
                                        Some("column") => st.push_segment(segments, BreakBefore::Column),
                                        _ if !hidden => {
                                            segments.last_mut().unwrap().html.push_str("<br />");
                                            st.reset_line();
                                        }
                                        _ => {}
                                    }
                                }
                            }
                            "pgNum" => {
                                if !is_in_instr(&st.field_stack) && !hidden {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    st.record_text("1", run_font_pt, run_style.bold == Some(true));
                                    segments
                                        .last_mut()
                                        .unwrap()
                                        .html
                                        .push_str(r#"<span data-legacy-page-number="true" data-field="PAGE">1</span>"#);
                                }
                            }
                            "footnoteReference" => {
                                if !hidden {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    if let Some(id) = rc.get_w_attr("id") {
                                        let disp = ctx.footnote_display.get(id).copied().unwrap_or(1);
                                        let label = crate::render_html::numbering::format_num(disp as i64, ctx.footnote_fmt);
                                        let cls = ctx.css.class_for("a", "r", run_style.to_css_decls());
                                        let buf = &mut segments.last_mut().unwrap().html;
                                        buf.push_str(r#"<a class="footnote-ref "#);
                                        buf.push_str(&cls);
                                        buf.push_str(r#"" data-footnote-id=""#);
                                        esc_attr(id, buf);
                                        buf.push_str(r#""><sup>"#);
                                        esc_html(&label, buf);
                                        buf.push_str("</sup></a>");
                                    }
                                }
                            }
                            "endnoteReference" => {
                                if !hidden {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    if let Some(id) = rc.get_w_attr("id") {
                                        let disp = ctx.endnote_display.get(id).copied().unwrap_or(1);
                                        let label = crate::render_html::numbering::format_num(disp as i64, ctx.endnote_fmt);
                                        let cls = ctx.css.class_for("a", "r", run_style.to_css_decls());
                                        let buf = &mut segments.last_mut().unwrap().html;
                                        buf.push_str(r#"<a class="endnote-ref "#);
                                        buf.push_str(&cls);
                                        buf.push_str(r#"" data-endnote-number=""#);
                                        esc_attr(&label, buf);
                                        buf.push_str(r#""><sup>"#);
                                        esc_html(&label, buf);
                                        buf.push_str("</sup></a>");
                                    }
                                }
                            }
                            "drawing" => {
                                if !is_in_instr(&st.field_stack) && !hidden {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    emit_drawing(ctx, rc, segments.last_mut().unwrap());
                                }
                            }
                            "pict" | "object" => {
                                if !is_in_instr(&st.field_stack) && !hidden {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    emit_pict(ctx, rc, segments.last_mut().unwrap());
                                }
                            }
                            "AlternateContent" => {
                                if !is_in_instr(&st.field_stack) && !hidden {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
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
                                                _ => walk_inline(ctx, sub, base_run, st, segments),
                                            }
                                        }
                                    }
                                }
                            }
                            "sym" => {
                                if !is_in_instr(&st.field_stack) && !hidden {
                                    if let Some(ch_hex) = rc.get_w_attr("char") {
                                        if let Ok(code) = u32::from_str_radix(ch_hex.trim(), 16) {
                                            flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                            let sym_font = rc.get_w_attr("font").unwrap_or("");
                                            let (mapped, _) = map_sym_char(sym_font, code);
                                            st.record_text(&mapped, run_font_pt, run_style.bold == Some(true));
                                            let seg = segments.last_mut().unwrap();
                                            if run_font_pt > seg.max_run_font_pt {
                                                seg.max_run_font_pt = run_font_pt;
                                            }
                                            let cls = ctx.css.class_for("span", "r", run_style.to_css_decls());
                                            let buf = &mut seg.html;
                                            buf.push_str(r#"<span data-docx-symbol="true" class=""#);
                                            if let Some(rsid) = rstyle_id.as_deref() {
                                                buf.push_str("docx-");
                                                buf.push_str(&sanitize_class_token(rsid));
                                                buf.push(' ');
                                            }
                                            buf.push_str(&cls);
                                            buf.push_str(r#"">"#);
                                            esc_html(&mapped, buf);
                                            buf.push_str("</span>");
                                        }
                                    }
                                }
                            }
                            "footnoteRef" => {
                                let label_opt = ctx.active_note_marker.as_mut().and_then(|(kind, label, emitted)| {
                                    if *kind == "footnote" && !*emitted {
                                        *emitted = true;
                                        Some(label.clone())
                                    } else {
                                        None
                                    }
                                });
                                if let Some(label) = label_opt {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    let cls = ctx.css.class_for("span", "r", run_style.to_css_decls());
                                    let marker_html = format_note_marker_html("footnote", &label, Some(&cls));
                                    segments.last_mut().unwrap().html.push_str(&marker_html);
                                }
                            }
                            "endnoteRef" => {
                                let label_opt = ctx.active_note_marker.as_mut().and_then(|(kind, label, emitted)| {
                                    if *kind == "endnote" && !*emitted {
                                        *emitted = true;
                                        Some(label.clone())
                                    } else {
                                        None
                                    }
                                });
                                if let Some(label) = label_opt {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    let cls = ctx.css.class_for("span", "r", run_style.to_css_decls());
                                    let marker_html = format_note_marker_html("endnote", &label, Some(&cls));
                                    segments.last_mut().unwrap().html.push_str(&marker_html);
                                }
                            }
                            "separator" | "continuationSeparator" => {}
                            _ => {
                                if !is_in_instr(&st.field_stack) {
                                    let t = rc.text_content();
                                    if !t.is_empty() {
                                        text_buf.push_str(&t);
                                    }
                                }
                            }
                        }
                    }
                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                }
                _ => {
                    // Never drop words silently: recurse through unknown wrappers.
                    walk_inline(ctx, el, base_run, st, segments);
                }
            }
        }
    }

    walk_inline(ctx, p, base_run, &mut st, &mut segments);
    st.close_pending_tab_after();
    close_field_span(&mut st.cur_field_open, &mut segments.last_mut().unwrap().html);

    let default_tab = ctx.default_tab_stop_pt;
    for (seg, tabs) in segments.iter_mut().zip(st.seg_tabs.iter()) {
        resolve_segment_tabs(seg, tabs, tab_layout, default_tab);
    }
    segments
}
