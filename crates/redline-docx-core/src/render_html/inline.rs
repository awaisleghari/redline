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
/// elements (text boxes, display math, floating anchors) hoisted outside `<p>` for valid HTML5.
#[derive(Debug, Default)]
pub struct ParaSegment {
    pub html: String,
    pub hoisted_before: Vec<String>,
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

#[derive(Debug, Clone)]
enum FormFieldData {
    Checkbox { checked: bool },
    Dropdown { value: String },
}

/// Active field state while scanning `w:fldChar` sequences within a paragraph.
#[derive(Debug, Clone)]
struct FieldFrame {
    in_result: bool,
    interleaved: bool,
    instr: String,
    emitted_kind: Option<String>,
    emitted_format: Option<String>,
    form_field: Option<FormFieldData>,
    ff_rstyle_id: Option<String>,
    ff_run_style: Option<RunStyle>,
    has_result_text: bool,
}

#[derive(Debug, Clone)]
pub enum NoteLabel {
    Auto { num: i64, label: String },
    Custom,
}

#[derive(Clone, Copy)]
pub struct NoteDisplayMaps<'a> {
    pub footnotes: &'a BTreeMap<String, NoteLabel>,
    pub endnotes: &'a BTreeMap<String, NoteLabel>,
}

pub struct RenderCtx<'a> {
    pub pkg: &'a DocxPackage,
    pub styles: &'a RenderStyles,
    pub numbering_template: &'a NumberingState,
    pub css: &'a mut CssRegistry,
    pub footnote_display: &'a BTreeMap<String, NoteLabel>,
    pub endnote_display: &'a BTreeMap<String, NoteLabel>,
    pub default_tab_stop_pt: f64,
    /// When rendering inside a footnote/endnote body: `(kind, display_label, emitted)`.
    pub active_note_marker: Option<(&'static str, String, bool)>,
    pub rels_map: BTreeMap<String, String>,
    pub media_cache: BTreeMap<String, String>,
    pub content_width_pt: f64,
    pub content_height_pt: f64,
    pub page_width_pt: f64,
    pub page_height_pt: f64,
    pub margin_left_pt: f64,
    pub margin_right_pt: f64,
    pub margin_top_pt: f64,
    pub margin_bottom_pt: f64,
    pub header_dist_pt: f64,
    pub footer_dist_pt: f64,
    pub in_hf: bool,
    pub hf_kind: Option<&'static str>,
    pub in_textbox_anchor: bool,
    pub is_multi_column: bool,
    pub cell_bg_color: Option<String>,
    pub box_bg_color: Option<String>,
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
            default_tab_stop_pt: 36.0,
            active_note_marker: None,
            rels_map,
            media_cache: BTreeMap::new(),
            content_width_pt,
            content_height_pt: 648.0,
            page_width_pt: 612.0,
            page_height_pt: 792.0,
            margin_left_pt: 72.0,
            margin_right_pt: 72.0,
            margin_top_pt: 72.0,
            margin_bottom_pt: 72.0,
            header_dist_pt: 36.0,
            footer_dist_pt: 36.0,
            in_hf: false,
            hf_kind: None,
            in_textbox_anchor: false,
            is_multi_column: false,
            cell_bg_color: None,
            box_bg_color: None,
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

#[derive(Debug, Clone, Default)]
struct TextBoxVisual {
    bg_color: Option<String>,
    border_css: Option<String>,
    padding_css: Option<String>,
    no_wrap: bool,
}

fn parse_a_color(parent: &XmlElement, theme: &crate::render_html::styles::Theme) -> Option<String> {
    if let Some(srgb) = parent.first_child("srgbClr") {
        if let Some(v) = srgb.get_attr("val") {
            if v.len() == 6 && v.bytes().all(|b| b.is_ascii_hexdigit()) {
                return Some(apply_color_mods(v.to_ascii_uppercase(), srgb));
            }
        }
    }
    if let Some(sc) = parent.first_child("schemeClr") {
        if let Some(v) = sc.get_attr("val") {
            if let Some(base) = theme.resolve_color(v) {
                return Some(apply_color_mods(base, sc));
            }
        }
    }
    None
}

fn apply_color_mods(hex: String, color_el: &XmlElement) -> String {
    let Ok(r0) = u8::from_str_radix(&hex[0..2], 16) else { return hex };
    let Ok(g0) = u8::from_str_radix(&hex[2..4], 16) else { return hex };
    let Ok(b0) = u8::from_str_radix(&hex[4..6], 16) else { return hex };
    let (mut r, mut g, mut b) = (r0 as f64, g0 as f64, b0 as f64);
    for ch in color_el.child_elements() {
        let val = ch
            .get_attr("val")
            .and_then(|s| s.parse::<f64>().ok())
            .map(|v| v / 100000.0);
        let Some(v) = val else { continue };
        match ch.local() {
            "tint" => {
                r = r + (255.0 - r) * (1.0 - v);
                g = g + (255.0 - g) * (1.0 - v);
                b = b + (255.0 - b) * (1.0 - v);
            }
            "shade" => {
                r *= v;
                g *= v;
                b *= v;
            }
            "lumMod" => {
                r *= v;
                g *= v;
                b *= v;
            }
            "lumOff" => {
                r += 255.0 * v;
                g += 255.0 * v;
                b += 255.0 * v;
            }
            _ => {}
        }
    }
    format!(
        "{:02X}{:02X}{:02X}",
        r.round().clamp(0.0, 255.0) as u8,
        g.round().clamp(0.0, 255.0) as u8,
        b.round().clamp(0.0, 255.0) as u8,
    )
}

fn normalize_vml_color(raw: &str) -> Option<String> {
    let s = raw.trim();
    if s.is_empty() || s.eq_ignore_ascii_case("none") || s.eq_ignore_ascii_case("transparent") {
        return None;
    }
    // Strip optional Word color token suffixes like "white [3201]"
    let first = s.split_whitespace().next().unwrap_or(s);
    if let Some(hex) = first.strip_prefix('#') {
        if hex.len() == 6 && hex.bytes().all(|b| b.is_ascii_hexdigit()) {
            return Some(hex.to_ascii_uppercase());
        }
        if hex.len() == 3 && hex.bytes().all(|b| b.is_ascii_hexdigit()) {
            let mut out = String::with_capacity(6);
            for ch in hex.chars() {
                out.push(ch);
                out.push(ch);
            }
            return Some(out.to_ascii_uppercase());
        }
    }
    if first.len() == 6 && first.bytes().all(|b| b.is_ascii_hexdigit()) {
        return Some(first.to_ascii_uppercase());
    }
    match first.to_ascii_lowercase().as_str() {
        "black" => Some("000000".to_string()),
        "white" => Some("FFFFFF".to_string()),
        "red" => Some("FF0000".to_string()),
        "green" => Some("008000".to_string()),
        "blue" => Some("0000FF".to_string()),
        "yellow" => Some("FFFF00".to_string()),
        "navy" => Some("000080".to_string()),
        "gray" | "grey" => Some("808080".to_string()),
        "silver" => Some("C0C0C0".to_string()),
        "teal" => Some("008080".to_string()),
        "maroon" => Some("800000".to_string()),
        "purple" => Some("800080".to_string()),
        "orange" => Some("FFA500".to_string()),
        _ => None,
    }
}

fn extract_dml_shape_visual(
    wsp: &XmlElement,
    theme: &crate::render_html::styles::Theme,
) -> TextBoxVisual {
    let mut vis = TextBoxVisual::default();
    let sp_pr = wsp.first_child("spPr");
    let style_el = wsp.first_child("style");
    let mut explicit_no_fill = false;
    let mut explicit_no_line = false;

    if let Some(sp) = sp_pr {
        if sp.first_child("noFill").is_some() {
            explicit_no_fill = true;
        } else if let Some(sf) = sp.first_child("solidFill") {
            vis.bg_color = parse_a_color(sf, theme);
        } else if let Some(gf) = sp.first_child("gradFill") {
            if let Some(gs) = gf
                .first_child("gsLst")
                .and_then(|lst| lst.first_child("gs"))
            {
                vis.bg_color = parse_a_color(gs, theme);
            }
        }
        if let Some(ln) = sp.first_child("ln") {
            if ln.first_child("noFill").is_some() {
                explicit_no_line = true;
            } else {
                let w_pt = ln
                    .get_attr("w")
                    .and_then(emu_to_pt)
                    .unwrap_or(0.75)
                    .max(0.5);
                let col = ln
                    .first_child("solidFill")
                    .and_then(|sf| parse_a_color(sf, theme))
                    .unwrap_or_else(|| "000000".to_string());
                let dash = ln
                    .first_child("prstDash")
                    .and_then(|d| d.get_attr("val"))
                    .map(|v| match v {
                        "dot" | "sysDot" => "dotted",
                        "dash" | "lgDash" | "dashDot" | "lgDashDot" | "sysDash" => "dashed",
                        _ => "solid",
                    })
                    .unwrap_or("solid");
                vis.border_css = Some(format!("{}pt {dash} #{col}", fmt_pt(w_pt)));
            }
        }
    }
    if vis.bg_color.is_none() && !explicit_no_fill {
        if let Some(fr) = style_el.and_then(|s| s.first_child("fillRef")) {
            let idx = fr.get_attr("idx").unwrap_or("0");
            if idx != "0" {
                vis.bg_color = parse_a_color(fr, theme);
            }
        }
    }
    if vis.border_css.is_none() && !explicit_no_line {
        if let Some(lr) = style_el.and_then(|s| s.first_child("lnRef")) {
            let idx = lr.get_attr("idx").unwrap_or("0");
            if idx != "0" {
                if let Some(col) = parse_a_color(lr, theme) {
                    vis.border_css = Some(format!("0.75pt solid #{col}"));
                }
            }
        }
    }
    if let Some(bp) = wsp.first_child("bodyPr") {
        let l = bp.get_attr("lIns").and_then(emu_to_pt);
        let t = bp.get_attr("tIns").and_then(emu_to_pt);
        let r = bp.get_attr("rIns").and_then(emu_to_pt);
        let b = bp.get_attr("bIns").and_then(emu_to_pt);
        if l.is_some() || t.is_some() || r.is_some() || b.is_some() {
            vis.padding_css = Some(format!(
                "{}pt {}pt {}pt {}pt",
                fmt_pt(t.unwrap_or(3.6).max(0.0)),
                fmt_pt(r.unwrap_or(7.2).max(0.0)),
                fmt_pt(b.unwrap_or(3.6).max(0.0)),
                fmt_pt(l.unwrap_or(7.2).max(0.0)),
            ));
        }
        if bp
            .get_attr("wrap")
            .is_some_and(|w| w.eq_ignore_ascii_case("none"))
        {
            vis.no_wrap = true;
        }
    }
    vis
}

fn extract_vml_shape_visual(shape: &XmlElement) -> TextBoxVisual {
    let mut vis = TextBoxVisual::default();
    let filled_off = shape
        .get_attr("filled")
        .is_some_and(|v| matches!(v.to_ascii_lowercase().as_str(), "f" | "false" | "0"));
    if !filled_off {
        if let Some(fc) = shape.get_attr("fillcolor").and_then(normalize_vml_color) {
            vis.bg_color = Some(fc);
        } else if let Some(fill_el) = shape.first_child("fill") {
            let on = fill_el
                .get_attr("on")
                .is_none_or(|v| !matches!(v.to_ascii_lowercase().as_str(), "f" | "false" | "0"));
            if on {
                if let Some(fc) = fill_el.get_attr("color").and_then(normalize_vml_color) {
                    vis.bg_color = Some(fc);
                }
            }
        }
    }
    let stroked_off = shape
        .get_attr("stroked")
        .is_some_and(|v| matches!(v.to_ascii_lowercase().as_str(), "f" | "false" | "0"));
    if !stroked_off {
        let sc = shape
            .get_attr("strokecolor")
            .and_then(normalize_vml_color)
            .or_else(|| {
                shape
                    .first_child("stroke")
                    .and_then(|s| s.get_attr("color"))
                    .and_then(normalize_vml_color)
            });
        if let Some(col) = sc {
            let w_pt = shape
                .get_attr("strokeweight")
                .and_then(|s| parse_vml_dim_pt(&format!("w:{s}"), "w"))
                .unwrap_or(0.75)
                .max(0.5);
            vis.border_css = Some(format!("{}pt solid #{col}", fmt_pt(w_pt)));
        }
    }
    vis
}

#[derive(Debug, Clone, Copy)]
struct GrpXfrm {
    scale_x: f64,
    scale_y: f64,
    off_x_pt: f64,
    off_y_pt: f64,
    ch_off_x: f64,
    ch_off_y: f64,
}

impl Default for GrpXfrm {
    fn default() -> Self {
        Self {
            scale_x: 1.0 / 12700.0,
            scale_y: 1.0 / 12700.0,
            off_x_pt: 0.0,
            off_y_pt: 0.0,
            ch_off_x: 0.0,
            ch_off_y: 0.0,
        }
    }
}

impl GrpXfrm {
    fn child(&self, grp_sp_pr: Option<&XmlElement>) -> Self {
        let Some(xfrm) = grp_sp_pr.and_then(|p| p.first_child("xfrm")) else {
            return *self;
        };
        let off = xfrm.first_child("off");
        let ext = xfrm.first_child("ext");
        let ch_off = xfrm.first_child("chOff");
        let ch_ext = xfrm.first_child("chExt");
        let ox = off.and_then(|e| e.get_attr("x")).and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);
        let oy = off.and_then(|e| e.get_attr("y")).and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);
        let ex = ext.and_then(|e| e.get_attr("cx")).and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);
        let ey = ext.and_then(|e| e.get_attr("cy")).and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);
        let cox = ch_off.and_then(|e| e.get_attr("x")).and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);
        let coy = ch_off.and_then(|e| e.get_attr("y")).and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);
        let cex = ch_ext.and_then(|e| e.get_attr("cx")).and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);
        let cey = ch_ext.and_then(|e| e.get_attr("cy")).and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);

        let mapped_x = self.off_x_pt + (ox - self.ch_off_x) * self.scale_x;
        let mapped_y = self.off_y_pt + (oy - self.ch_off_y) * self.scale_y;
        let sx = if ex > 0.0 && cex > 0.0 {
            self.scale_x * (ex / cex)
        } else {
            self.scale_x
        };
        let sy = if ey > 0.0 && cey > 0.0 {
            self.scale_y * (ey / cey)
        } else {
            self.scale_y
        };
        Self {
            scale_x: sx,
            scale_y: sy,
            off_x_pt: mapped_x,
            off_y_pt: mapped_y,
            ch_off_x: cox,
            ch_off_y: coy,
        }
    }

    fn rect_pt(&self, sp_pr: Option<&XmlElement>) -> (Option<f64>, Option<f64>, Option<f64>, Option<f64>) {
        let Some(xfrm) = sp_pr.and_then(|p| p.first_child("xfrm")) else {
            return (None, None, None, None);
        };
        let off = xfrm.first_child("off");
        let ext = xfrm.first_child("ext");
        let x = off
            .and_then(|e| e.get_attr("x"))
            .and_then(|s| s.parse::<f64>().ok())
            .map(|v| self.off_x_pt + (v - self.ch_off_x) * self.scale_x);
        let y = off
            .and_then(|e| e.get_attr("y"))
            .and_then(|s| s.parse::<f64>().ok())
            .map(|v| self.off_y_pt + (v - self.ch_off_y) * self.scale_y);
        let w = ext
            .and_then(|e| e.get_attr("cx"))
            .and_then(|s| s.parse::<f64>().ok())
            .filter(|&v| v > 0.0)
            .map(|v| v * self.scale_x);
        let h = ext
            .and_then(|e| e.get_attr("cy"))
            .and_then(|s| s.parse::<f64>().ok())
            .filter(|&v| v > 0.0)
            .map(|v| v * self.scale_y);
        (x, y, w, h)
    }
}

struct PicEntry {
    embed: String,
    descr: Option<String>,
    x_pt: Option<f64>,
    y_pt: Option<f64>,
    w_pt: Option<f64>,
    h_pt: Option<f64>,
}

struct TxbxEntry<'a> {
    txbx: &'a XmlElement,
    visual: TextBoxVisual,
    has_text: bool,
    x_pt: Option<f64>,
    y_pt: Option<f64>,
    w_pt: Option<f64>,
    h_pt: Option<f64>,
}

fn find_blip_attr(el: &XmlElement) -> Option<String> {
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
        if let Some(found) = find_blip_attr(c) {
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

fn collect_drawing_items<'a>(
    node: &'a XmlElement,
    xfrm: GrpXfrm,
    in_group: bool,
    theme: &crate::render_html::styles::Theme,
    pics: &mut Vec<PicEntry>,
    txbxs: &mut Vec<TxbxEntry<'a>>,
    group_frame: &mut Option<TextBoxVisual>,
) {
    match node.local() {
        "AlternateContent" => {
            if let Some(choice) = node.first_child("Choice") {
                if element_has_textbox_or_drawing(choice) {
                    collect_drawing_items(choice, xfrm, in_group, theme, pics, txbxs, group_frame);
                    return;
                }
            }
            if let Some(fb) = node.first_child("Fallback") {
                collect_drawing_items(fb, xfrm, in_group, theme, pics, txbxs, group_frame);
            }
        }
        "wgp" | "grpSp" => {
            let child_xfrm = xfrm.child(node.first_child("grpSpPr"));
            for c in node.child_elements() {
                collect_drawing_items(c, child_xfrm, true, theme, pics, txbxs, group_frame);
            }
        }
        "pic" => {
            if let Some(embed) = find_blip_attr(node) {
                let (x_pt, y_pt, w_pt, h_pt) = xfrm.rect_pt(node.first_child("spPr"));
                pics.push(PicEntry {
                    embed,
                    descr: find_descr(node),
                    x_pt,
                    y_pt,
                    w_pt,
                    h_pt,
                });
            }
        }
        "wsp" => {
            let vis = extract_dml_shape_visual(node, theme);
            let (x_pt, y_pt, w_pt, h_pt) = xfrm.rect_pt(node.first_child("spPr"));
            let mut found_txbx = false;
            if let Some(txbx_wrap) = node.first_child("txbx") {
                if let Some(tc) = txbx_wrap.first_child("txbxContent") {
                    let has_text = element_has_textbox_content(tc);
                    if in_group && !has_text && group_frame.is_none() && (vis.bg_color.is_some() || vis.border_css.is_some()) {
                        *group_frame = Some(vis.clone());
                    }
                    txbxs.push(TxbxEntry {
                        txbx: tc,
                        visual: vis.clone(),
                        has_text,
                        x_pt,
                        y_pt,
                        w_pt,
                        h_pt,
                    });
                    found_txbx = true;
                }
            }
            if !found_txbx {
                if let Some(embed) = node
                    .first_child("spPr")
                    .and_then(|sp| sp.first_child("blipFill"))
                    .and_then(find_blip_attr)
                {
                    pics.push(PicEntry {
                        embed,
                        descr: find_descr(node),
                        x_pt,
                        y_pt,
                        w_pt,
                        h_pt,
                    });
                } else if in_group && group_frame.is_none() && (vis.bg_color.is_some() || vis.border_css.is_some()) {
                    *group_frame = Some(vis);
                }
            }
        }
        "txbxContent" => {
            let has_text = element_has_textbox_content(node);
            txbxs.push(TxbxEntry {
                txbx: node,
                visual: TextBoxVisual::default(),
                has_text,
                x_pt: None,
                y_pt: None,
                w_pt: None,
                h_pt: None,
            });
        }
        _ => {
            for c in node.child_elements() {
                collect_drawing_items(c, xfrm, in_group, theme, pics, txbxs, group_frame);
            }
        }
    }
}

fn element_has_textbox_content(el: &XmlElement) -> bool {
    if !el.word_text().trim().is_empty() {
        return true;
    }
    fn has_non_text_content(node: &XmlElement) -> bool {
        if matches!(
            node.local(),
            "pPr" | "rPr" | "tblPr" | "tcPr" | "trPr" | "sectPr" | "tabs"
        ) {
            return false;
        }
        if matches!(
            node.local(),
            "tab" | "ptab" | "sym" | "fldChar" | "drawing" | "pict"
        ) {
            return true;
        }
        node.child_elements().any(has_non_text_content)
    }
    has_non_text_content(el)
}

fn element_has_textbox_or_drawing(el: &XmlElement) -> bool {
    matches!(el.local(), "txbxContent" | "drawing" | "pict" | "imagedata" | "blip")
        || el.child_elements().any(element_has_textbox_or_drawing)
}

pub(crate) fn emit_styled_span_with_bg(
    ctx: &mut RenderCtx<'_>,
    rstyle_id: Option<&str>,
    run_style: &RunStyle,
    parent_bg: Option<&str>,
    text: &str,
    out: &mut String,
) {
    if text.is_empty() {
        return;
    }
    let decls = run_style.to_css_decls_with_bg(parent_bg);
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

fn txbx_has_table(el: &XmlElement) -> bool {
    el.local() == "tbl" || el.child_elements().any(txbx_has_table)
}

fn render_textbox_html(
    ctx: &mut RenderCtx<'_>,
    txbx: &XmlElement,
    visual: &TextBoxVisual,
    inline_span: bool,
) -> String {
    let mut decls = vec!["display: block".to_string(), "box-sizing: border-box".to_string()];
    if let Some(bg) = &visual.bg_color {
        decls.push(format!("background-color: #{bg}"));
    }
    if let Some(bdr) = &visual.border_css {
        decls.push(format!("border: {bdr}"));
    }
    if let Some(pad) = &visual.padding_css {
        decls.push(format!("padding: {pad}"));
    }
    if visual.no_wrap {
        decls.push("white-space: nowrap".to_string());
    }
    let tag = if inline_span { "span" } else { "div" };
    let nowrap_cls = if visual.no_wrap {
        " docx-textbox-nowrap"
    } else {
        ""
    };
    let mut tb = if decls.len() > 2 {
        let cls = ctx.css.class_for(tag, "tb", decls.join("; "));
        format!(r#"<{tag} data-docx-textbox="true" class="docx-textbox{nowrap_cls} {cls}">"#)
    } else {
        format!(r#"<{tag} data-docx-textbox="true" class="docx-textbox{nowrap_cls}">"#)
    };
    let saved_box_bg = ctx.box_bg_color.clone();
    let saved_in_tb_anchor = ctx.in_textbox_anchor;
    if visual.bg_color.is_some() {
        ctx.box_bg_color = visual.bg_color.clone();
    }
    if inline_span {
        ctx.in_textbox_anchor = true;
    }
    for child in txbx.child_elements() {
        (ctx.render_block_fn)(ctx, child, &mut tb);
    }
    ctx.in_textbox_anchor = saved_in_tb_anchor;
    ctx.box_bg_color = saved_box_bg;
    tb.push_str(&format!("</{tag}>"));
    tb
}

fn math_val(el: &XmlElement) -> Option<&str> {
    el.get_attr("m:val")
        .or_else(|| el.get_attr("val"))
        .or_else(|| el.attrs.iter().find(|(k, _)| k.ends_with(":val")).map(|(_, v)| v.as_str()))
}

fn math_bool_on(el: &XmlElement) -> bool {
    match math_val(el) {
        Some(v) => !matches!(v.to_ascii_lowercase().as_str(), "0" | "false" | "off"),
        None => true,
    }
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
                XmlNode::Element(e) => match e.local() {
                    "dPr" | "radPr" | "naryPr" | "fPr" | "sSubPr" | "sSupPr" | "sSubSupPr"
                    | "ctrlPr" | "rPr" | "mPr" | "eqArrPr" | "accPr" | "barPr" | "boxPr"
                    | "funcPr" | "groupChrPr" | "limLowPr" | "limUppPr" | "phantPr" => {}
                    "t" => esc_html(&e.text_content(), out),
                    "br" => out.push_str("<br />"),
                    "f" => {
                        out.push_str(r#"<span class="docx-math-frac"><span class="docx-math-num">"#);
                        if let Some(num) = e.first_child("num") {
                            collect_math_text(num, out);
                        }
                        out.push_str(r#"</span><span class="docx-math-den">"#);
                        if let Some(den) = e.first_child("den") {
                            collect_math_text(den, out);
                        }
                        out.push_str("</span></span>");
                    }
                    "d" => {
                        let dpr = e.first_child("dPr");
                        let beg = dpr
                            .and_then(|p| p.first_child("begChr"))
                            .and_then(math_val)
                            .unwrap_or("(");
                        let end = dpr
                            .and_then(|p| p.first_child("endChr"))
                            .and_then(math_val)
                            .unwrap_or(")");
                        let sep = dpr
                            .and_then(|p| p.first_child("sepChr"))
                            .and_then(math_val)
                            .unwrap_or("|");
                        if !beg.is_empty() {
                            out.push_str(r#"<span class="docx-math-delim">"#);
                            esc_html(beg, out);
                            out.push_str("</span>");
                        }
                        let mut first = true;
                        for arg in e.child_elements().filter(|c| c.local() == "e") {
                            if !first && !sep.is_empty() {
                                out.push_str(r#"<span class="docx-math-sep">"#);
                                esc_html(sep, out);
                                out.push_str("</span>");
                            }
                            first = false;
                            collect_math_text(arg, out);
                        }
                        if !end.is_empty() {
                            out.push_str(r#"<span class="docx-math-delim">"#);
                            esc_html(end, out);
                            out.push_str("</span>");
                        }
                    }
                    "rad" => {
                        let deg_hide = e
                            .first_child("radPr")
                            .and_then(|p| p.first_child("degHide"))
                            .is_some_and(math_bool_on);
                        if !deg_hide {
                            if let Some(deg) = e.first_child("deg") {
                                let mut deg_html = String::new();
                                collect_math_text(deg, &mut deg_html);
                                if !deg_html.is_empty() {
                                    out.push_str(r#"<sup class="docx-math-deg">"#);
                                    out.push_str(&deg_html);
                                    out.push_str("</sup>");
                                }
                            }
                        }
                        out.push_str(r#"<span class="docx-math-rad">√</span><span class="docx-math-radicand">"#);
                        if let Some(arg) = e.first_child("e") {
                            collect_math_text(arg, out);
                        }
                        out.push_str("</span>");
                    }
                    "nary" => {
                        let npr = e.first_child("naryPr");
                        let chr = npr
                            .and_then(|p| p.first_child("chr"))
                            .and_then(math_val)
                            .filter(|s| !s.is_empty())
                            .unwrap_or("∫");
                        let sub_hide = npr
                            .and_then(|p| p.first_child("subHide"))
                            .is_some_and(math_bool_on);
                        let sup_hide = npr
                            .and_then(|p| p.first_child("supHide"))
                            .is_some_and(math_bool_on);
                        out.push_str(r#"<span class="docx-math-nary">"#);
                        esc_html(chr, out);
                        out.push_str("</span>");
                        if !sub_hide {
                            if let Some(sub) = e.first_child("sub") {
                                let mut sub_html = String::new();
                                collect_math_text(sub, &mut sub_html);
                                if !sub_html.is_empty() {
                                    out.push_str("<sub>");
                                    out.push_str(&sub_html);
                                    out.push_str("</sub>");
                                }
                            }
                        }
                        if !sup_hide {
                            if let Some(sup) = e.first_child("sup") {
                                let mut sup_html = String::new();
                                collect_math_text(sup, &mut sup_html);
                                if !sup_html.is_empty() {
                                    out.push_str("<sup>");
                                    out.push_str(&sup_html);
                                    out.push_str("</sup>");
                                }
                            }
                        }
                        if let Some(arg) = e.first_child("e") {
                            collect_math_text(arg, out);
                        }
                    }
                    "sup" => {
                        out.push_str("<sup>");
                        collect_math_text(e, out);
                        out.push_str("</sup>");
                    }
                    "sub" => {
                        out.push_str("<sub>");
                        collect_math_text(e, out);
                        out.push_str("</sub>");
                    }
                    _ => collect_math_text(e, out),
                },
                XmlNode::Text(_) | XmlNode::CData(_) => {}
                _ => {}
            }
        }
    }
    collect_math_text(el, out);
    out.push_str("</span>");
}

fn emit_img_tag(
    ctx: &mut RenderCtx<'_>,
    pic: &PicEntry,
    fallback_w: Option<f64>,
    fallback_h: Option<f64>,
    extra_style: &str,
    out: &mut String,
) -> bool {
    let Some(data_url) = ctx.image_data_url(&pic.embed) else {
        return false;
    };
    let mut w = pic.w_pt.or(fallback_w);
    let mut h = pic.h_pt.or(fallback_h);
    if extra_style.is_empty() {
        if let Some(wp) = w {
            if wp > ctx.content_width_pt && ctx.content_width_pt > 20.0 {
                let ratio = ctx.content_width_pt / wp;
                w = Some(ctx.content_width_pt);
                h = h.map(|hv| hv * ratio);
            }
        }
    }
    out.push_str(r#"<img src=""#);
    out.push_str(&data_url);
    out.push('"');
    if let Some(descr) = &pic.descr {
        out.push_str(r#" alt=""#);
        esc_attr(descr, out);
        out.push('"');
    } else {
        out.push_str(r#" alt="""#);
    }
    if w.is_some() || h.is_some() || !extra_style.is_empty() {
        out.push_str(r#" style=""#);
        if !extra_style.is_empty() {
            out.push_str(extra_style);
        }
        if let Some(wp) = w {
            out.push_str(&format!("width: {}pt; ", fmt_pt(wp)));
        }
        if let Some(hp) = h {
            out.push_str(&format!("height: {}pt; ", fmt_pt(hp)));
        }
        if extra_style.is_empty() {
            out.push_str("max-width: 100%;");
        }
        out.push('"');
    }
    out.push_str(" />");
    true
}

/// Find a `<wp:positionH>` / `<wp:positionV>` child, looking through `<mc:AlternateContent>` if wrapped.
fn find_anchor_pos_el<'a>(anc: &'a XmlElement, name: &str) -> Option<&'a XmlElement> {
    if let Some(el) = anc.first_child(name) {
        return Some(el);
    }
    for c in anc.child_elements() {
        if c.local() == "AlternateContent" {
            if let Some(fb) = c.first_child("Fallback") {
                if let Some(el) = fb.first_child(name) {
                    return Some(el);
                }
            }
            if let Some(ch) = c.first_child("Choice") {
                if let Some(el) = ch.first_child(name) {
                    return Some(el);
                }
            }
        }
    }
    None
}

/// Extract `(relative_from, Option<align>, Option<offset_pt>)` from `<wp:positionH>` or `<wp:positionV>`,
/// honoring `<wp14:pctPosHOffset>` / `<wp14:pctPosVOffset>`, `<mc:AlternateContent>`, `<wp:align>`, and `<wp:posOffset>`.
fn parse_anchor_axis(
    anc: &XmlElement,
    pos_name: &str,
    default_rel: &str,
    pct_ref_pt: impl Fn(&str) -> f64,
    obj_size_pt: f64,
) -> (String, Option<String>, Option<f64>) {
    // Check Choice first for pctPos*Offset, then Fallback / direct for posOffset or align.
    let mut direct_pos: Option<&XmlElement> = anc.first_child(pos_name);
    let mut pct_val: Option<f64> = None;
    let mut pct_rel: Option<String> = None;
    if direct_pos.is_none() {
        for c in anc.child_elements() {
            if c.local() == "AlternateContent" {
                if let Some(ch) = c.first_child("Choice") {
                    if let Some(p) = ch.first_child(pos_name) {
                        pct_rel = p.get_attr("relativeFrom").map(String::from);
                        for pc in p.child_elements() {
                            if pc.local() == "pctPosHOffset" || pc.local() == "pctPosVOffset" {
                                if let Ok(v) = pc.text_content().trim().parse::<f64>() {
                                    pct_val = Some(v / 1000.0);
                                }
                            }
                        }
                        if direct_pos.is_none() {
                            direct_pos = Some(p);
                        }
                    }
                }
                if let Some(fb) = c.first_child("Fallback") {
                    if let Some(p) = fb.first_child(pos_name) {
                        direct_pos = Some(p);
                    }
                }
            }
        }
    }
    let Some(pos_el) = direct_pos.or_else(|| find_anchor_pos_el(anc, pos_name)) else {
        return (default_rel.to_string(), None, Some(0.0));
    };
    let rel = pos_el
        .get_attr("relativeFrom")
        .map(String::from)
        .or(pct_rel)
        .unwrap_or_else(|| default_rel.to_string());
    if let Some(al) = pos_el.first_child("align") {
        let a = al.text_content().trim().to_ascii_lowercase();
        if !a.is_empty() {
            return (rel, Some(a), None);
        }
    }
    if let Some(off) = pos_el.first_child("posOffset") {
        if let Some(pt) = emu_to_pt(&off.text_content()) {
            return (rel, None, Some(pt));
        }
    }
    if let Some(pct) = pct_val {
        let ref_sz = pct_ref_pt(&rel);
        let _ = obj_size_pt;
        return (rel, None, Some(ref_sz * pct / 100.0));
    }
    (rel, None, Some(0.0))
}

/// Extract `<wp14:sizeRelH>` or `<wp14:sizeRelV>` `(relativeFrom, pct)`.
fn parse_size_rel(anc: &XmlElement, tag: &str, pct_tag: &str) -> Option<(String, f64)> {
    for c in anc.child_elements() {
        if c.local() == tag {
            let rel = c.get_attr("relativeFrom").unwrap_or("margin").to_string();
            if let Some(p) = c.first_child(pct_tag) {
                if let Ok(raw) = p.text_content().trim().parse::<f64>() {
                    if raw > 0.0 {
                        return Some((rel, raw / 1000.0));
                    }
                }
            }
        }
    }
    None
}

fn emit_drawing(ctx: &mut RenderCtx<'_>, el: &XmlElement, seg: &mut ParaSegment) {
    let anchor = el.first_child("anchor");
    let root_node = anchor.or_else(|| el.first_child("inline")).unwrap_or(el);
    let (ext_w, ext_h) = find_extent_pt(root_node);

    let mut pics = Vec::new();
    let mut txbxs = Vec::new();
    let mut group_frame = None;
    collect_drawing_items(
        root_node,
        GrpXfrm::default(),
        false,
        &ctx.styles.theme,
        &mut pics,
        &mut txbxs,
        &mut group_frame,
    );

    let text_boxes: Vec<&TxbxEntry<'_>> = txbxs.iter().filter(|t| t.has_text).collect();

    if let Some(anc) = anchor {
        if pics.is_empty() && text_boxes.is_empty() {
            return;
        }
        let behind = anc.get_attr("behindDoc").is_some_and(|v| v == "1" || v == "true");
        let simple_pos_on = anc.get_attr("simplePos").is_some_and(|v| v == "1" || v == "true");
        let rel_height = anc.get_attr("relativeHeight");
        let dist_t = anc.get_attr("distT").and_then(emu_to_pt).unwrap_or(0.0).max(0.0);
        let dist_b = anc.get_attr("distB").and_then(emu_to_pt).unwrap_or(0.0).max(0.0);
        let dist_l = anc.get_attr("distL").and_then(emu_to_pt).unwrap_or(0.0).max(0.0);
        let dist_r = anc.get_attr("distR").and_then(emu_to_pt).unwrap_or(0.0).max(0.0);

        let wrap_mode = if anc.first_child("wrapTopAndBottom").is_some() {
            "wrapTopAndBottom"
        } else if anc.first_child("wrapSquare").is_some() {
            "wrapSquare"
        } else if anc.first_child("wrapTight").is_some() {
            "wrapTight"
        } else if anc.first_child("wrapThrough").is_some() {
            "wrapThrough"
        } else {
            "wrapNone"
        };

        let (rel_h, h_align, h_offset) = if simple_pos_on {
            if let Some(sp) = anc.first_child("simplePos") {
                let x = sp.get_attr("x").and_then(emu_to_pt).unwrap_or(0.0);
                ("page".to_string(), None, Some(x))
            } else {
                ("page".to_string(), None, Some(0.0))
            }
        } else {
            parse_anchor_axis(
                anc,
                "positionH",
                "column",
                |r| match r {
                    "page" => ctx.page_width_pt,
                    "leftMargin" => ctx.margin_left_pt,
                    "rightMargin" => ctx.margin_right_pt,
                    _ => ctx.content_width_pt,
                },
                ext_w.unwrap_or(0.0),
            )
        };
        let (mut rel_v, v_align, v_offset) = if simple_pos_on {
            if let Some(sp) = anc.first_child("simplePos") {
                let y = sp.get_attr("y").and_then(emu_to_pt).unwrap_or(0.0);
                ("page".to_string(), None, Some(y))
            } else {
                ("page".to_string(), None, Some(0.0))
            }
        } else {
            parse_anchor_axis(
                anc,
                "positionV",
                "paragraph",
                |r| match r {
                    "page" => ctx.page_height_pt,
                    "topMargin" => ctx.margin_top_pt,
                    "bottomMargin" => ctx.margin_bottom_pt,
                    _ => ctx.content_height_pt,
                },
                ext_h.unwrap_or(0.0),
            )
        };
        // Word files (e.g. MIP sensitivity labels in footers) sometimes store a page-top offset with relativeFrom="paragraph".
        if ctx.hf_kind == Some("footer")
            && rel_v == "paragraph"
            && v_offset.is_some_and(|v| v > ctx.page_height_pt * 0.5)
        {
            rel_v = "page".to_string();
        }
        // Word clips header/footer shapes placed completely outside the physical paper (pasteboard watermarks).
        if ctx.in_hf && h_align.is_none() {
            if let Some(off) = h_offset {
                let eff_x = match rel_h.as_str() {
                    "page" => off,
                    "margin" | "column" => ctx.margin_left_pt + off,
                    "rightMargin" => ctx.page_width_pt - ctx.margin_right_pt + off,
                    _ => off,
                };
                if eff_x >= ctx.page_width_pt || ext_w.is_some_and(|w| eff_x + w <= 0.0) {
                    return;
                }
            }
        }

        let size_rel_h = parse_size_rel(anc, "sizeRelH", "pctWidth");
        let size_rel_v = parse_size_rel(anc, "sizeRelV", "pctHeight");

        let has_nested_table = text_boxes.iter().any(|tb| txbx_has_table(tb.txbx));
        let inline_span = !has_nested_table;
        let anchor_tag = if inline_span { "span" } else { "div" };

        let mut inner = String::new();
        let multi = pics.len() + text_boxes.len() > 1;
        for pic in &pics {
            let extra = if multi {
                let px = pic.x_pt.unwrap_or(0.0);
                let py = pic.y_pt.unwrap_or(0.0);
                format!("position: absolute; left: {}pt; top: {}pt; ", fmt_pt(px), fmt_pt(py))
            } else {
                String::new()
            };
            let fw = if multi { None } else { ext_w };
            let fh = if multi { None } else { ext_h };
            emit_img_tag(ctx, pic, fw, fh, &extra, &mut inner);
        }
        for tb in &text_boxes {
            let mut vis = tb.visual.clone();
            if vis.bg_color.is_none() {
                vis.bg_color = group_frame.as_ref().and_then(|g| g.bg_color.clone());
            }
            if vis.border_css.is_none() {
                vis.border_css = group_frame.as_ref().and_then(|g| g.border_css.clone());
            }
            let tb_html = render_textbox_html(ctx, tb.txbx, &vis, inline_span);
            if multi && tb.x_pt.is_some() && tb.y_pt.is_some() {
                let tx = tb.x_pt.unwrap_or(0.0);
                let ty = tb.y_pt.unwrap_or(0.0);
                let mut pos_style = format!(
                    "position: absolute; display: block; box-sizing: border-box; left: {}pt; top: {}pt; ",
                    fmt_pt(tx),
                    fmt_pt(ty)
                );
                if let Some(tw) = tb.w_pt {
                    pos_style.push_str(&format!("width: {}pt; ", fmt_pt(tw)));
                }
                if let Some(th) = tb.h_pt {
                    pos_style.push_str(&format!("min-height: {}pt; ", fmt_pt(th)));
                }
                inner.push_str(&format!(
                    r#"<{anchor_tag} style="{pos_style}">{tb_html}</{anchor_tag}>"#
                ));
            } else {
                inner.push_str(&tb_html);
            }
        }
        if inner.is_empty() {
            return;
        }

        // Determine wrapping behavior in the body (headers/footers never wrap body text).
        let is_para_rel_v = matches!(rel_v.as_str(), "paragraph" | "line");
        let use_top_bottom_clearance = !ctx.in_hf
            && is_para_rel_v
            && (wrap_mode == "wrapTopAndBottom"
                || (matches!(wrap_mode, "wrapSquare" | "wrapTight" | "wrapThrough")
                    && ext_w.unwrap_or(0.0) >= ctx.content_width_pt * 0.72));
        let use_side_exclusion = !ctx.in_hf
            && is_para_rel_v
            && !use_top_bottom_clearance
            && matches!(wrap_mode, "wrapSquare" | "wrapTight" | "wrapThrough")
            && ext_w.is_some()
            && ext_h.is_some()
            && inline_span;

        let effective_wrap = if use_top_bottom_clearance {
            "wrapTopAndBottom"
        } else {
            wrap_mode
        };
        let mut attrs = format!(r#" data-docx-drawing-anchor="true" data-docx-anchor-wrap="{effective_wrap}""#);
        if use_top_bottom_clearance || use_side_exclusion {
            attrs.push_str(r#" data-docx-shape-anchor="true""#);
            if dist_b > 0.0 {
                attrs.push_str(&format!(r#" data-docx-anchor-wrap-bottom="{}""#, fmt_pt(dist_b)));
            }
        }
        attrs.push_str(r#" data-docx-anchor-h-relative=""#);
        esc_attr(&rel_h, &mut attrs);
        attrs.push('"');
        if let Some(al) = &h_align {
            attrs.push_str(r#" data-docx-anchor-h-align=""#);
            esc_attr(al, &mut attrs);
            attrs.push('"');
        } else if let Some(off) = h_offset {
            attrs.push_str(&format!(r#" data-docx-anchor-h-offset="{}""#, fmt_pt(off)));
        }
        attrs.push_str(r#" data-docx-anchor-v-relative=""#);
        esc_attr(&rel_v, &mut attrs);
        attrs.push('"');
        if let Some(al) = &v_align {
            attrs.push_str(r#" data-docx-anchor-v-align=""#);
            esc_attr(al, &mut attrs);
            attrs.push('"');
        } else if let Some(off) = v_offset {
            attrs.push_str(&format!(r#" data-docx-anchor-v-offset="{}""#, fmt_pt(off)));
        }
        if let Some(w) = ext_w {
            attrs.push_str(&format!(r#" data-docx-anchor-extent-width="{}""#, fmt_pt(w)));
        }
        if let Some(h) = ext_h {
            attrs.push_str(&format!(r#" data-docx-anchor-extent-height="{}""#, fmt_pt(h)));
        }
        if let Some((sr, sp)) = &size_rel_h {
            attrs.push_str(r#" data-docx-anchor-width-relative=""#);
            esc_attr(sr, &mut attrs);
            attrs.push_str(&format!(r#"" data-docx-anchor-width-percent="{sp:.3}""#));
        }
        if let Some((sr, sp)) = &size_rel_v {
            attrs.push_str(r#" data-docx-anchor-height-relative=""#);
            esc_attr(sr, &mut attrs);
            attrs.push_str(&format!(r#"" data-docx-anchor-height-percent="{sp:.3}""#));
        }
        if behind {
            attrs.push_str(r#" data-docx-anchor-behind="true""#);
        }
        if let Some(rh) = rel_height {
            if !rh.is_empty() {
                attrs.push_str(r#" data-docx-anchor-order=""#);
                esc_attr(rh, &mut attrs);
                attrs.push('"');
            }
        }
        if let Some(hk) = ctx.hf_kind {
            attrs.push_str(&format!(r#" data-docx-anchor-origin="{hk}""#));
        }
        if !text_boxes.is_empty() && !pics.is_empty() {
            attrs.push_str(r#" data-docx-group="true""#);
        }

        let mut style = String::from("position: absolute; display: block; box-sizing: border-box; overflow: visible; ");
        if let Some(w) = ext_w {
            style.push_str(&format!("width: {}pt; ", fmt_pt(w)));
        }
        if let Some(h) = ext_h {
            if text_boxes.is_empty() || multi {
                style.push_str(&format!("height: {}pt; ", fmt_pt(h)));
            } else {
                style.push_str(&format!("min-height: {}pt; ", fmt_pt(h)));
            }
        }
        if behind {
            style.push_str("pointer-events: none; ");
        }

        let anchor_html = format!(r#"<{anchor_tag}{attrs} style="{style}">{inner}</{anchor_tag}>"#);

        if !inline_span {
            seg.hoisted.push(anchor_html);
            if use_top_bottom_clearance {
                seg.hoisted.push(r#"<div data-docx-shape-clearance="true" style="display: block; height: 0;"></div>"#.to_string());
            }
            return;
        }
        if use_side_exclusion {
            let w = ext_w.unwrap_or(0.0);
            let h = ext_h.unwrap_or(0.0);
            let float_right = matches!(h_align.as_deref(), Some("right" | "outside"))
                || rel_h == "rightMargin"
                || h_offset.is_some_and(|x| x > 20.0 && (x + w * 0.5) > ctx.content_width_pt * 0.52);
            let side = if float_right { "right" } else { "left" };
            let ml = if float_right { dist_l.max(6.0) } else { dist_l };
            let mr = if float_right { dist_r } else { dist_r.max(6.0) };
            seg.html.push_str(&format!(
                r#"<span data-docx-shape-exclusion="true" style="float: {side}; width: {}pt; height: {}pt; margin-top: {}pt; margin-bottom: {}pt; margin-left: {}pt; margin-right: {}pt; box-sizing: border-box;">{anchor_html}</span>"#,
                fmt_pt(w),
                fmt_pt(h),
                fmt_pt(dist_t),
                fmt_pt(dist_b),
                fmt_pt(ml),
                fmt_pt(mr),
            ));
            return;
        }
        seg.html.push_str(&anchor_html);
        if use_top_bottom_clearance {
            seg.html.push_str(r#"<span data-docx-shape-clearance="true" style="display: block; height: 0;"></span>"#);
        }
        return;
    }

    // Inline drawing: emit all pictures inline and hoist any non-empty text boxes.
    for pic in &pics {
        let fw = if pics.len() == 1 { ext_w } else { None };
        let fh = if pics.len() == 1 { ext_h } else { None };
        emit_img_tag(ctx, pic, fw, fh, "", &mut seg.html);
    }
    for tb in &text_boxes {
        seg.hoisted.push(render_textbox_html(ctx, tb.txbx, &tb.visual, false));
    }
}

fn emit_pict(ctx: &mut RenderCtx<'_>, el: &XmlElement, seg: &mut ParaSegment) {
    fn collect_vml_txbxs<'a>(node: &'a XmlElement, cur_vis: &TextBoxVisual, out: &mut Vec<(&'a XmlElement, TextBoxVisual)>) {
        if node.local() == "AlternateContent" {
            if let Some(choice) = node.first_child("Choice") {
                collect_vml_txbxs(choice, cur_vis, out);
                if !out.is_empty() {
                    return;
                }
            }
            if let Some(fb) = node.first_child("Fallback") {
                collect_vml_txbxs(fb, cur_vis, out);
            }
            return;
        }
        if node.local() == "txbxContent" {
            if element_has_textbox_content(node) {
                out.push((node, cur_vis.clone()));
            }
            return;
        }
        let next_vis = if matches!(node.local(), "shape" | "rect" | "roundrect" | "oval") {
            extract_vml_shape_visual(node)
        } else {
            cur_vis.clone()
        };
        for c in node.child_elements() {
            collect_vml_txbxs(c, &next_vis, out);
        }
    }
    let mut boxes = Vec::new();
    collect_vml_txbxs(el, &TextBoxVisual::default(), &mut boxes);
    for (tb, vis) in boxes {
        seg.hoisted.push(render_textbox_html(ctx, tb, &vis, false));
    }

    let out = &mut seg.html;
    fn collect_imagedata(node: &XmlElement, st: Option<String>, out: &mut Vec<(String, Option<String>)>) {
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
                out.push((id, st));
                return;
            }
        }
        let next_st = node.get_attr("style").map(String::from).or(st);
        for c in node.child_elements() {
            collect_imagedata(c, next_st.clone(), out);
        }
    }
    let mut imgs = Vec::new();
    collect_imagedata(el, None, &mut imgs);
    for (rid, style_opt) in imgs {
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
            0x4F | 0x55 | 0x56 | 0x57 => Some('✗'),
            0x50 => Some('✓'),
            0x51 | 0x53 | 0x54 => Some('☒'),
            0x52 => Some('☑'),
            0x97 => Some('●'),
            0x98 => Some('○'),
            0xA2 => Some('•'),
            0xA3 => Some('☐'),
            0xA4 => Some('■'),
            0xA0 | 0xA5 | 0xA6 | 0xA7 => Some('▪'),
            0xA8 => Some('□'),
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
            0x28 => Some('☎'),
            0x29 => Some('✆'),
            0x2A | 0x2B => Some('✉'),
            0x4A => Some('☺'),
            0x4B => Some('😐'),
            0x4C => Some('☹'),
            0x6C | 0xA2 => Some('●'),
            0x6D => Some('❍'),
            0x6E => Some('■'),
            0x6F | 0x70 | 0x71 | 0x72 | 0xA8 => Some('☐'),
            0x73 | 0x74 | 0x75 | 0x77 => Some('◆'),
            0x76 => Some('❖'),
            0x78 | 0xFD => Some('☒'),
            0x96 => Some('–'),
            0x97 => Some('—'),
            0x9F => Some('•'),
            0xA0 | 0xA7 => Some('▪'),
            0xA1 => Some('○'),
            0xAB => Some('★'),
            0xD7 | 0xDF | 0xE7 | 0xEF | 0xAC => Some('←'),
            0xD8 | 0xE0 | 0xE8 | 0xF0 | 0xAE => Some('→'),
            0xD9 | 0xE1 | 0xE9 | 0xF1 | 0xAD => Some('↑'),
            0xDA | 0xE2 | 0xEA | 0xF2 | 0xAF => Some('↓'),
            0xF3 => Some('↔'),
            0xF4 => Some('↕'),
            0xFB => Some('✗'),
            0xFC => Some('✓'),
            0xFE => Some('☑'),
            _ => None,
        }
    } else if is_symbol {
        match low {
            0x22 => Some('∀'),
            0x24 => Some('∃'),
            0x27 => Some('∋'),
            0x28 => Some('('),
            0x29 => Some(')'),
            0x2A => Some('∗'),
            0x2B => Some('+'),
            0x2C => Some(','),
            0x2D => Some('−'),
            0x2E => Some('.'),
            0x2F => Some('/'),
            0x30..=0x39 => char::from_u32(low),
            0x3A => Some(':'),
            0x3B => Some(';'),
            0x3C => Some('<'),
            0x3D => Some('='),
            0x3E => Some('>'),
            0x3F => Some('?'),
            0x40 => Some('≅'),
            0x41 => Some('Α'),
            0x42 => Some('Β'),
            0x43 => Some('Χ'),
            0x44 => Some('Δ'),
            0x45 => Some('Ε'),
            0x46 => Some('Φ'),
            0x47 => Some('Γ'),
            0x48 => Some('Η'),
            0x49 => Some('Ι'),
            0x4A => Some('ϑ'),
            0x4B => Some('Κ'),
            0x4C => Some('Λ'),
            0x4D => Some('Μ'),
            0x4E => Some('Ν'),
            0x4F => Some('Ο'),
            0x50 => Some('Π'),
            0x51 => Some('Θ'),
            0x52 => Some('Ρ'),
            0x53 => Some('Σ'),
            0x54 => Some('Τ'),
            0x55 => Some('Υ'),
            0x56 => Some('ς'),
            0x57 => Some('Ω'),
            0x58 => Some('Ξ'),
            0x59 => Some('Ψ'),
            0x5A => Some('Ζ'),
            0x5B => Some('['),
            0x5C => Some('∴'),
            0x5D => Some(']'),
            0x5E => Some('⊥'),
            0x5F => Some('_'),
            0x61 => Some('α'),
            0x62 => Some('β'),
            0x63 => Some('χ'),
            0x64 => Some('δ'),
            0x65 => Some('ε'),
            0x66 => Some('φ'),
            0x67 => Some('γ'),
            0x68 => Some('η'),
            0x69 => Some('ι'),
            0x6A => Some('ϕ'),
            0x6B => Some('κ'),
            0x6C => Some('λ'),
            0x6D => Some('μ'),
            0x6E => Some('ν'),
            0x6F => Some('ο'),
            0x70 => Some('π'),
            0x71 => Some('θ'),
            0x72 => Some('ρ'),
            0x73 => Some('σ'),
            0x74 => Some('τ'),
            0x75 => Some('υ'),
            0x76 => Some('ϖ'),
            0x77 => Some('ω'),
            0x78 => Some('ξ'),
            0x79 => Some('ψ'),
            0x7A => Some('ζ'),
            0x7B => Some('{'),
            0x7C => Some('|'),
            0x7D => Some('}'),
            0x7E => Some('∼'),
            0xA1 => Some('ϒ'),
            0xA2 => Some('′'),
            0xA3 => Some('≤'),
            0xA4 => Some('⁄'),
            0xA5 => Some('∞'),
            0xA6 => Some('ƒ'),
            0xA7 => Some('♣'),
            0xA8 => Some('♦'),
            0xA9 => Some('♥'),
            0xAA => Some('♠'),
            0xAB => Some('↔'),
            0xAC => Some('←'),
            0xAD => Some('↑'),
            0xAE => Some('→'),
            0xAF => Some('↓'),
            0xB0 => Some('°'),
            0xB1 => Some('±'),
            0xB2 => Some('″'),
            0xB3 => Some('≥'),
            0xB4 => Some('×'),
            0xB5 => Some('∝'),
            0xB6 => Some('∂'),
            0xB7 => Some('•'),
            0xB8 => Some('÷'),
            0xB9 => Some('≠'),
            0xBA => Some('≡'),
            0xBB => Some('≈'),
            0xBC => Some('…'),
            0xBD => Some('⏐'),
            0xBE => Some('⎯'),
            0xBF => Some('↵'),
            0xC0 => Some('ℵ'),
            0xC1 => Some('ℑ'),
            0xC2 => Some('ℜ'),
            0xC3 => Some('℘'),
            0xC4 => Some('⊗'),
            0xC5 => Some('⊕'),
            0xC6 => Some('∅'),
            0xC7 => Some('∩'),
            0xC8 => Some('∪'),
            0xC9 => Some('⊃'),
            0xCA => Some('⊇'),
            0xCB => Some('⊄'),
            0xCC => Some('⊂'),
            0xCD => Some('⊆'),
            0xCE => Some('∈'),
            0xCF => Some('∉'),
            0xD0 => Some('∠'),
            0xD1 => Some('∇'),
            0xD2 | 0xE2 => Some('®'),
            0xD3 | 0xE3 => Some('©'),
            0xD4 | 0xE4 => Some('™'),
            0xD5 => Some('∏'),
            0xD6 => Some('√'),
            0xD7 => Some('⋅'),
            0xD8 => Some('¬'),
            0xD9 => Some('∧'),
            0xDA => Some('∨'),
            0xDB => Some('⇔'),
            0xDC => Some('⇐'),
            0xDD => Some('⇑'),
            0xDE => Some('⇒'),
            0xDF => Some('⇓'),
            0xE0 => Some('◊'),
            0xE1 => Some('⟨'),
            0xE5 => Some('∑'),
            0xE6 => Some('⎛'),
            0xE7 => Some('⎜'),
            0xE8 => Some('⎝'),
            0xE9 => Some('⎡'),
            0xEA => Some('⎢'),
            0xEB => Some('⎣'),
            0xEC => Some('⎧'),
            0xED => Some('⎨'),
            0xEE => Some('⎩'),
            0xEF => Some('⎪'),
            0xF1 => Some('⟩'),
            0xF2 => Some('∫'),
            0xF3 => Some('⌠'),
            0xF4 => Some('⎮'),
            0xF5 => Some('⌡'),
            0xF6 => Some('⎞'),
            0xF7 => Some('⎟'),
            0xF8 => Some('⎠'),
            0xF9 => Some('⎤'),
            0xFA => Some('⎥'),
            0xFB => Some('⎦'),
            0xFC => Some('⎫'),
            0xFD => Some('⎬'),
            0xFE => Some('⎭'),
            _ => None,
        }
    } else if fl == "webdings" {
        match low {
            0x33 => Some('◀'),
            0x34 => Some('▶'),
            0x35 => Some('▲'),
            0x36 => Some('▼'),
            0x37 => Some('⏪'),
            0x38 => Some('⏩'),
            0x3D => Some('●'),
            0x61 => Some('✓'),
            0x63 => Some('☐'),
            0x67 => Some('■'),
            0x6E => Some('●'),
            0x72 => Some('✗'),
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
    /// CSS border-bottom style when the tab's run is underlined (and no explicit leader overrides it).
    underline: Option<String>,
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

fn underline_border_css(run_style: &RunStyle) -> Option<String> {
    let val = run_style.underline.as_deref()?;
    if val.is_empty() || val.eq_ignore_ascii_case("none") {
        return None;
    }
    let style = match val {
        "dotted" | "dottedHeavy" => "1px dotted",
        "dash" | "dashedHeavy" | "dashLong" | "dashLongHeavy" | "dotDash" | "dashDotDot" => "1px dashed",
        "double" => "3px double",
        "thick" => "2px solid",
        _ => "1px solid",
    };
    let color = run_style
        .underline_color
        .as_deref()
        .map(|c| format!("#{c}"))
        .unwrap_or_else(|| "currentColor".to_string());
    Some(format!("{style} {color}"))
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
        let gap_pt = if matches!(align.as_str(), "right" | "end" | "center" | "decimal") {
            raw_gap.max(t.font_pt * 0.25).min(max_gap)
        } else {
            raw_gap.max(t.font_pt * 0.25)
        };
        cur_x += gap_pt;

        let leader_border = match leader.as_deref() {
            Some("dot") => Some("1px dotted currentColor"),
            Some("hyphen") | Some("middleDot") => Some("1px dashed currentColor"),
            Some("underscore") | Some("heavy") => Some("1px solid currentColor"),
            _ => None,
        };
        let leader_css = if let Some(lb) = leader_border {
            format!("; border-bottom: {lb}")
        } else if let Some(u_css) = &t.underline {
            format!("; border-bottom: {u_css}")
        } else {
            String::new()
        };
        let underline_attr = if let Some(u_css) = &t.underline {
            let mut e = String::new();
            esc_attr(u_css, &mut e);
            format!(r#" data-docx-tab-underline="true" data-docx-tab-underline-style="{e}""#)
        } else {
            String::new()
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
        let ptab_attr = if t.is_ptab { r#" data-docx-ptab="true""# } else { "" };
        let replacement = format!(
            r#"<span data-docx-tab-wrap="true" style="display: inline-flex; align-items: baseline; text-indent: 0; width: {}pt" class="{}"><span data-docx-tab="{align_esc}" data-docx-tab-pos="{}" data-docx-tab-width="{width_in:.3}"{ptab_attr}{leader_attr}{underline_attr} style="width: 100%; height: 0{leader_css}"></span></span>"#,
            fmt_pt(gap_pt),
            t.run_cls,
            fmt_pt(target_pos),
        );
        resolved.push((t.token.as_str(), replacement));
    }

    for (tok, repl) in resolved {
        if let Some(pos) = seg.html.find(tok) {
            seg.html.replace_range(pos..pos + tok.len(), &repl);
        }
    }
}

fn parse_ff_data(fld_char: &XmlElement) -> Option<FormFieldData> {
    let ff = fld_char.first_child("ffData")?;
    if let Some(cb) = ff.first_child("checkBox") {
        let checked = if let Some(ch) = cb.first_child("checked") {
            crate::render_html::styles::parse_bool_on(ch)
        } else if let Some(def) = cb.first_child("default") {
            crate::render_html::styles::parse_bool_on(def)
        } else {
            false
        };
        return Some(FormFieldData::Checkbox { checked });
    }
    if let Some(dd) = ff.first_child("ddList") {
        let entries: Vec<String> = dd
            .child_elements()
            .filter(|c| c.local() == "listEntry")
            .filter_map(|c| c.get_w_attr("val").map(String::from))
            .collect();
        if entries.is_empty() {
            return None;
        }
        let idx = dd
            .first_child("result")
            .and_then(|x| x.get_w_attr("val"))
            .and_then(|s| s.parse::<usize>().ok())
            .or_else(|| {
                dd.first_child("default")
                    .and_then(|x| x.get_w_attr("val"))
                    .and_then(|s| s.parse::<usize>().ok())
            })
            .unwrap_or(0);
        let value = entries
            .get(idx)
            .or_else(|| entries.first())
            .cloned()
            .unwrap_or_default();
        return Some(FormFieldData::Dropdown { value });
    }
    None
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
    para_bg: Option<&'a str>,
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

    fn mark_field_result_text(&mut self) {
        for f in self.field_stack.iter_mut().rev() {
            if f.in_result {
                f.has_result_text = true;
            }
        }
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
    para_bg: Option<&str>,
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
        para_bg,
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
                            st.mark_field_result_text();
                            st.record_text(text_buf, run_font_pt, run_style.bold == Some(true));
                            if run_font_pt > seg.max_run_font_pt {
                                seg.max_run_font_pt = run_font_pt;
                            }
                            emit_styled_span_with_bg(ctx, rstyle_id.as_deref(), &run_style, st.para_bg, text_buf, &mut seg.html);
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
                                        let ff = parse_ff_data(rc);
                                        let (ff_rsid, ff_rs) = if ff.is_some() {
                                            (rstyle_id.clone(), Some(run_style.clone()))
                                        } else {
                                            (None, None)
                                        };
                                        st.field_stack.push(FieldFrame {
                                            in_result: false,
                                            interleaved: is_inter,
                                            instr: String::new(),
                                            emitted_kind: None,
                                            emitted_format: None,
                                            form_field: ff,
                                            ff_rstyle_id: ff_rsid,
                                            ff_run_style: ff_rs,
                                            has_result_text: false,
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
                                            if let Some(ff) = frame.form_field {
                                                if !is_in_instr(&st.field_stack) && !hidden {
                                                    let rs_ref = frame.ff_run_style.as_ref().unwrap_or(&run_style);
                                                    let rsid_ref = frame.ff_rstyle_id.as_deref().or(rstyle_id.as_deref());
                                                    let ff_font_pt = rs_ref.font_size_pt.unwrap_or(run_font_pt);
                                                    let ff_cls = ctx.css.class_for("span", "r", rs_ref.to_css_decls_with_bg(st.para_bg));
                                                    match ff {
                                                        FormFieldData::Checkbox { checked } => {
                                                            let glyph = if checked { "☑" } else { "☐" };
                                                            st.mark_field_result_text();
                                                            st.record_text(glyph, ff_font_pt, rs_ref.bold == Some(true));
                                                            let seg = segments.last_mut().unwrap();
                                                            if ff_font_pt > seg.max_run_font_pt {
                                                                seg.max_run_font_pt = ff_font_pt;
                                                            }
                                                            let buf = &mut seg.html;
                                                            buf.push_str(r#"<span data-docx-form-field="checkbox" data-docx-symbol="true" class=""#);
                                                            if let Some(rsid) = rsid_ref {
                                                                buf.push_str("docx-");
                                                                buf.push_str(&sanitize_class_token(rsid));
                                                                buf.push(' ');
                                                            }
                                                            buf.push_str(&ff_cls);
                                                            buf.push_str(r#"">"#);
                                                            buf.push_str(glyph);
                                                            buf.push_str("</span>");
                                                        }
                                                        FormFieldData::Dropdown { value } => {
                                                            if !frame.has_result_text && !value.is_empty() {
                                                                st.mark_field_result_text();
                                                                st.record_text(&value, ff_font_pt, rs_ref.bold == Some(true));
                                                                let seg = segments.last_mut().unwrap();
                                                                if ff_font_pt > seg.max_run_font_pt {
                                                                    seg.max_run_font_pt = ff_font_pt;
                                                                }
                                                                let buf = &mut seg.html;
                                                                buf.push_str(r#"<span data-docx-form-field="dropdown" class=""#);
                                                                if let Some(rsid) = rsid_ref {
                                                                    buf.push_str("docx-");
                                                                    buf.push_str(&sanitize_class_token(rsid));
                                                                    buf.push(' ');
                                                                }
                                                                buf.push_str(&ff_cls);
                                                                buf.push_str(r#"">"#);
                                                                esc_html(&value, buf);
                                                                buf.push_str("</span>");
                                                            }
                                                        }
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
                                    let cls = ctx.css.class_for("span", "r", run_style.to_css_decls_with_bg(st.para_bg));
                                    let token = format!("\u{E000}T{}\u{E001}", st.next_tab_id);
                                    st.next_tab_id += 1;
                                    segments.last_mut().unwrap().html.push_str(&token);
                                    st.seg_tabs.last_mut().unwrap().push(PendingTab {
                                        token,
                                        is_ptab,
                                        ptab_align,
                                        ptab_leader,
                                        underline: underline_border_css(&run_style),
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
                                        let custom_attr = rc
                                            .get_w_attr("customMarkFollows")
                                            .is_some_and(|v| !matches!(v.to_ascii_lowercase().as_str(), "0" | "false" | "off"));
                                        let disp = ctx.footnote_display.get(id);
                                        let cls = ctx.css.class_for("a", "r", run_style.to_css_decls_with_bg(st.para_bg));
                                        let buf = &mut segments.last_mut().unwrap().html;
                                        match (custom_attr, disp) {
                                            (true, _) | (_, Some(NoteLabel::Custom)) => {
                                                buf.push_str(r#"<a class="footnote-ref "#);
                                                buf.push_str(&cls);
                                                buf.push_str(r#"" data-footnote-id=""#);
                                                esc_attr(id, buf);
                                                buf.push_str(r#"" data-custom-mark="true"></a>"#);
                                            }
                                            (_, Some(NoteLabel::Auto { label, .. })) => {
                                                buf.push_str(r#"<a class="footnote-ref "#);
                                                buf.push_str(&cls);
                                                buf.push_str(r#"" data-footnote-id=""#);
                                                esc_attr(id, buf);
                                                buf.push_str(r#""><sup>"#);
                                                esc_html(label, buf);
                                                buf.push_str("</sup></a>");
                                            }
                                            (_, None) => {
                                                buf.push_str(r#"<a class="footnote-ref "#);
                                                buf.push_str(&cls);
                                                buf.push_str(r#"" data-footnote-id=""#);
                                                esc_attr(id, buf);
                                                buf.push_str(r#""><sup>1</sup></a>"#);
                                            }
                                        }
                                    }
                                }
                            }
                            "endnoteReference" => {
                                if !hidden {
                                    flush_text(ctx, st, &mut text_buf, segments.last_mut().unwrap());
                                    if let Some(id) = rc.get_w_attr("id") {
                                        let custom_attr = rc
                                            .get_w_attr("customMarkFollows")
                                            .is_some_and(|v| !matches!(v.to_ascii_lowercase().as_str(), "0" | "false" | "off"));
                                        let disp = ctx.endnote_display.get(id);
                                        let cls = ctx.css.class_for("a", "r", run_style.to_css_decls_with_bg(st.para_bg));
                                        let buf = &mut segments.last_mut().unwrap().html;
                                        match (custom_attr, disp) {
                                            (true, _) | (_, Some(NoteLabel::Custom)) => {
                                                buf.push_str(r#"<a class="endnote-ref "#);
                                                buf.push_str(&cls);
                                                buf.push_str(r#"" data-endnote-id=""#);
                                                esc_attr(id, buf);
                                                buf.push_str(r#"" data-custom-mark="true"></a>"#);
                                            }
                                            (_, Some(NoteLabel::Auto { label, .. })) => {
                                                buf.push_str(r#"<a class="endnote-ref "#);
                                                buf.push_str(&cls);
                                                buf.push_str(r#"" data-endnote-number=""#);
                                                esc_attr(label, buf);
                                                buf.push_str(r#""><sup>"#);
                                                esc_html(label, buf);
                                                buf.push_str("</sup></a>");
                                            }
                                            (_, None) => {
                                                buf.push_str(r#"<a class="endnote-ref "#);
                                                buf.push_str(&cls);
                                                buf.push_str(r#"" data-endnote-number="i"><sup>i</sup></a>"#);
                                            }
                                        }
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
                                            st.mark_field_result_text();
                                            let sym_font = rc.get_w_attr("font").unwrap_or("");
                                            let (mapped, _) = map_sym_char(sym_font, code);
                                            st.record_text(&mapped, run_font_pt, run_style.bold == Some(true));
                                            let seg = segments.last_mut().unwrap();
                                            if run_font_pt > seg.max_run_font_pt {
                                                seg.max_run_font_pt = run_font_pt;
                                            }
                                            let cls = ctx.css.class_for("span", "r", run_style.to_css_decls_with_bg(st.para_bg));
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
                                    let cls = ctx.css.class_for("span", "r", run_style.to_css_decls_with_bg(st.para_bg));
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
                                    let cls = ctx.css.class_for("span", "r", run_style.to_css_decls_with_bg(st.para_bg));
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
