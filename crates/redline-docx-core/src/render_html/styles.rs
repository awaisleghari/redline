//! Theme, style sheet inheritance, CSS registry, and HTML/CSS escaping helpers.

use crate::package::{resolve_target, DocxPackage};
use crate::xml_tree::XmlElement;
use std::collections::{BTreeMap, BTreeSet};

pub fn esc_html(s: &str, out: &mut String) {
    out.reserve(s.len());
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            _ => out.push(c),
        }
    }
}

pub fn esc_attr(s: &str, out: &mut String) {
    out.reserve(s.len());
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&#39;"),
            _ => out.push(c),
        }
    }
}

pub fn sanitize_class_token(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        if c.is_ascii_alphanumeric() || c == '_' || c == '-' {
            out.push(c);
        } else {
            out.push('_');
        }
    }
    if out.is_empty() {
        "style".to_string()
    } else {
        out
    }
}

pub fn sanitize_css_font(name: &str) -> String {
    let mut out = String::with_capacity(name.len());
    for c in name.chars() {
        if matches!(c, '<' | '>' | '{' | '}' | ';' | '"' | '\'' | '\\' | '(' | ')' | '\r' | '\n') {
            continue;
        }
        out.push(c);
    }
    out.trim().to_string()
}

pub fn generic_font_fallback(name: &str) -> &'static str {
    let lower = name.to_ascii_lowercase();
    if lower.contains("courier")
        || lower.contains("consolas")
        || lower.contains("menlo")
        || lower.contains("mono")
        || lower.contains("lucida console")
    {
        "monospace"
    } else if lower.contains("arial")
        || lower.contains("calibri")
        || lower.contains("helvetica")
        || lower.contains("verdana")
        || lower.contains("tahoma")
        || lower.contains("segoe")
        || lower.contains("aptos")
        || lower.contains("sans")
        || lower.contains("trebuchet")
        || lower.contains("gill")
    {
        "sans-serif"
    } else {
        "serif"
    }
}

pub fn is_hex6(s: &str) -> bool {
    s.len() == 6 && s.bytes().all(|b| b.is_ascii_hexdigit())
}

pub fn is_dark_hex(hex: &str) -> bool {
    let h = hex.trim().trim_start_matches('#');
    if !is_hex6(h) {
        return false;
    }
    let Ok(r) = u8::from_str_radix(&h[0..2], 16) else { return false };
    let Ok(g) = u8::from_str_radix(&h[2..4], 16) else { return false };
    let Ok(b) = u8::from_str_radix(&h[4..6], 16) else { return false };
    (0.299 * (r as f64) + 0.587 * (g as f64) + 0.114 * (b as f64)) < 110.0
}

pub fn parse_bool_on(el: &XmlElement) -> bool {
    match el.get_w_attr("val") {
        Some(v) => !matches!(v.to_ascii_lowercase().as_str(), "0" | "false" | "off" | "none"),
        None => true,
    }
}

pub fn parse_twips_pt(s: &str) -> Option<f64> {
    s.trim().parse::<f64>().ok().map(|v| v / 20.0)
}

pub fn parse_half_pt(s: &str) -> Option<f64> {
    s.trim().parse::<f64>().ok().map(|v| v / 2.0)
}

pub fn fmt_pt(v: f64) -> String {
    if (v - v.round()).abs() < 0.05 {
        format!("{:.1}", v.round())
    } else {
        format!("{v:.1}")
    }
}

pub fn highlight_to_hex(val: &str) -> Option<&'static str> {
    match val {
        "yellow" => Some("FFFF00"),
        "green" => Some("00FF00"),
        "cyan" => Some("00FFFF"),
        "magenta" => Some("FF00FF"),
        "blue" => Some("0000FF"),
        "red" => Some("FF0000"),
        "darkBlue" => Some("000080"),
        "darkCyan" => Some("008080"),
        "darkGreen" => Some("008000"),
        "darkMagenta" => Some("800080"),
        "darkRed" => Some("800000"),
        "darkYellow" => Some("808000"),
        "darkGray" => Some("808080"),
        "lightGray" => Some("C0C0C0"),
        "black" => Some("000000"),
        "white" => Some("FFFFFF"),
        _ => None,
    }
}

/// Deterministic CSS class registry producing single-class selectors (`span.docx-rNNNNNN`).
#[derive(Default)]
pub struct CssRegistry {
    by_decl: BTreeMap<(String, String), String>,
    ordered: Vec<(String, String, String)>,
    next_id: usize,
}

impl CssRegistry {
    pub fn class_for(&mut self, tag: &str, prefix: &str, decls: String) -> String {
        if let Some(existing) = self.by_decl.get(&(tag.to_string(), decls.clone())) {
            return existing.clone();
        }
        let cls = format!("docx-{prefix}{:06}", self.next_id);
        self.next_id += 1;
        self.by_decl
            .insert((tag.to_string(), decls.clone()), cls.clone());
        self.ordered.push((tag.to_string(), cls.clone(), decls));
        cls
    }

    pub fn emit_css(&self, out: &mut String) {
        for (tag, cls, decls) in &self.ordered {
            out.push_str(tag);
            out.push('.');
            out.push_str(cls);
            out.push_str(" { ");
            out.push_str(decls);
            out.push_str(" }\n");
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct Theme {
    colors: BTreeMap<String, String>,
    major_font: Option<String>,
    minor_font: Option<String>,
    major_bidi_font: Option<String>,
    minor_bidi_font: Option<String>,
}

impl Theme {
    pub fn from_package(pkg: &DocxPackage, main_part: &str) -> Self {
        let mut theme = Self::default();
        let Some(rel) = pkg.relationships_of_type(main_part, "theme").into_iter().next() else {
            return theme;
        };
        let path = resolve_target(main_part, &rel.target);
        let Ok(doc) = pkg.parse_xml(&path) else {
            return theme;
        };
        fn walk_theme(el: &XmlElement, t: &mut Theme) {
            match el.local() {
                "clrScheme" => {
                    for c in el.child_elements() {
                        let name = c.local().to_string();
                        for sub in c.child_elements() {
                            if let Some(val) = sub.get_attr("lastClr").or_else(|| sub.get_attr("val")) {
                                if is_hex6(val) {
                                    t.colors.insert(name.clone(), val.to_ascii_uppercase());
                                    break;
                                }
                            }
                        }
                    }
                }
                "majorFont" => {
                    if let Some(lat) = el.first_child("latin").and_then(|x| x.get_attr("typeface")) {
                        if !lat.is_empty() {
                            t.major_font = Some(lat.to_string());
                        }
                    }
                    if let Some(cs) = el.first_child("cs").and_then(|x| x.get_attr("typeface")) {
                        if !cs.is_empty() {
                            t.major_bidi_font = Some(cs.to_string());
                        }
                    }
                }
                "minorFont" => {
                    if let Some(lat) = el.first_child("latin").and_then(|x| x.get_attr("typeface")) {
                        if !lat.is_empty() {
                            t.minor_font = Some(lat.to_string());
                        }
                    }
                    if let Some(cs) = el.first_child("cs").and_then(|x| x.get_attr("typeface")) {
                        if !cs.is_empty() {
                            t.minor_bidi_font = Some(cs.to_string());
                        }
                    }
                }
                _ => {
                    for c in el.child_elements() {
                        walk_theme(c, t);
                    }
                }
            }
        }
        walk_theme(&doc.root, &mut theme);
        theme
    }

    pub fn resolve_color(&self, theme_name: &str) -> Option<String> {
        let mapped = match theme_name {
            "text1" => "dk1",
            "background1" => "lt1",
            "text2" => "dk2",
            "background2" => "lt2",
            other => other,
        };
        self.colors.get(mapped).cloned()
    }

    pub fn resolve_font(&self, theme_ref: &str) -> Option<&str> {
        match theme_ref {
            "majorBidi" => self.major_bidi_font.as_deref().or(self.major_font.as_deref()),
            "minorBidi" => self.minor_bidi_font.as_deref().or(self.minor_font.as_deref()),
            r if r.starts_with("major") => self.major_font.as_deref(),
            r if r.starts_with("minor") => self.minor_font.as_deref(),
            _ => None,
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct BorderSpec {
    pub style: String,
    pub width_pt: f64,
    pub color: String,
}

impl BorderSpec {
    pub fn from_xml(el: &XmlElement, theme: &Theme) -> Self {
        let val = el.get_w_attr("val").unwrap_or("none");
        if matches!(val, "none" | "nil") {
            return Self {
                style: "none".to_string(),
                width_pt: 0.0,
                color: String::new(),
            };
        }
        let css_style = match val {
            "double" | "thinThickSmallGap" | "thickThinSmallGap" => "double",
            "dotted" => "dotted",
            "dashed" | "dashSmallGap" | "dotDash" | "dotDotDash" => "dashed",
            _ => "solid",
        };
        // OOXML border sz is in 1/8 pt.
        let sz_pt = el
            .get_w_attr("sz")
            .and_then(|s| s.parse::<f64>().ok())
            .map(|v| (v / 8.0).max(0.5))
            .unwrap_or(0.5);
        let width_pt = if css_style == "double" { sz_pt.max(2.25) } else { sz_pt };
        let color = el
            .get_w_attr("color")
            .and_then(|c| {
                if c.eq_ignore_ascii_case("auto") {
                    Some("000000".to_string())
                } else if is_hex6(c) {
                    Some(c.to_ascii_uppercase())
                } else {
                    None
                }
            })
            .or_else(|| el.get_w_attr("themeColor").and_then(|tc| theme.resolve_color(tc)))
            .unwrap_or_else(|| "000000".to_string());
        Self {
            style: css_style.to_string(),
            width_pt,
            color,
        }
    }

    pub fn to_css(&self) -> String {
        if self.style == "none" {
            "none".to_string()
        } else {
            format!("{}pt {} #{}", fmt_pt(self.width_pt), self.style, self.color)
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct Borders {
    pub top: Option<BorderSpec>,
    pub right: Option<BorderSpec>,
    pub bottom: Option<BorderSpec>,
    pub left: Option<BorderSpec>,
    pub inside_h: Option<BorderSpec>,
    pub inside_v: Option<BorderSpec>,
}

impl Borders {
    pub fn merge_from(&mut self, el: &XmlElement, theme: &Theme) {
        for c in el.child_elements() {
            let spec = BorderSpec::from_xml(c, theme);
            match c.local() {
                "top" => self.top = Some(spec),
                "right" | "end" => self.right = Some(spec),
                "bottom" => self.bottom = Some(spec),
                "left" | "start" => self.left = Some(spec),
                "insideH" => self.inside_h = Some(spec),
                "insideV" => self.inside_v = Some(spec),
                _ => {}
            }
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct CellMargins {
    pub top: Option<f64>,
    pub right: Option<f64>,
    pub bottom: Option<f64>,
    pub left: Option<f64>,
}

impl CellMargins {
    pub fn merge_from(&mut self, el: &XmlElement) {
        for c in el.child_elements() {
            let val = c.get_w_attr("w").and_then(parse_twips_pt);
            match c.local() {
                "top" if val.is_some() => self.top = val,
                "right" | "end" if val.is_some() => self.right = val,
                "bottom" if val.is_some() => self.bottom = val,
                "left" | "start" if val.is_some() => self.left = val,
                _ => {}
            }
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct RunStyle {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub strike: Option<bool>,
    pub dstrike: Option<bool>,
    pub underline: Option<String>,
    pub underline_color: Option<String>,
    pub caps: Option<bool>,
    pub small_caps: Option<bool>,
    pub hidden: Option<bool>,
    pub color: Option<String>,
    pub bg_color: Option<String>,
    pub font_family: Option<String>,
    pub cs_font_family: Option<String>,
    pub font_size_pt: Option<f64>,
    pub vert_align: Option<String>,
    pub spacing_pt: Option<f64>,
    pub rtl: Option<bool>,
    pub border: Option<BorderSpec>,
}

impl RunStyle {
    pub fn effective_font(&self) -> &str {
        if self.rtl == Some(true) {
            self.cs_font_family
                .as_deref()
                .or(self.font_family.as_deref())
                .unwrap_or("Times New Roman")
        } else {
            self.font_family.as_deref().unwrap_or("Times New Roman")
        }
    }

    pub fn apply_rpr(&mut self, rpr: &XmlElement, theme: &Theme) {
        for c in rpr.child_elements() {
            match c.local() {
                "b" => self.bold = Some(parse_bool_on(c)),
                "i" => self.italic = Some(parse_bool_on(c)),
                "strike" => self.strike = Some(parse_bool_on(c)),
                "dstrike" => self.dstrike = Some(parse_bool_on(c)),
                "caps" => self.caps = Some(parse_bool_on(c)),
                "smallCaps" => self.small_caps = Some(parse_bool_on(c)),
                "vanish" => self.hidden = Some(parse_bool_on(c)),
                "rtl" => self.rtl = Some(parse_bool_on(c)),
                "u" => {
                    let val = c.get_w_attr("val").unwrap_or("single");
                    self.underline = Some(val.to_string());
                    if let Some(col) = c.get_w_attr("color") {
                        if is_hex6(col) {
                            self.underline_color = Some(col.to_ascii_uppercase());
                        }
                    }
                }
                "color" => {
                    if let Some(col) = c.get_w_attr("val") {
                        if col.eq_ignore_ascii_case("auto") {
                            self.color = None;
                        } else if is_hex6(col) {
                            self.color = Some(col.to_ascii_uppercase());
                        }
                    } else if let Some(tc) = c.get_w_attr("themeColor") {
                        if let Some(hex) = theme.resolve_color(tc) {
                            self.color = Some(hex);
                        }
                    }
                }
                "highlight" => {
                    if let Some(val) = c.get_w_attr("val") {
                        if val == "none" {
                            self.bg_color = None;
                        } else if let Some(hex) = highlight_to_hex(val) {
                            self.bg_color = Some(hex.to_string());
                        }
                    }
                }
                "shd" => {
                    let val = c.get_w_attr("val").unwrap_or("");
                    if val.eq_ignore_ascii_case("nil") || val.eq_ignore_ascii_case("none") {
                        self.bg_color = None;
                    } else if let Some(fill) = c.get_w_attr("fill") {
                        if fill.eq_ignore_ascii_case("auto") || fill.eq_ignore_ascii_case("none") {
                            self.bg_color = None;
                        } else if is_hex6(fill) {
                            self.bg_color = Some(fill.to_ascii_uppercase());
                        }
                    } else if let Some(tc) = c.get_w_attr("themeFill") {
                        if let Some(hex) = theme.resolve_color(tc) {
                            self.bg_color = Some(hex);
                        }
                    }
                }
                "rFonts" => {
                    let latin = c
                        .get_w_attr("asciiTheme")
                        .and_then(|t| theme.resolve_font(t))
                        .or_else(|| c.get_w_attr("hAnsiTheme").and_then(|t| theme.resolve_font(t)))
                        .or_else(|| c.get_w_attr("ascii"))
                        .or_else(|| c.get_w_attr("hAnsi"));
                    if let Some(f) = latin {
                        let clean = sanitize_css_font(f);
                        if !clean.is_empty() {
                            self.font_family = Some(clean);
                        }
                    }
                    let cs = c
                        .get_w_attr("cstheme")
                        .and_then(|t| theme.resolve_font(t))
                        .or_else(|| c.get_w_attr("cs"));
                    if let Some(f) = cs {
                        let clean = sanitize_css_font(f);
                        if !clean.is_empty() {
                            self.cs_font_family = Some(clean);
                        }
                    }
                }
                "sz" => {
                    if let Some(pt) = c.get_w_attr("val").and_then(parse_half_pt) {
                        if pt > 0.0 {
                            self.font_size_pt = Some(pt);
                        }
                    }
                }
                "vertAlign" => {
                    if let Some(v) = c.get_w_attr("val") {
                        self.vert_align = Some(v.to_string());
                    }
                }
                "spacing" => {
                    if let Some(pt) = c.get_w_attr("val").and_then(parse_twips_pt) {
                        self.spacing_pt = Some(pt);
                    }
                }
                "bdr" => {
                    self.border = Some(BorderSpec::from_xml(c, theme));
                }
                _ => {}
            }
        }
    }

    pub fn is_hidden(&self) -> bool {
        self.hidden == Some(true)
    }

    pub fn to_css_decls_with_bg(&self, parent_bg: Option<&str>) -> String {
        let mut d: Vec<String> = Vec::new();
        let eff_bg = self.bg_color.as_deref().or(parent_bg);
        let color = match &self.color {
            Some(c) => c.as_str(),
            None => {
                if eff_bg.is_some_and(is_dark_hex) {
                    "FFFFFF"
                } else {
                    "000000"
                }
            }
        };
        d.push(format!("color: #{color}"));
        let font = self.effective_font();
        d.push(format!("font-family: '{font}', {}", generic_font_fallback(font)));
        let sz = self.font_size_pt.unwrap_or(10.0);
        d.push(format!("font-size: {}pt", fmt_pt(sz)));
        d.push(format!(
            "font-style: {}",
            if self.italic == Some(true) { "italic" } else { "normal" }
        ));
        d.push(format!(
            "font-weight: {}",
            if self.bold == Some(true) { "bold" } else { "normal" }
        ));
        if let Some(bg) = &self.bg_color {
            d.push(format!("background-color: #{bg}"));
        }
        // Build text-decoration cleanly so buildRedline detects underline double / line-through / line-through double.
        let has_u = self
            .underline
            .as_deref()
            .is_some_and(|u| u != "none");
        let is_u_double = self.underline.as_deref() == Some("double");
        let has_s = self.strike == Some(true);
        let has_ds = self.dstrike == Some(true);
        if has_ds {
            if has_u {
                d.push("text-decoration-line: line-through underline".to_string());
                d.push("text-decoration-style: double".to_string());
            } else {
                d.push("text-decoration: line-through double".to_string());
            }
        } else if has_s && has_u {
            d.push("text-decoration-line: line-through underline".to_string());
            if is_u_double {
                d.push("text-decoration-style: solid".to_string());
            }
        } else if has_s {
            d.push("text-decoration: line-through".to_string());
        } else if has_u {
            if is_u_double {
                d.push("text-decoration: underline double".to_string());
            } else {
                d.push("text-decoration: underline".to_string());
            }
        }
        if let Some(uc) = &self.underline_color {
            if has_u {
                d.push(format!("text-decoration-color: #{uc}"));
            }
        }
        if self.caps == Some(true) {
            d.push("text-transform: uppercase".to_string());
        }
        if self.small_caps == Some(true) {
            d.push("font-variant: small-caps".to_string());
        }
        if let Some(sp) = self.spacing_pt {
            if sp.abs() > 0.01 {
                d.push(format!("letter-spacing: {}pt", fmt_pt(sp)));
            }
        }
        match self.vert_align.as_deref() {
            Some("superscript") => {
                d.push("vertical-align: super".to_string());
                d.push("font-size: 0.7em".to_string());
            }
            Some("subscript") => {
                d.push("vertical-align: sub".to_string());
                d.push("font-size: 0.7em".to_string());
            }
            _ => {}
        }
        if let Some(bdr) = &self.border {
            if bdr.style != "none" {
                d.push(format!("border: {}", bdr.to_css()));
            }
        }
        d.push("margin: 0".to_string());
        d.push("padding: 0".to_string());
        d.join("; ")
    }
}

#[derive(Debug, Clone)]
pub struct TabStop {
    pub align: String,
    pub pos_pt: f64,
    pub leader: Option<String>,
}

pub fn apply_tabs_xml(stops: &mut Vec<TabStop>, tabs_el: &XmlElement) {
    for tab in tabs_el.child_elements() {
        if tab.local() != "tab" {
            continue;
        }
        let val = tab.get_w_attr("val").unwrap_or("left");
        let Some(pos) = tab.get_w_attr("pos").and_then(parse_twips_pt) else {
            continue;
        };
        if val == "clear" {
            stops.retain(|s| (s.pos_pt - pos).abs() > 0.5);
            continue;
        }
        let leader = tab
            .get_w_attr("leader")
            .filter(|l| *l != "none")
            .map(String::from);
        stops.retain(|s| (s.pos_pt - pos).abs() > 0.5);
        stops.push(TabStop {
            align: val.to_string(),
            pos_pt: pos,
            leader,
        });
    }
    stops.sort_by(|a, b| a.pos_pt.partial_cmp(&b.pos_pt).unwrap_or(std::cmp::Ordering::Equal));
}

#[derive(Debug, Clone, Default)]
pub struct ParaStyle {
    pub space_before_pt: Option<f64>,
    pub space_after_pt: Option<f64>,
    pub line_height_css: Option<String>,
    pub min_line_height_pt: Option<f64>,
    pub auto_line_spacing: Option<f64>,
    pub contextual_spacing: Option<bool>,
    pub indent_left_pt: Option<f64>,
    pub indent_right_pt: Option<f64>,
    pub indent_first_pt: Option<f64>,
    pub jc: Option<String>,
    pub borders: Borders,
    pub bg_color: Option<String>,
    pub keep_next: Option<bool>,
    pub keep_lines: Option<bool>,
    pub page_break_before: Option<bool>,
    pub widow_control: Option<bool>,
    pub bidi: Option<bool>,
    pub num_id: Option<String>,
    pub ilvl: Option<i64>,
    pub tab_stops: Vec<TabStop>,
}

impl ParaStyle {
    pub fn apply_ppr(&mut self, ppr: &XmlElement, theme: &Theme) {
        for c in ppr.child_elements() {
            match c.local() {
                "spacing" => {
                    if let Some(b) = c.get_w_attr("before").and_then(parse_twips_pt) {
                        self.space_before_pt = Some(b.max(0.0));
                    }
                    if let Some(a) = c.get_w_attr("after").and_then(parse_twips_pt) {
                        self.space_after_pt = Some(a.max(0.0));
                    }
                    if let Some(line_s) = c.get_w_attr("line") {
                        if let Ok(line_v) = line_s.parse::<f64>() {
                            let rule = c.get_w_attr("lineRule").unwrap_or("auto");
                            match rule {
                                "exact" => {
                                    self.auto_line_spacing = None;
                                    self.min_line_height_pt = None;
                                    self.line_height_css = Some(format!("{}pt", fmt_pt((line_v / 20.0).max(1.0))));
                                }
                                "atLeast" => {
                                    self.auto_line_spacing = None;
                                    self.line_height_css = None;
                                    self.min_line_height_pt = Some((line_v / 20.0).max(1.0));
                                }
                                _ => {
                                    let mult = (line_v / 240.0).max(0.5);
                                    self.auto_line_spacing = Some(mult);
                                    self.min_line_height_pt = None;
                                    self.line_height_css = Some("normal".to_string());
                                }
                            }
                        }
                    }
                }
                "contextualSpacing" => self.contextual_spacing = Some(parse_bool_on(c)),
                "ind" => {
                    if let Some(l) = c
                        .get_w_attr("left")
                        .or_else(|| c.get_w_attr("start"))
                        .and_then(parse_twips_pt)
                    {
                        self.indent_left_pt = Some(l);
                    }
                    if let Some(r) = c
                        .get_w_attr("right")
                        .or_else(|| c.get_w_attr("end"))
                        .and_then(parse_twips_pt)
                    {
                        self.indent_right_pt = Some(r);
                    }
                    if let Some(h) = c.get_w_attr("hanging").and_then(parse_twips_pt) {
                        self.indent_first_pt = Some(-h);
                    } else if let Some(fl) = c.get_w_attr("firstLine").and_then(parse_twips_pt) {
                        self.indent_first_pt = Some(fl);
                    }
                }
                "jc" => {
                    if let Some(v) = c.get_w_attr("val") {
                        let css = match v {
                            "center" => "center",
                            "right" | "end" => "right",
                            "both" | "distribute" => "justify",
                            _ => "left",
                        };
                        self.jc = Some(css.to_string());
                    }
                }
                "pBdr" => self.borders.merge_from(c, theme),
                "shd" => {
                    if let Some(fill) = c.get_w_attr("fill") {
                        if !fill.eq_ignore_ascii_case("auto")
                            && !fill.eq_ignore_ascii_case("none")
                            && is_hex6(fill)
                        {
                            self.bg_color = Some(fill.to_ascii_uppercase());
                        }
                    } else if let Some(tc) = c.get_w_attr("themeFill") {
                        if let Some(hex) = theme.resolve_color(tc) {
                            self.bg_color = Some(hex);
                        }
                    }
                }
                "keepNext" => self.keep_next = Some(parse_bool_on(c)),
                "keepLines" => self.keep_lines = Some(parse_bool_on(c)),
                "pageBreakBefore" => self.page_break_before = Some(parse_bool_on(c)),
                "widowControl" => self.widow_control = Some(parse_bool_on(c)),
                "bidi" => self.bidi = Some(parse_bool_on(c)),
                "numPr" => {
                    if let Some(nid) = c.first_child("numId").and_then(|x| x.get_w_attr("val")) {
                        self.num_id = Some(nid.to_string());
                    }
                    if let Some(il) = c
                        .first_child("ilvl")
                        .and_then(|x| x.get_w_attr("val"))
                        .and_then(|s| s.parse::<i64>().ok())
                    {
                        self.ilvl = Some(il);
                    }
                }
                "tabs" => apply_tabs_xml(&mut self.tab_stops, c),
                _ => {}
            }
        }
    }

    pub fn to_css_decls(
        &self,
        base_run: &RunStyle,
        has_list_marker: bool,
        max_run_font_pt: f64,
        break_before_column: bool,
    ) -> String {
        let mut d: Vec<String> = Vec::new();
        let top = self.space_before_pt.unwrap_or(0.0);
        let bottom = self.space_after_pt.unwrap_or(0.0);
        d.push(format!("margin-top: {}pt", fmt_pt(top)));
        d.push(format!("margin-bottom: {}pt", fmt_pt(bottom)));
        let left = self.indent_left_pt.unwrap_or(0.0);
        let right = self.indent_right_pt.unwrap_or(0.0);
        d.push(format!("margin-left: {}pt", fmt_pt(left)));
        d.push(format!("margin-right: {}pt", fmt_pt(right)));
        if break_before_column {
            d.push("break-before: column".to_string());
            d.push("text-indent: 0".to_string());
        } else if let Some(fl) = self.indent_first_pt {
            if fl.abs() > 0.05 || has_list_marker {
                d.push(format!("text-indent: {}pt", fmt_pt(fl)));
            }
        }
        if let Some(jc) = &self.jc {
            d.push(format!("text-align: {jc}"));
        }
        if let Some(mult) = self.auto_line_spacing {
            d.push(format!("--docx-auto-line-spacing: {mult:.2}"));
        }
        if let Some(min_lh) = self.min_line_height_pt {
            d.push(format!("--docx-min-line-height: {}pt", fmt_pt(min_lh)));
            if min_lh > max_run_font_pt * 1.15 {
                d.push(format!("line-height: {}pt", fmt_pt(min_lh)));
            } else {
                d.push("line-height: normal".to_string());
            }
        } else if let Some(lh) = &self.line_height_css {
            d.push(format!("line-height: {lh}"));
        }
        let font = base_run.effective_font();
        d.push(format!("font-family: '{font}', {}", generic_font_fallback(font)));
        d.push(format!(
            "font-size: {}pt",
            fmt_pt(base_run.font_size_pt.unwrap_or(10.0))
        ));
        if let Some(bg) = &self.bg_color {
            d.push(format!("background-color: #{bg}"));
        }
        if let Some(b) = &self.borders.top {
            d.push(format!("border-top: {}", b.to_css()));
        }
        if let Some(b) = &self.borders.right {
            d.push(format!("border-right: {}", b.to_css()));
        }
        if let Some(b) = &self.borders.bottom {
            d.push(format!("border-bottom: {}", b.to_css()));
        }
        if let Some(b) = &self.borders.left {
            d.push(format!("border-left: {}", b.to_css()));
        }
        d.join("; ")
    }
}

#[derive(Debug, Clone, Default)]
pub struct TableStyleDef {
    pub borders: Borders,
    pub cell_margins: CellMargins,
    pub tbl_ind_pt: Option<f64>,
    pub tbl_layout: Option<String>,
    pub bg_color: Option<String>,
    pub first_row_bg: Option<String>,
    pub first_row_rpr: Option<XmlElement>,
    pub first_row_borders: Borders,
    pub ppr_chain: Vec<XmlElement>,
    pub rpr_chain: Vec<XmlElement>,
}

#[derive(Debug, Clone)]
struct StyleEntry {
    based_on: Option<String>,
    ppr: Option<XmlElement>,
    rpr: Option<XmlElement>,
    tbl_style: TableStyleDef,
}

#[derive(Debug, Clone, Default)]
pub struct RenderStyles {
    pub theme: Theme,
    default_ppr: Option<XmlElement>,
    default_rpr: Option<XmlElement>,
    default_para_style: Option<String>,
    default_table_style: Option<String>,
    styles: BTreeMap<String, StyleEntry>,
}

impl RenderStyles {
    pub fn from_package(pkg: &DocxPackage, main_part: &str) -> Self {
        let theme = Theme::from_package(pkg, main_part);
        let mut rs = Self {
            theme,
            ..Self::default()
        };
        let Some(rel) = pkg.relationships_of_type(main_part, "styles").into_iter().next() else {
            return rs;
        };
        let path = resolve_target(main_part, &rel.target);
        let Ok(doc) = pkg.parse_xml(&path) else {
            return rs;
        };
        if let Some(defs) = doc.root.first_child("docDefaults") {
            rs.default_ppr = defs
                .first_child("pPrDefault")
                .and_then(|x| x.first_child("pPr"))
                .cloned();
            rs.default_rpr = defs
                .first_child("rPrDefault")
                .and_then(|x| x.first_child("rPr"))
                .cloned();
        }
        for st in doc.root.child_elements() {
            if st.local() != "style" {
                continue;
            }
            let Some(id) = st.get_w_attr("styleId") else {
                continue;
            };
            let stype = st.get_w_attr("type").unwrap_or("");
            let is_default = st
                .get_w_attr("default")
                .is_some_and(|v| matches!(v, "1" | "true"));
            if is_default {
                if stype == "paragraph" {
                    rs.default_para_style = Some(id.to_string());
                } else if stype == "table" {
                    rs.default_table_style = Some(id.to_string());
                }
            }
            let mut tbl_style = TableStyleDef::default();
            if let Some(tp) = st.first_child("tblPr") {
                if let Some(b) = tp.first_child("tblBorders") {
                    tbl_style.borders.merge_from(b, &rs.theme);
                }
                if let Some(m) = tp.first_child("tblCellMar") {
                    tbl_style.cell_margins.merge_from(m);
                }
                if let Some(ind) = tp.first_child("tblInd") {
                    let ty = ind.get_w_attr("type").unwrap_or("dxa");
                    if ty == "dxa" || ty.is_empty() {
                        if let Some(pt) = ind.get_w_attr("w").and_then(parse_twips_pt) {
                            tbl_style.tbl_ind_pt = Some(pt);
                        }
                    }
                }
                if let Some(lay) = tp.first_child("tblLayout") {
                    if let Some(ty) = lay.get_w_attr("type") {
                        tbl_style.tbl_layout = Some(ty.to_string());
                    }
                }
            }
            if let Some(tcp) = st.first_child("tcPr") {
                if let Some(shd) = tcp.first_child("shd") {
                    if let Some(fill) = shd.get_w_attr("fill") {
                        if is_hex6(fill) {
                            tbl_style.bg_color = Some(fill.to_ascii_uppercase());
                        }
                    } else if let Some(tc) = shd.get_w_attr("themeFill") {
                        if let Some(hex) = rs.theme.resolve_color(tc) {
                            tbl_style.bg_color = Some(hex);
                        }
                    }
                }
                if let Some(b) = tcp.first_child("tcBorders") {
                    tbl_style.borders.merge_from(b, &rs.theme);
                }
            }
            for tsp in st.child_elements() {
                if tsp.local() != "tblStylePr" {
                    continue;
                }
                if tsp.get_w_attr("type") == Some("firstRow") {
                    if let Some(rpr) = tsp.first_child("rPr") {
                        tbl_style.first_row_rpr = Some(rpr.clone());
                    }
                    if let Some(tcp) = tsp.first_child("tcPr") {
                        if let Some(shd) = tcp.first_child("shd") {
                            if let Some(fill) = shd.get_w_attr("fill") {
                                if is_hex6(fill) {
                                    tbl_style.first_row_bg = Some(fill.to_ascii_uppercase());
                                }
                            } else if let Some(tc) = shd.get_w_attr("themeFill") {
                                if let Some(hex) = rs.theme.resolve_color(tc) {
                                    tbl_style.first_row_bg = Some(hex);
                                }
                            }
                        }
                        if let Some(b) = tcp.first_child("tcBorders") {
                            tbl_style.first_row_borders.merge_from(b, &rs.theme);
                        }
                    }
                }
            }
            rs.styles.insert(
                id.to_string(),
                StyleEntry {
                    based_on: st
                        .first_child("basedOn")
                        .and_then(|x| x.get_w_attr("val"))
                        .map(String::from),
                    ppr: st.first_child("pPr").cloned(),
                    rpr: st.first_child("rPr").cloned(),
                    tbl_style,
                },
            );
        }
        rs
    }

    fn style_chain(&self, style_id: &str) -> Vec<&StyleEntry> {
        let mut chain = Vec::new();
        let mut seen = BTreeSet::new();
        let mut cur = Some(style_id);
        while let Some(id) = cur {
            if !seen.insert(id.to_string()) {
                break;
            }
            if let Some(entry) = self.styles.get(id) {
                chain.push(entry);
                cur = entry.based_on.as_deref();
            } else {
                break;
            }
        }
        chain.reverse();
        chain
    }

    pub fn effective_style_id(&self, ppr: Option<&XmlElement>) -> Option<String> {
        ppr.and_then(|x| x.first_child("pStyle"))
            .and_then(|x| x.get_w_attr("val"))
            .map(String::from)
            .or_else(|| self.default_para_style.clone())
    }

    /// Resolve paragraph style and mark run style BEFORE applying list-level indents, returning:
    /// `(style_id, ps_without_direct_ppr, ps_with_direct_ppr, mark_rs, style_override_mask)`.
    /// `style_override_mask` is `(has_left_after_num, has_first_after_num)` for style-based numbering.
    pub fn resolve_para_base(
        &self,
        ppr: Option<&XmlElement>,
        table_ppr: &[XmlElement],
        table_rpr: Option<&RunStyle>,
    ) -> (Option<String>, ParaStyle, RunStyle, (bool, bool)) {
        let style_id = self.effective_style_id(ppr);
        let mut ps = ParaStyle::default();
        let mut rs = RunStyle::default();
        if let Some(dp) = &self.default_ppr {
            ps.apply_ppr(dp, &self.theme);
        }
        if let Some(dr) = &self.default_rpr {
            rs.apply_rpr(dr, &self.theme);
        }
        for tp in table_ppr {
            ps.apply_ppr(tp, &self.theme);
        }
        if let Some(tr) = table_rpr {
            if tr.bold == Some(true) {
                rs.bold = Some(true);
            }
            if tr.italic == Some(true) {
                rs.italic = Some(true);
            }
            if let Some(c) = &tr.color {
                rs.color = Some(c.clone());
            }
            if let Some(sz) = tr.font_size_pt {
                rs.font_size_pt = Some(sz);
            }
            if let Some(f) = &tr.font_family {
                rs.font_family = Some(f.clone());
            }
        }
        let mut num_idx: Option<usize> = None;
        let mut last_left_idx: Option<usize> = None;
        let mut last_first_idx: Option<usize> = None;
        if let Some(sid) = &style_id {
            for (i, entry) in self.style_chain(sid).into_iter().enumerate() {
                if let Some(ep) = &entry.ppr {
                    if ep
                        .first_child("numPr")
                        .and_then(|n| n.first_child("numId"))
                        .is_some()
                    {
                        num_idx = Some(i);
                    }
                    if let Some(ind) = ep.first_child("ind") {
                        if ind.get_w_attr("left").is_some() || ind.get_w_attr("start").is_some() {
                            last_left_idx = Some(i);
                        }
                        if ind.get_w_attr("hanging").is_some()
                            || ind.get_w_attr("firstLine").is_some()
                        {
                            last_first_idx = Some(i);
                        }
                    }
                    ps.apply_ppr(ep, &self.theme);
                }
                if let Some(er) = &entry.rpr {
                    rs.apply_rpr(er, &self.theme);
                }
            }
        }
        let style_left_overrides_num = match (num_idx, last_left_idx) {
            (Some(ni), Some(li)) => li >= ni,
            _ => false,
        };
        let style_first_overrides_num = match (num_idx, last_first_idx) {
            (Some(ni), Some(fi)) => fi >= ni,
            _ => false,
        };
        if let Some(dp) = ppr {
            if let Some(mr) = dp.first_child("rPr") {
                rs.apply_rpr(mr, &self.theme);
            }
        }
        (style_id, ps, rs, (style_left_overrides_num, style_first_overrides_num))
    }

    pub fn resolve_run(
        &self,
        para_run: &RunStyle,
        rpr: Option<&XmlElement>,
    ) -> (Option<String>, RunStyle) {
        let mut out = para_run.clone();
        // Paragraph-level mark colour/strike/underline belongs to the paragraph mark or list marker,
        // NOT to ordinary plain runs inside the paragraph. Only rStyle / direct rPr colour plain runs.
        let rstyle_id = rpr
            .and_then(|x| x.first_child("rStyle"))
            .and_then(|x| x.get_w_attr("val"))
            .map(String::from);
        if let Some(sid) = &rstyle_id {
            for entry in self.style_chain(sid) {
                if let Some(er) = &entry.rpr {
                    out.apply_rpr(er, &self.theme);
                }
            }
        }
        if let Some(dr) = rpr {
            out.apply_rpr(dr, &self.theme);
        }
        (rstyle_id, out)
    }

    /// Resolve base run style for ordinary text inside a paragraph (without leaking `pPr/rPr`
    /// deletion/insertion marks onto unchanged sibling runs).
    pub fn resolve_para_base_run(
        &self,
        style_id: Option<&str>,
        table_rpr: Option<&RunStyle>,
    ) -> RunStyle {
        let mut rs = RunStyle::default();
        if let Some(dr) = &self.default_rpr {
            rs.apply_rpr(dr, &self.theme);
        }
        if let Some(tr) = table_rpr {
            if tr.bold == Some(true) {
                rs.bold = Some(true);
            }
            if tr.italic == Some(true) {
                rs.italic = Some(true);
            }
            if let Some(c) = &tr.color {
                rs.color = Some(c.clone());
            }
            if let Some(sz) = tr.font_size_pt {
                rs.font_size_pt = Some(sz);
            }
            if let Some(f) = &tr.font_family {
                rs.font_family = Some(f.clone());
            }
        }
        if let Some(sid) = style_id {
            for entry in self.style_chain(sid) {
                if let Some(er) = &entry.rpr {
                    rs.apply_rpr(er, &self.theme);
                }
            }
        }
        rs
    }

    pub fn resolve_table_style(&self, style_id: Option<&str>) -> TableStyleDef {
        let mut out = TableStyleDef::default();
        let chosen = style_id.or(self.default_table_style.as_deref());
        let Some(sid) = chosen else {
            return out;
        };
        for entry in self.style_chain(sid) {
            let ts = &entry.tbl_style;
            if ts.borders.top.is_some() {
                out.borders.top = ts.borders.top.clone();
            }
            if ts.borders.right.is_some() {
                out.borders.right = ts.borders.right.clone();
            }
            if ts.borders.bottom.is_some() {
                out.borders.bottom = ts.borders.bottom.clone();
            }
            if ts.borders.left.is_some() {
                out.borders.left = ts.borders.left.clone();
            }
            if ts.borders.inside_h.is_some() {
                out.borders.inside_h = ts.borders.inside_h.clone();
            }
            if ts.borders.inside_v.is_some() {
                out.borders.inside_v = ts.borders.inside_v.clone();
            }
            if ts.cell_margins.top.is_some() {
                out.cell_margins.top = ts.cell_margins.top;
            }
            if ts.cell_margins.right.is_some() {
                out.cell_margins.right = ts.cell_margins.right;
            }
            if ts.cell_margins.bottom.is_some() {
                out.cell_margins.bottom = ts.cell_margins.bottom;
            }
            if ts.cell_margins.left.is_some() {
                out.cell_margins.left = ts.cell_margins.left;
            }
            if ts.tbl_ind_pt.is_some() {
                out.tbl_ind_pt = ts.tbl_ind_pt;
            }
            if ts.tbl_layout.is_some() {
                out.tbl_layout = ts.tbl_layout.clone();
            }
            if ts.bg_color.is_some() {
                out.bg_color = ts.bg_color.clone();
            }
            if ts.first_row_bg.is_some() {
                out.first_row_bg = ts.first_row_bg.clone();
            }
            if ts.first_row_rpr.is_some() {
                out.first_row_rpr = ts.first_row_rpr.clone();
            }
            if ts.first_row_borders.bottom.is_some() {
                out.first_row_borders.bottom = ts.first_row_borders.bottom.clone();
            }
            if let Some(ppr) = &entry.ppr {
                out.ppr_chain.push(ppr.clone());
            }
            if let Some(rpr) = &entry.rpr {
                out.rpr_chain.push(rpr.clone());
            }
        }
        out
    }

    pub fn num_pr_for_style(&self, style_id: &str) -> (Option<String>, Option<i64>) {
        let mut num_id = None;
        let mut ilvl = None;
        for entry in self.style_chain(style_id) {
            if let Some(np) = entry.ppr.as_ref().and_then(|p| p.first_child("numPr")) {
                if let Some(id) = np.first_child("numId").and_then(|x| x.get_w_attr("val")) {
                    num_id = Some(id.to_string());
                }
                if let Some(l) = np
                    .first_child("ilvl")
                    .and_then(|x| x.get_w_attr("val"))
                    .and_then(|s| s.parse::<i64>().ok())
                {
                    ilvl = Some(l);
                }
            }
        }
        (num_id, ilvl)
    }
}
