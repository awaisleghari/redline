use crate::ir::{
    font_implies_bold, font_implies_italic, is_standalone_page_number, make_tokens_for_text_with_font,
    normalize_margin_signature, normalize_pdf_font_family, normalize_token_text, BlockKind,
    BoxRect, CanonicalDoc, DocTypography, IrBlock, IrToken, OcrPageInput, TextAlign, TokenSource,
};
use pdf_inspector::{PdfLine, PdfRect, TextItem};
use std::collections::{HashMap, HashSet};

#[derive(Debug, Clone)]
pub struct VisualLine {
    pub y_top: f32,
    pub y_bottom: f32,
    pub x_left: f32,
    pub x_right: f32,
    pub avg_font_size: f32,
    pub all_bold: bool,
    pub all_italic: bool,
    pub has_superscript_start: bool,
    pub text: String,
    pub items: Vec<usize>,
    pub bbox: BoxRect,
}

#[derive(Debug, Clone)]
pub struct StyledTextRun {
    pub text: String,
    pub bbox: BoxRect,
    pub font_size: f32,
    pub bold: bool,
    pub italic: bool,
    pub font_family: Option<String>,
    pub confidence: f32,
}

#[derive(Debug, Clone)]
pub struct LineSpan {
    pub text: String,
    pub bbox: BoxRect,
    pub font_size: f32,
    pub bold: bool,
    pub italic: bool,
    pub confidence: f32,
    pub runs: Vec<StyledTextRun>,
}

#[derive(Debug, Clone, Copy)]
pub struct FootnoteRule {
    pub x0: f32,
    pub x1: f32,
    pub y_top: f32,
}

#[derive(Debug, Clone)]
pub struct BorderlessDefRow {
    pub left_lines: Vec<LineSpan>,
    pub right_lines: Vec<LineSpan>,
}

#[derive(Debug, Clone)]
pub struct BorderlessDefTable {
    pub y_top: f32,
    pub rows: Vec<BorderlessDefRow>,
    pub consumed_indices: Vec<usize>,
}

pub fn bbox_top_left(item: &TextItem, page_h: f32) -> BoxRect {
    let top = (page_h - (item.y + item.height)).clamp(0.0, page_h);
    BoxRect {
        page: item.page,
        x: item.x,
        y: top,
        w: item.width.max(0.0),
        h: item.height.max(1.0),
    }
}

pub fn union_item_boxes(page_items: &[TextItem], idxs: &[usize], page_h: f32) -> Option<BoxRect> {
    idxs.iter()
        .filter_map(|&i| page_items.get(i).map(|it| bbox_top_left(it, page_h)))
        .reduce(|a, b| {
            let x0 = a.x.min(b.x);
            let y0 = a.y.min(b.y);
            let x1 = (a.x + a.w).max(b.x + b.w);
            let y1 = (a.y + a.h).max(b.y + b.h);
            BoxRect {
                page: a.page,
                x: x0,
                y: y0,
                w: x1 - x0,
                h: y1 - y0,
            }
        })
}

pub fn build_line_text(page_items: &[TextItem], idxs: &[usize]) -> String {
    let mut out = String::new();
    let mut prev_right: Option<f32> = None;
    for &i in idxs {
        let item = &page_items[i];
        let t = item.text.trim_matches(|c: char| c == '\0');
        if t.is_empty() {
            continue;
        }
        if let Some(pr) = prev_right {
            let gap = item.x - pr;
            let threshold = (item.font_size * 0.14).clamp(1.2, 4.0);
            if gap > threshold
                && !out.ends_with(' ')
                && !t.starts_with(' ')
                && !matches!(
                    t.chars().next(),
                    Some('.' | ',' | ';' | ':' | ')' | ']' | '!' | '?')
                )
            {
                out.push(' ');
            }
        }
        out.push_str(t);
        prev_right = Some(item.x + item.width.max(0.0));
    }
    normalize_token_text(&out)
}

pub fn group_items_into_lines(
    page_items: &[TextItem],
    allowed_indices: &[usize],
    page_h: f32,
) -> Vec<VisualLine> {
    if allowed_indices.is_empty() {
        return Vec::new();
    }
    let mut sorted = allowed_indices.to_vec();
    sorted.sort_by(|&a, &b| {
        page_items[b]
            .line_y()
            .total_cmp(&page_items[a].line_y())
            .then_with(|| page_items[a].x.total_cmp(&page_items[b].x))
    });

    let mut buckets: Vec<(f32, Vec<usize>)> = Vec::new();
    for idx in sorted {
        let ly = page_items[idx].line_y();
        let tol = (page_items[idx].font_size * 0.4).clamp(2.5, 6.0);
        if let Some((ref mut mean_y, ref mut list)) = buckets
            .iter_mut()
            .rev()
            .find(|(my, _)| (*my - ly).abs() <= tol)
        {
            let n = list.len() as f32;
            *mean_y = (*mean_y * n + ly) / (n + 1.0);
            list.push(idx);
        } else {
            buckets.push((ly, vec![idx]));
        }
    }

    let mut lines = Vec::with_capacity(buckets.len());
    for (_, mut idxs) in buckets {
        idxs.sort_by(|&a, &b| page_items[a].x.total_cmp(&page_items[b].x));
        let text = build_line_text(page_items, &idxs);
        if text.trim().is_empty() {
            continue;
        }
        let mut x_left = f32::MAX;
        let mut x_right = f32::MIN;
        let mut y_top = f32::MAX;
        let mut y_bottom = f32::MIN;
        let mut fs_weighted_sum = 0.0f32;
        let mut bold_chars = 0usize;
        let mut italic_chars = 0usize;
        let mut total_chars = 0usize;
        let mut first_non_ws_idx = None;
        let page = page_items[idxs[0]].page;
        for &i in &idxs {
            let it = &page_items[i];
            let trimmed_chars = it.text.trim().chars().count();
            let b = bbox_top_left(it, page_h);
            if trimmed_chars == 0 {
                continue;
            }
            if first_non_ws_idx.is_none() {
                first_non_ws_idx = Some(i);
            }
            x_left = x_left.min(b.x);
            x_right = x_right.max(b.x + b.w);
            y_top = y_top.min(b.y);
            y_bottom = y_bottom.max(b.y + b.h);
            let fs = it.font_size.max(4.0);
            fs_weighted_sum += fs * (trimmed_chars as f32);
            total_chars += trimmed_chars;
            if it.is_bold || font_implies_bold(&it.font) {
                bold_chars += trimmed_chars;
            }
            if it.is_italic || font_implies_italic(&it.font) {
                italic_chars += trimmed_chars;
            }
        }
        if total_chars == 0 || x_left == f32::MAX {
            continue;
        }
        let first_item = &page_items[first_non_ws_idx.unwrap_or(idxs[0])];
        let has_super = first_item.is_script() && first_item.baseline_shift > 0.0;
        let bbox = BoxRect {
            page,
            x: x_left,
            y: y_top,
            w: (x_right - x_left).max(1.0),
            h: (y_bottom - y_top).max(1.0),
        };
        lines.push(VisualLine {
            y_top,
            y_bottom,
            x_left,
            x_right,
            avg_font_size: fs_weighted_sum / (total_chars as f32),
            all_bold: bold_chars * 10 >= total_chars * 8,
            all_italic: italic_chars * 10 >= total_chars * 8,
            has_superscript_start: has_super,
            text,
            items: idxs,
            bbox,
        });
    }
    lines.sort_by(|a, b| {
        a.y_top
            .total_cmp(&b.y_top)
            .then_with(|| a.x_left.total_cmp(&b.x_left))
    });
    lines
}

pub fn looks_like_clause_or_list_start(text: &str) -> bool {
    let t = text.trim_start();
    if t.is_empty() {
        return false;
    }
    if t.starts_with("• ")
        || t.starts_with("- ")
        || t.starts_with("* ")
        || t.starts_with("– ")
    {
        return true;
    }
    if t.starts_with('(') {
        if let Some(close) = t.find(')') {
            if (1..=5).contains(&close) {
                let inner = &t[1..close];
                if inner.chars().all(|c| c.is_ascii_alphanumeric()) {
                    return true;
                }
            }
        }
    }
    let first_word = t.split_whitespace().next().unwrap_or("");
    let w_trim = first_word.trim_end_matches('.');
    if !w_trim.is_empty()
        && w_trim.len() <= 8
        && w_trim.chars().all(|c| c.is_ascii_digit() || c == '.')
        && first_word.contains('.')
    {
        return true;
    }
    let low = first_word.to_ascii_lowercase();
    matches!(
        low.as_str(),
        "section" | "article" | "clause" | "schedule" | "annex" | "exhibit" | "whereas" | "part"
    )
}

pub fn looks_like_definition_start(text: &str) -> bool {
    let t = text.trim_start();
    let Some(first) = t.chars().next() else {
        return false;
    };
    if !matches!(first, '"' | '“') {
        return false;
    }
    let after_open = &t[first.len_utf8()..];
    let Some(close_rel) = after_open.find(['"', '”']) else {
        return false;
    };
    if close_rel == 0 || close_rel > 80 {
        return false;
    }
    let term = after_open[..close_rel].trim();
    let word_count = term.split_whitespace().count();
    if word_count == 0 || word_count > 8 {
        return false;
    }
    let after_close = after_open[close_rel..]
        .trim_start_matches(['"', '”', ',', ':', ' '])
        .to_ascii_lowercase();
    const DEF_STARTERS: &[&str] = &[
        "means",
        "shall mean",
        "has the meaning",
        "have the meaning",
        "refers to",
        "includes",
        "denotes",
        "is defined",
    ];
    DEF_STARTERS
        .iter()
        .any(|s| after_close.starts_with(s))
}

pub fn ends_hard_sentence(text: &str) -> bool {
    let t = text.trim_end();
    matches!(
        t.chars().last(),
        Some('.' | '!' | '?' | ':' | ';' | '”' | '"' | '’' | ')')
    )
}

pub fn ends_incomplete_clause(text: &str) -> bool {
    let t = text.trim_end();
    !matches!(t.chars().last(), Some('.' | '!' | '?' | ':' | ';'))
}

pub fn extract_styled_runs_from_indices(
    page_items: &[TextItem],
    idxs: &[usize],
    page_h: f32,
) -> Vec<StyledTextRun> {
    let mut runs: Vec<StyledTextRun> = Vec::new();
    let mut prev_right: Option<f32> = None;
    let mut saw_space_item = false;

    for &i in idxs {
        let it = &page_items[i];
        let cleaned = normalize_token_text(it.text.trim_matches(|c: char| c == '\0'));
        if cleaned.is_empty() {
            if !it.text.trim_matches(|c: char| c == '\0').is_empty() {
                saw_space_item = true;
                prev_right = Some(it.x + it.width.max(0.0));
            }
            continue;
        }
        let bold = it.is_bold || font_implies_bold(&it.font);
        let italic = it.is_italic || font_implies_italic(&it.font);
        let font_size = it.font_size.max(4.0);
        let font_family = Some(normalize_pdf_font_family(&it.font));
        let bbox = bbox_top_left(it, page_h);

        let gap_exceeded = prev_right
            .map(|pr| (it.x - pr) > (font_size * 0.14).clamp(1.2, 4.0))
            .unwrap_or(false);
        let raw_trimmed = it.text.trim_matches(|c: char| c == '\0');
        let starts_ws = raw_trimmed.starts_with(char::is_whitespace);

        let merged = if !saw_space_item && !gap_exceeded && !starts_ws {
            if let Some(last) = runs.last_mut() {
                let same_style = last.bold == bold
                    && last.italic == italic
                    && (last.font_size - font_size).abs() <= 0.4
                    && last.font_family == font_family;
                if same_style && !last.text.ends_with(char::is_whitespace) {
                    let x0 = last.bbox.x.min(bbox.x);
                    let y0 = last.bbox.y.min(bbox.y);
                    let x1 = (last.bbox.x + last.bbox.w).max(bbox.x + bbox.w);
                    let y1 = (last.bbox.y + last.bbox.h).max(bbox.y + bbox.h);
                    last.bbox = BoxRect {
                        page: bbox.page,
                        x: x0,
                        y: y0,
                        w: (x1 - x0).max(1.0),
                        h: (y1 - y0).max(1.0),
                    };
                    last.text.push_str(&cleaned);
                    true
                } else {
                    false
                }
            } else {
                false
            }
        } else {
            false
        };

        if !merged {
            runs.push(StyledTextRun {
                text: cleaned,
                bbox,
                font_size,
                bold,
                italic,
                font_family,
                confidence: 1.0,
            });
        }
        saw_space_item = raw_trimmed.ends_with(char::is_whitespace);
        prev_right = Some(it.x + it.width.max(0.0));
    }

    runs
}

pub fn line_to_span_from_items(line: &VisualLine, page_items: &[TextItem], page_h: f32) -> LineSpan {
    let runs = extract_styled_runs_from_indices(page_items, &line.items, page_h);
    LineSpan {
        text: line.text.clone(),
        bbox: line.bbox,
        font_size: line.avg_font_size,
        bold: line.all_bold,
        italic: line.all_italic,
        confidence: 1.0,
        runs,
    }
}

pub fn dehyphenate_or_space_join(prev: &str, next: &str) -> String {
    let pt = prev.trim_end();
    let nt = next.trim_start();
    if let Some(stem) = pt.strip_suffix('\u{00AD}') {
        return format!("{stem}{nt}");
    }
    if let Some(stem) = pt.strip_suffix('-') {
        let last_word = pt.split_whitespace().last().unwrap_or("");
        let first_next = nt.split_whitespace().next().unwrap_or("");
        if last_word.len() > 2
            && last_word[..last_word.len() - 1]
                .chars()
                .all(|c| c.is_ascii_lowercase())
            && first_next
                .chars()
                .next()
                .map(|c| c.is_ascii_lowercase())
                .unwrap_or(false)
        {
            return format!("{stem}{nt}");
        }
    }
    if pt.is_empty() {
        nt.to_string()
    } else if nt.is_empty() {
        pt.to_string()
    } else {
        format!("{pt} {nt}")
    }
}

fn dehyphenate_pair_strings(prev: &str, next: &str) -> Option<(String, String)> {
    let pt = prev.trim_end();
    let nt = next.trim_start();
    let mut join_stem: Option<String> = None;
    if let Some(stem) = pt.strip_suffix('\u{00AD}') {
        join_stem = Some(stem.to_string());
    } else if let Some(stem) = pt.strip_suffix('-') {
        let last_word = pt.split_whitespace().last().unwrap_or("");
        let first_next = nt.split_whitespace().next().unwrap_or("");
        if last_word.len() > 2
            && last_word[..last_word.len() - 1]
                .chars()
                .all(|c| c.is_ascii_lowercase())
            && first_next
                .chars()
                .next()
                .map(|c| c.is_ascii_lowercase())
                .unwrap_or(false)
        {
            join_stem = Some(stem.to_string());
        }
    }
    let stem = join_stem?;
    if let Some(first_word_end) = nt.find(char::is_whitespace) {
        let first_next = &nt[..first_word_end];
        let rest = nt[first_word_end..].trim_start();
        Some((format!("{stem}{first_next}"), rest.to_string()))
    } else if !nt.is_empty() {
        Some((format!("{stem}{nt}"), String::new()))
    } else {
        None
    }
}

/// Tokenize paragraph lines while preserving each line's / run's bounding BoxRect,
/// inline font/bold/italic metadata, and resolving line-end hyphenation across lines.
pub fn tokenize_line_spans(spans: &[LineSpan], page: u32, source: TokenSource) -> Vec<IrToken> {
    if spans.is_empty() {
        return Vec::new();
    }
    let mut line_runs: Vec<Vec<StyledTextRun>> = spans
        .iter()
        .map(|s| {
            if !s.runs.is_empty() {
                s.runs.clone()
            } else {
                vec![StyledTextRun {
                    text: s.text.clone(),
                    bbox: s.bbox,
                    font_size: s.font_size,
                    bold: s.bold,
                    italic: s.italic,
                    font_family: None,
                    confidence: s.confidence,
                }]
            }
        })
        .collect();

    for i in 0..line_runs.len().saturating_sub(1) {
        let last_idx = line_runs[i].iter().rposition(|r| !r.text.trim().is_empty());
        let first_idx = line_runs[i + 1].iter().position(|r| !r.text.trim().is_empty());
        if let (Some(li), Some(fi)) = (last_idx, first_idx) {
            let prev_t = line_runs[i][li].text.clone();
            let next_t = line_runs[i + 1][fi].text.clone();
            if let Some((new_prev, new_next)) = dehyphenate_pair_strings(&prev_t, &next_t) {
                line_runs[i][li].text = new_prev;
                line_runs[i + 1][fi].text = new_next;
            }
        }
    }

    let mut out = Vec::new();
    for runs in line_runs {
        for run in runs {
            if run.text.trim().is_empty() {
                continue;
            }
            out.extend(make_tokens_for_text_with_font(
                &run.text,
                page,
                Some(&run.bbox),
                run.font_size,
                run.bold,
                run.italic,
                run.font_family.as_deref(),
                source,
                run.confidence,
            ));
        }
    }
    out
}

pub fn starts_with_footnote_digit_marker(text: &str) -> bool {
    let t = text.trim_start();
    let digit_end = t
        .char_indices()
        .take_while(|&(_, c)| c.is_ascii_digit())
        .last()
        .map(|(idx, c)| idx + c.len_utf8())
        .unwrap_or(0);
    if digit_end == 0 || digit_end > 3 {
        return false;
    }
    let after_digits = &t[digit_end..];
    // Reject decimal section numbers like "1.2 ..."
    if let Some(rest) = after_digits.strip_prefix('.') {
        let rest_after_dot = rest.trim_start();
        if rest_after_dot
            .chars()
            .next()
            .map(|c| c.is_ascii_digit())
            .unwrap_or(false)
        {
            return false;
        }
        // Allow "1. Drafting Note..."
        return rest_after_dot
            .to_ascii_lowercase()
            .starts_with("drafting note");
    }
    let after_opt_paren = after_digits.strip_prefix(')').unwrap_or(after_digits);
    let has_space = after_opt_paren
        .chars()
        .next()
        .map(|c| c.is_whitespace())
        .unwrap_or(false);
    if !has_space {
        return false;
    }
    let body = after_opt_paren.trim_start();
    if body.is_empty() {
        return false;
    }
    body.to_ascii_lowercase().starts_with("drafting note")
        || body
            .chars()
            .next()
            .map(|c| c.is_uppercase())
            .unwrap_or(false)
}

pub fn extract_lower_third_footnote_rules(
    lines: &[PdfLine],
    rects: &[PdfRect],
    page_w: f32,
    page_h: f32,
    stream_min_l: f32,
    stream_max_r: f32,
    is_multi_col: bool,
) -> Vec<FootnoteRule> {
    let col_w = if is_multi_col {
        (stream_max_r - stream_min_l).max(page_w * 0.30)
    } else {
        (stream_max_r - stream_min_l).max(page_w * 0.65)
    };
    let mut rules = Vec::new();
    for l in lines {
        if (l.y1 - l.y2).abs() > 1.5 {
            continue;
        }
        let x0 = l.x1.min(l.x2);
        let x1 = l.x1.max(l.x2);
        let width = x1 - x0;
        let y_pdf = (l.y1 + l.y2) * 0.5;
        let y_top = (page_h - y_pdf).clamp(0.0, page_h);
        if y_top >= page_h * 0.55
            && y_top <= page_h * 0.94
            && width >= col_w * 0.10
            && width <= col_w * 0.55
            && x0 >= stream_min_l - 24.0
            && x1 <= stream_max_r + 24.0
        {
            rules.push(FootnoteRule { x0, x1, y_top });
        }
    }
    for r in rects {
        if r.height > 3.0 || r.width <= r.height * 2.0 {
            continue;
        }
        let x0 = r.x;
        let x1 = r.x + r.width;
        let width = r.width;
        let y_pdf = r.y + r.height * 0.5;
        let y_top = (page_h - y_pdf).clamp(0.0, page_h);
        if y_top >= page_h * 0.55
            && y_top <= page_h * 0.94
            && width >= col_w * 0.10
            && width <= col_w * 0.55
            && x0 >= stream_min_l - 24.0
            && x1 <= stream_max_r + 24.0
        {
            rules.push(FootnoteRule { x0, x1, y_top });
        }
    }
    rules.sort_by(|a, b| a.y_top.total_cmp(&b.y_top));
    rules
}

#[allow(clippy::too_many_arguments)]
pub fn is_footnote_line(
    y_top: f32,
    avg_font_size: f32,
    has_superscript_start: bool,
    text: &str,
    body_font_size: f32,
    page_h: f32,
    rules: &[FootnoteRule],
    in_footnote_zone: bool,
    prev_bottom: f32,
    prev_avg_fs: f32,
) -> bool {
    if y_top < page_h * 0.55 {
        return false;
    }
    // (a) Below a detected lower-third short horizontal separator rule
    if !rules.is_empty()
        && rules.iter().any(|r| y_top >= r.y_top - 2.0)
        && avg_font_size <= body_font_size * 0.96
    {
        return true;
    }
    // (b) Significantly smaller font or superscript start with smaller font
    if avg_font_size <= body_font_size * 0.88
        || (has_superscript_start && avg_font_size <= body_font_size - 0.5)
    {
        return true;
    }
    // (c) Footnote digit marker below body paragraphs in lower third
    if y_top >= page_h * 0.60
        && avg_font_size <= body_font_size * 0.94
        && starts_with_footnote_digit_marker(text)
    {
        return true;
    }
    // Contiguous continuation line inside an already entered footnote zone
    if in_footnote_zone
        && avg_font_size <= body_font_size * 0.96
        && (y_top - prev_bottom) <= prev_avg_fs * 2.2
    {
        return true;
    }
    false
}

fn starts_with_definition_starter(text: &str) -> bool {
    let low = text.trim_start().to_ascii_lowercase();
    const STARTERS: &[&str] = &[
        "means ",
        "means,",
        "shall mean ",
        "shall mean,",
        "has the meaning",
        "have the meaning",
        "includes ",
        "includes,",
        "refers to ",
        "denotes ",
        "is defined ",
        "shall have the meaning",
    ];
    STARTERS.iter().any(|s| low.starts_with(s))
}

fn starts_with_quote(text: &str) -> bool {
    matches!(
        text.trim_start().chars().next(),
        Some('"' | '“' | '\'' | '‘')
    )
}

fn has_unclosed_quote(text: &str) -> bool {
    let opens = text.chars().filter(|c| matches!(c, '"' | '“')).count();
    let closes = text.chars().filter(|c| matches!(c, '"' | '”')).count();
    let straight = text.chars().filter(|&c| c == '"').count();
    if straight > 0 {
        straight % 2 == 1
    } else {
        opens > closes
    }
}

fn starts_lowercase_word(text: &str) -> bool {
    text.trim_start()
        .chars()
        .next()
        .map(|c| c.is_ascii_lowercase())
        .unwrap_or(false)
}

#[derive(Debug, Clone)]
struct HorizontalBand {
    y_top: f32,
    y_bottom: f32,
    avg_font_size: f32,
    items: Vec<usize>, // sorted by x
}

fn group_indices_into_horizontal_bands(
    page_items: &[TextItem],
    indices: &[usize],
    page_h: f32,
) -> Vec<HorizontalBand> {
    if indices.is_empty() {
        return Vec::new();
    }
    let mut sorted = indices.to_vec();
    sorted.sort_by(|&a, &b| {
        page_items[b]
            .line_y()
            .total_cmp(&page_items[a].line_y())
            .then_with(|| page_items[a].x.total_cmp(&page_items[b].x))
    });

    let mut buckets: Vec<(f32, Vec<usize>)> = Vec::new();
    for idx in sorted {
        let ly = page_items[idx].line_y();
        let tol = (page_items[idx].font_size * 0.50).clamp(3.0, 6.5);
        if let Some((ref mut mean_y, ref mut list)) = buckets
            .iter_mut()
            .rev()
            .find(|(my, _)| (*my - ly).abs() <= tol)
        {
            let n = list.len() as f32;
            *mean_y = (*mean_y * n + ly) / (n + 1.0);
            list.push(idx);
        } else {
            buckets.push((ly, vec![idx]));
        }
    }

    let mut bands = Vec::with_capacity(buckets.len());
    for (_, mut idxs) in buckets {
        idxs.sort_by(|&a, &b| page_items[a].x.total_cmp(&page_items[b].x));
        let non_empty: Vec<usize> = idxs
            .into_iter()
            .filter(|&i| !page_items[i].text.trim().is_empty())
            .collect();
        if non_empty.is_empty() {
            continue;
        }
        let mut y_top = f32::MAX;
        let mut y_bottom = f32::MIN;
        let mut fs_sum = 0.0f32;
        for &i in &non_empty {
            let b = bbox_top_left(&page_items[i], page_h);
            y_top = y_top.min(b.y);
            y_bottom = y_bottom.max(b.y + b.h);
            fs_sum += page_items[i].font_size.max(4.0);
        }
        bands.push(HorizontalBand {
            y_top,
            y_bottom,
            avg_font_size: fs_sum / non_empty.len() as f32,
            items: non_empty,
        });
    }
    bands.sort_by(|a, b| a.y_top.total_cmp(&b.y_top));
    bands
}

fn items_to_line_span(page_items: &[TextItem], idxs: &[usize], page_h: f32) -> Option<LineSpan> {
    if idxs.is_empty() {
        return None;
    }
    let text = build_line_text(page_items, idxs);
    if text.trim().is_empty() {
        return None;
    }
    let bbox = union_item_boxes(page_items, idxs, page_h)?;
    let mut fs_sum = 0.0f32;
    let mut bold_chars = 0usize;
    let mut italic_chars = 0usize;
    let mut total_chars = 0usize;
    for &i in idxs {
        let it = &page_items[i];
        fs_sum += it.font_size.max(4.0);
        let c = it.text.trim().chars().count();
        total_chars += c;
        if it.is_bold {
            bold_chars += c;
        }
        if it.is_italic {
            italic_chars += c;
        }
    }
    let runs = extract_styled_runs_from_indices(page_items, idxs, page_h);
    Some(LineSpan {
        text,
        bbox,
        font_size: fs_sum / idxs.len() as f32,
        bold: total_chars > 0 && bold_chars * 10 >= total_chars * 8,
        italic: total_chars > 0 && italic_chars * 10 >= total_chars * 8,
        confidence: 1.0,
        runs,
    })
}

/// Detect borderless two-column Y-aligned key/value definition bands BEFORE `detect_column_gutter`.
/// Returns tables with row-by-row pairs and all consumed `page_items` indices.
pub fn extract_borderless_two_col_definition_rows(
    page_items: &[TextItem],
    indices: &[usize],
    page_w: f32,
    page_h: f32,
) -> Vec<BorderlessDefTable> {
    if indices.len() < 4 || page_w <= 120.0 {
        return Vec::new();
    }

    let bands = group_indices_into_horizontal_bands(page_items, indices, page_h);
    if bands.len() < 2 {
        return Vec::new();
    }

    // Collect candidate right-column X anchors from wide horizontal intra-line gaps.
    let mut right_x_samples: Vec<f32> = Vec::new();
    for b in &bands {
        for win in b.items.windows(2) {
            let left_it = &page_items[win[0]];
            let right_it = &page_items[win[1]];
            let left_end = left_it.x + left_it.width.max(0.0);
            let gap = right_it.x - left_end;
            let min_gap = (b.avg_font_size * 1.4).max(14.0);
            if gap >= min_gap && right_it.x >= page_w * 0.20 && right_it.x <= page_w * 0.72 {
                right_x_samples.push(right_it.x);
            }
        }
    }
    if right_x_samples.len() < 2 {
        return Vec::new();
    }

    // Cluster right_x_samples within +/- 16pt and rank by count
    right_x_samples.sort_by(|a, b| a.total_cmp(b));
    let mut clusters: Vec<(f32, usize)> = Vec::new();
    for rx in right_x_samples {
        if let Some((ref mut mean, ref mut cnt)) =
            clusters.iter_mut().find(|(m, _)| (*m - rx).abs() <= 16.0)
        {
            *mean = (*mean * (*cnt as f32) + rx) / ((*cnt + 1) as f32);
            *cnt += 1;
        } else {
            clusters.push((rx, 1));
        }
    }
    clusters.retain(|(_, cnt)| *cnt >= 2);
    clusters.sort_by_key(|cluster| std::cmp::Reverse(cluster.1));

    let mut claimed: HashSet<usize> = HashSet::new();
    let mut out_tables: Vec<BorderlessDefTable> = Vec::new();

    #[derive(Clone)]
    enum BandKind {
        Crosses,
        Both { left: Vec<usize>, right: Vec<usize> },
        RightOnly { right: Vec<usize> },
        LeftOnly { left: Vec<usize> },
    }

    for (r_x, _) in clusters {
        // Classify each band relative to r_x
        let mut classified: Vec<(usize, BandKind)> = Vec::with_capacity(bands.len());
        for (b_idx, b) in bands.iter().enumerate() {
            if b.items.iter().any(|i| claimed.contains(i)) {
                classified.push((b_idx, BandKind::Crosses));
                continue;
            }
            let crosses = b.items.iter().any(|&i| {
                let it = &page_items[i];
                let x0 = it.x;
                let x1 = it.x + it.width.max(0.0);
                x0 < r_x - 16.0 && x1 > r_x + 12.0
            });
            if crosses {
                classified.push((b_idx, BandKind::Crosses));
                continue;
            }
            let mut left = Vec::new();
            let mut right = Vec::new();
            let mut weird = false;
            for &i in &b.items {
                let it = &page_items[i];
                let x1 = it.x + it.width.max(0.0);
                if it.x < r_x - 12.0 && x1 <= r_x - 3.0 {
                    left.push(i);
                } else if it.x >= r_x - 12.0 {
                    right.push(i);
                } else {
                    weird = true;
                    break;
                }
            }
            if weird {
                classified.push((b_idx, BandKind::Crosses));
                continue;
            }
            match (left.is_empty(), right.is_empty()) {
                (false, false) => {
                    let left_max_x = left
                        .iter()
                        .map(|&i| page_items[i].x + page_items[i].width.max(0.0))
                        .fold(f32::MIN, f32::max);
                    let right_start_x = page_items[right[0]].x;
                    let gap = right_start_x - left_max_x;
                    let min_gap = (b.avg_font_size * 0.95).max(9.0);
                    if gap >= min_gap && (right_start_x - r_x).abs() <= 20.0 {
                        classified.push((b_idx, BandKind::Both { left, right }));
                    } else {
                        classified.push((b_idx, BandKind::Crosses));
                    }
                }
                (true, false) => {
                    let right_start_x = page_items[right[0]].x;
                    if (right_start_x - r_x).abs() <= 18.0 {
                        classified.push((b_idx, BandKind::RightOnly { right }));
                    } else {
                        classified.push((b_idx, BandKind::Crosses));
                    }
                }
                (false, true) => {
                    classified.push((b_idx, BandKind::LeftOnly { left }));
                }
                (true, true) => classified.push((b_idx, BandKind::Crosses)),
            }
        }

        // Partition into contiguous vertical segments broken by Crosses or large vertical jumps
        let mut seg_start = 0usize;
        while seg_start < classified.len() {
            if matches!(classified[seg_start].1, BandKind::Crosses) {
                seg_start += 1;
                continue;
            }
            let mut seg_end = seg_start + 1;
            while seg_end < classified.len() {
                if matches!(classified[seg_end].1, BandKind::Crosses) {
                    break;
                }
                let prev_b = &bands[classified[seg_end - 1].0];
                let cur_b = &bands[classified[seg_end].0];
                let vgap = cur_b.y_top - prev_b.y_bottom;
                if vgap > prev_b.avg_font_size.max(cur_b.avg_font_size) * 3.5 {
                    break;
                }
                seg_end += 1;
            }

            // Parse rows inside segment [seg_start..seg_end)
            struct PartialRow {
                y_top: f32,
                last_y_bot: f32,
                last_fs: f32,
                left_x0: f32,
                left_lines: Vec<LineSpan>,
                right_lines: Vec<LineSpan>,
                indices: Vec<usize>,
                has_empty_left_cont: bool,
            }

            let mut parsed_rows: Vec<PartialRow> = Vec::new();
            let mut cur_row: Option<PartialRow> = None;
            let mut pending_left: Option<(f32, f32, f32, f32, LineSpan, Vec<usize>)> = None;

            for (b_idx, kind) in &classified[seg_start..seg_end] {
                let band = &bands[*b_idx];
                match kind {
                    BandKind::Both { left, right } => {
                        let Some(l_span) = items_to_line_span(page_items, left, page_h) else {
                            continue;
                        };
                        let Some(r_span) = items_to_line_span(page_items, right, page_h) else {
                            continue;
                        };
                        let lx = l_span.bbox.x;

                        // Check if this continues a wrapped 2-line left key + wrapped right definition
                        let mut merged_into_cur = false;
                        if pending_left.is_none() {
                            if let Some(ref mut row) = cur_row {
                                let vgap = band.y_top - row.last_y_bot;
                                let tight = vgap <= row.last_fs * 1.45;
                                let cur_r_text = row
                                    .right_lines
                                    .last()
                                    .map(|s| s.text.as_str())
                                    .unwrap_or("");
                                let cur_l_text = row
                                    .left_lines
                                    .last()
                                    .map(|s| s.text.as_str())
                                    .unwrap_or("");
                                let cur_r_ends = ends_hard_sentence(cur_r_text);
                                let new_r_def = starts_with_definition_starter(&r_span.text);
                                let new_l_quote = starts_with_quote(&l_span.text);
                                let cont_signal = has_unclosed_quote(cur_l_text)
                                    || starts_lowercase_word(&r_span.text);
                                if tight && !cur_r_ends && !new_r_def && !new_l_quote && cont_signal
                                {
                                    row.left_lines.push(l_span.clone());
                                    row.right_lines.push(r_span.clone());
                                    row.last_y_bot = band.y_bottom;
                                    row.last_fs = band.avg_font_size;
                                    row.indices.extend(left.iter().copied());
                                    row.indices.extend(right.iter().copied());
                                    merged_into_cur = true;
                                }
                            }
                        }

                        if !merged_into_cur {
                            if let Some(finished) = cur_row.take() {
                                parsed_rows.push(finished);
                            }
                            let mut left_lines = Vec::new();
                            let mut row_indices = Vec::new();
                            let mut row_y_top = band.y_top;
                            let mut row_lx = lx;
                            if let Some((py_top, py_bot, p_fs, p_lx, p_span, p_idxs)) =
                                pending_left.take()
                            {
                                if band.y_top - py_bot <= p_fs * 1.5 {
                                    row_y_top = py_top;
                                    row_lx = p_lx.min(lx);
                                    left_lines.push(p_span);
                                    row_indices.extend(p_idxs);
                                }
                            }
                            left_lines.push(l_span);
                            row_indices.extend(left.iter().copied());
                            row_indices.extend(right.iter().copied());
                            cur_row = Some(PartialRow {
                                y_top: row_y_top,
                                last_y_bot: band.y_bottom,
                                last_fs: band.avg_font_size,
                                left_x0: row_lx,
                                left_lines,
                                right_lines: vec![r_span],
                                indices: row_indices,
                                has_empty_left_cont: false,
                            });
                        }
                    }
                    BandKind::RightOnly { right } => {
                        let Some(r_span) = items_to_line_span(page_items, right, page_h) else {
                            continue;
                        };
                        if let Some((py_top, py_bot, p_fs, p_lx, p_span, p_idxs)) =
                            pending_left.take()
                        {
                            if band.y_top - py_bot <= p_fs * 1.5 {
                                if let Some(finished) = cur_row.take() {
                                    parsed_rows.push(finished);
                                }
                                let mut row_indices = p_idxs;
                                row_indices.extend(right.iter().copied());
                                cur_row = Some(PartialRow {
                                    y_top: py_top,
                                    last_y_bot: band.y_bottom,
                                    last_fs: band.avg_font_size,
                                    left_x0: p_lx,
                                    left_lines: vec![p_span],
                                    right_lines: vec![r_span],
                                    indices: row_indices,
                                    has_empty_left_cont: false,
                                });
                                continue;
                            }
                        }
                        if let Some(ref mut row) = cur_row {
                            let vgap = band.y_top - row.last_y_bot;
                            if vgap <= row.last_fs * 2.0 {
                                row.right_lines.push(r_span);
                                row.last_y_bot = band.y_bottom;
                                row.last_fs = band.avg_font_size;
                                row.indices.extend(right.iter().copied());
                                row.has_empty_left_cont = true;
                            } else {
                                // Large gap + RightOnly -> end current table block here
                                if let Some(finished) = cur_row.take() {
                                    parsed_rows.push(finished);
                                }
                                break;
                            }
                        }
                    }
                    BandKind::LeftOnly { left } => {
                        let Some(l_span) = items_to_line_span(page_items, left, page_h) else {
                            continue;
                        };
                        if let Some(finished) = cur_row.take() {
                            parsed_rows.push(finished);
                        }
                        pending_left = Some((
                            band.y_top,
                            band.y_bottom,
                            band.avg_font_size,
                            l_span.bbox.x,
                            l_span,
                            left.clone(),
                        ));
                    }
                    BandKind::Crosses => {}
                }
            }
            if let Some(finished) = cur_row.take() {
                parsed_rows.push(finished);
            }

            if parsed_rows.len() >= 2 {
                // Validate key/value definitions structure (not 2-column prose!)
                let mut total_left_words = 0usize;
                let mut max_left_words = 0usize;
                let mut max_left_chars = 0usize;
                let mut min_lx = f32::MAX;
                let mut max_lx = f32::MIN;
                let mut def_starter_count = 0usize;
                let mut quoted_left_count = 0usize;
                let mut upper_left_count = 0usize;
                let mut wrapped_empty_left_count = 0usize;
                let mut prose_like_left_count = 0usize;

                for row in &parsed_rows {
                    let l_joined = row
                        .left_lines
                        .iter()
                        .map(|s| s.text.as_str())
                        .collect::<Vec<_>>()
                        .join(" ");
                    let r_first = row
                        .right_lines
                        .first()
                        .map(|s| s.text.as_str())
                        .unwrap_or("");
                    let l_words = l_joined.split_whitespace().count();
                    total_left_words += l_words;
                    max_left_words = max_left_words.max(l_words);
                    max_left_chars = max_left_chars.max(l_joined.len());
                    min_lx = min_lx.min(row.left_x0);
                    max_lx = max_lx.max(row.left_x0);

                    if starts_with_definition_starter(r_first) {
                        def_starter_count += 1;
                    }
                    if starts_with_quote(&l_joined) {
                        quoted_left_count += 1;
                    }
                    if l_joined
                        .trim_start()
                        .chars()
                        .next()
                        .map(|c| c.is_uppercase() || c.is_ascii_digit())
                        .unwrap_or(false)
                    {
                        upper_left_count += 1;
                    }
                    if row.has_empty_left_cont {
                        wrapped_empty_left_count += 1;
                    }
                    if l_words >= 7 || starts_lowercase_word(&l_joined) {
                        prose_like_left_count += 1;
                    }
                }

                let avg_left_words = (total_left_words as f32) / (parsed_rows.len() as f32);
                let x_aligned = (max_lx - min_lx) <= 36.0;
                let short_keys = max_left_words <= 10 && max_left_chars <= 95 && avg_left_words <= 6.0;
                let strong_def_signal = (def_starter_count >= 1
                    && (def_starter_count * 2 >= parsed_rows.len() || quoted_left_count >= 1))
                    || quoted_left_count >= 2
                    || (wrapped_empty_left_count >= 1
                        && avg_left_words <= 4.0
                        && upper_left_count == parsed_rows.len()
                        && prose_like_left_count == 0);

                if x_aligned && short_keys && strong_def_signal && prose_like_left_count == 0 {
                    let y_top = parsed_rows.first().map(|r| r.y_top).unwrap_or(0.0);
                    let mut consumed = Vec::new();
                    let mut rows = Vec::with_capacity(parsed_rows.len());
                    for pr in parsed_rows {
                        for idx in pr.indices {
                            claimed.insert(idx);
                            consumed.push(idx);
                        }
                        rows.push(BorderlessDefRow {
                            left_lines: pr.left_lines,
                            right_lines: pr.right_lines,
                        });
                    }
                    out_tables.push(BorderlessDefTable {
                        y_top,
                        rows,
                        consumed_indices: consumed,
                    });
                }
            }

            seg_start = seg_end;
        }
    }

    out_tables.sort_by(|a, b| a.y_top.total_cmp(&b.y_top));
    out_tables
}

fn is_all_caps_heading(text: &str) -> bool {
    let t = text.trim();
    if t.is_empty() || t.len() >= 90 || ends_hard_sentence(t) {
        return false;
    }
    let mut alpha = 0usize;
    for c in t.chars() {
        if c.is_alphabetic() {
            if !c.is_uppercase() {
                return false;
            }
            alpha += 1;
        }
    }
    alpha >= 3
}

/// Merge browser OCR outputs for scanned / Mode-3 pages directly into `CanonicalDoc`.
/// Strips top/bottom 11% standalone page numbers and repeated running margins,
/// classifies Headings / Paragraphs / lower-third Footnotes, preserves TokenSource::Ocr
/// coordinates and confidence, and updates monotonic block IDs & raw_tokens.
pub fn merge_ocr_pages(doc: &mut CanonicalDoc, pages: &[OcrPageInput]) {
    if pages.is_empty() {
        return;
    }

    let replaced_pages: HashSet<u32> = pages.iter().map(|p| p.page).collect();

    let retain_non_ocr_blocks = |blocks: &mut Vec<IrBlock>| {
        blocks.retain_mut(|b| {
            if b.kind == BlockKind::TableRow {
                return !replaced_pages.contains(&b.page);
            }
            b.tokens.retain(|t| !replaced_pages.contains(&t.page));
            if b.tokens.is_empty() {
                false
            } else {
                b.page = b.tokens[0].page;
                true
            }
        });
    };
    retain_non_ocr_blocks(&mut doc.body_blocks);
    retain_non_ocr_blocks(&mut doc.footnote_blocks);

    // Count repeating margin signatures across OCR pages when >= 2 OCR pages exist
    let mut repeated_ocr_margins: HashSet<(&'static str, String)> = HashSet::new();
    if pages.len() >= 2 {
        let mut counts: HashMap<(&'static str, String), usize> = HashMap::new();
        for op in pages {
            let mut seen_on_page: HashSet<(&'static str, String)> = HashSet::new();
            for l in &op.lines {
                let edge = if l.y <= op.height_pt * 0.11 {
                    Some("top")
                } else if l.y + l.h >= op.height_pt * 0.89 {
                    Some("bottom")
                } else {
                    None
                };
                if let Some(edge) = edge {
                    let sig = normalize_margin_signature(&l.text);
                    if !sig.is_empty() {
                        seen_on_page.insert((edge, sig));
                    }
                }
            }
            for pair in seen_on_page {
                *counts.entry(pair).or_insert(0) += 1;
            }
        }
        for (pair, c) in counts {
            if c >= 2 && c * 10 >= pages.len() * 4 {
                repeated_ocr_margins.insert(pair);
            }
        }
    }

    let mut new_body_blocks: Vec<IrBlock> = Vec::new();
    let mut new_footnote_blocks: Vec<IrBlock> = Vec::new();

    let mut sorted_pages: Vec<&OcrPageInput> = pages.iter().collect();
    sorted_pages.sort_by_key(|p| p.page);

    for op in sorted_pages {
        let mut sorted_lines = op.lines.clone();
        sorted_lines.sort_by(|a, b| a.y.total_cmp(&b.y).then_with(|| a.x.total_cmp(&b.x)));

        struct OcrVisualLine {
            y_top: f32,
            y_bottom: f32,
            x_left: f32,
            x_right: f32,
            avg_h: f32,
            confidence: f32,
            text: String,
        }

        // Group OCR boxes lying on the same horizontal line
        struct Bucket {
            mean_y: f32,
            frags: Vec<(f32, f32, f32, f32, f32, String)>, // x, y, w, h, conf, text
        }
        let mut buckets: Vec<Bucket> = Vec::new();
        for ol in sorted_lines {
            let txt = normalize_token_text(&ol.text);
            if txt.is_empty() {
                continue;
            }
            let tol = (ol.h * 0.55).clamp(4.0, 12.0);
            if let Some(b) = buckets
                .iter_mut()
                .rev()
                .find(|b| (b.mean_y - ol.y).abs() <= tol)
            {
                let n = b.frags.len() as f32;
                b.mean_y = (b.mean_y * n + ol.y) / (n + 1.0);
                b.frags
                    .push((ol.x, ol.y, ol.w.max(1.0), ol.h.max(1.0), ol.confidence, txt));
            } else {
                buckets.push(Bucket {
                    mean_y: ol.y,
                    frags: vec![(ol.x, ol.y, ol.w.max(1.0), ol.h.max(1.0), ol.confidence, txt)],
                });
            }
        }

        let mut non_margin_lines: Vec<OcrVisualLine> = Vec::new();
        for mut b in buckets {
            b.frags.sort_by(|a, c| a.0.total_cmp(&c.0));
            let mut joined = String::new();
            let mut x_left = f32::MAX;
            let mut x_right = f32::MIN;
            let mut y_top = f32::MAX;
            let mut y_bottom = f32::MIN;
            let mut h_sum = 0.0f32;
            let mut conf_sum = 0.0f32;
            for (idx, (x, y, w, h, conf, t)) in b.frags.iter().enumerate() {
                if idx > 0 {
                    joined.push(' ');
                }
                joined.push_str(t);
                x_left = x_left.min(*x);
                x_right = x_right.max(*x + *w);
                y_top = y_top.min(*y);
                y_bottom = y_bottom.max(*y + *h);
                h_sum += *h;
                conf_sum += *conf;
            }
            let n = b.frags.len() as f32;
            let avg_h = h_sum / n;
            let avg_conf = conf_sum / n;
            let line_text = normalize_token_text(&joined);
            if line_text.is_empty() {
                continue;
            }

            let edge = if y_top <= op.height_pt * 0.11 {
                Some("top")
            } else if y_bottom >= op.height_pt * 0.89 {
                Some("bottom")
            } else {
                None
            };
            if let Some(edge) = edge {
                let norm = normalize_margin_signature(&line_text);
                if is_standalone_page_number(&norm)
                    || repeated_ocr_margins.contains(&(edge, norm))
                {
                    doc.stripped_margins += 1;
                    continue;
                }
            }

            non_margin_lines.push(OcrVisualLine {
                y_top,
                y_bottom,
                x_left,
                x_right,
                avg_h,
                confidence: avg_conf,
                text: line_text,
            });
        }

        if non_margin_lines.is_empty() {
            continue;
        }
        non_margin_lines.sort_by(|a, b| {
            a.y_top
                .total_cmp(&b.y_top)
                .then_with(|| a.x_left.total_cmp(&b.x_left))
        });

        let mut heights: Vec<f32> = non_margin_lines.iter().map(|l| l.avg_h).collect();
        heights.sort_by(|a, b| a.total_cmp(b));
        let median_h = heights[heights.len() / 2].max(6.0);
        let stream_max_r = non_margin_lines
            .iter()
            .map(|l| l.x_right)
            .fold(0.0f32, f32::max);
        let stream_min_l = non_margin_lines
            .iter()
            .map(|l| l.x_left)
            .fold(op.width_pt, f32::min);

        struct AssembledPara {
            is_footnote: bool,
            is_heading: bool,
            y_bottom: f32,
            last_h: f32,
            last_x_right: f32,
            last_text: String,
            font_size_pt: f32,
            spans: Vec<LineSpan>,
        }

        let mut in_footnote_zone = false;
        let mut prev_foot_bottom = 0.0f32;
        let mut prev_foot_h = median_h;
        let mut cur: Option<AssembledPara> = None;

        let flush_para = |p: AssembledPara,
                          page: u32,
                          body_out: &mut Vec<IrBlock>,
                          foot_out: &mut Vec<IrBlock>| {
            let tokens = tokenize_line_spans(&p.spans, page, TokenSource::Ocr);
            if tokens.is_empty() {
                return;
            }
            if p.is_footnote {
                foot_out.push(IrBlock {
                    id: 0,
                    kind: BlockKind::Paragraph,
                    level: None,
                    cells: None,
                    tokens,
                    page,
                    align: TextAlign::Left,
                    indent_left_pt: 0.0,
                    first_line_indent_pt: 0.0,
                    space_before_pt: 0.0,
                    space_after_pt: 4.0,
                    line_height_pt: (p.font_size_pt * 1.3).max(11.0),
                    font_size_pt: Some(p.font_size_pt),
                });
            } else {
                let (kind, level) = if p.is_heading {
                    (BlockKind::Heading, Some(2))
                } else {
                    (BlockKind::Paragraph, None)
                };
                body_out.push(IrBlock {
                    id: 0,
                    kind,
                    level,
                    cells: None,
                    tokens,
                    page,
                    align: TextAlign::Left,
                    indent_left_pt: 0.0,
                    first_line_indent_pt: 0.0,
                    space_before_pt: if p.is_heading { 6.0 } else { 0.0 },
                    space_after_pt: 6.0,
                    line_height_pt: (p.font_size_pt * 1.35).max(12.0),
                    font_size_pt: Some(p.font_size_pt),
                });
            }
        };

        for line in non_margin_lines {
            let is_footnote = line.y_top >= op.height_pt * 0.58
                && (line.avg_h <= median_h * 0.86
                    || (line.y_top >= op.height_pt * 0.62
                        && line.avg_h <= median_h * 0.94
                        && starts_with_footnote_digit_marker(&line.text))
                    || (in_footnote_zone
                        && line.avg_h <= median_h * 0.96
                        && (line.y_top - prev_foot_bottom) <= prev_foot_h * 2.2));
            if is_footnote {
                in_footnote_zone = true;
                prev_foot_bottom = line.y_bottom;
                prev_foot_h = line.avg_h;
            } else {
                in_footnote_zone = false;
            }

            let is_heading = !is_footnote
                && ((line.avg_h >= median_h * 1.22 && line.text.len() < 120)
                    || is_all_caps_heading(&line.text));

            let fs = (line.avg_h * 0.90).clamp(6.0, 48.0);
            let span = LineSpan {
                text: line.text.clone(),
                bbox: BoxRect {
                    page: op.page,
                    x: line.x_left,
                    y: line.y_top,
                    w: (line.x_right - line.x_left).max(1.0),
                    h: (line.y_bottom - line.y_top).max(1.0),
                },
                font_size: fs,
                bold: is_heading,
                italic: false,
                confidence: line.confidence,
                runs: Vec::new(),
            };

            let should_merge = if let Some(ref prev) = cur {
                let vgap = line.y_top - prev.y_bottom;
                let line_close = vgap <= prev.last_h * 1.65;
                let same_foot = prev.is_footnote == is_footnote;
                let new_footnote_marker =
                    is_footnote && starts_with_footnote_digit_marker(&line.text);
                let not_new_clause = !looks_like_clause_or_list_start(&line.text)
                    && !looks_like_definition_start(&line.text)
                    && !new_footnote_marker;
                let prev_fills =
                    prev.last_x_right >= (stream_max_r - 75.0).max(stream_min_l + 150.0);
                line_close
                    && !prev.is_heading
                    && !is_heading
                    && same_foot
                    && not_new_clause
                    && (prev_fills || ends_incomplete_clause(&prev.last_text))
            } else {
                false
            };

            if should_merge {
                if let Some(ref mut prev) = cur {
                    prev.y_bottom = prev.y_bottom.max(line.y_bottom);
                    prev.last_x_right = line.x_right;
                    prev.last_text = line.text;
                    prev.spans.push(span);
                }
            } else {
                if let Some(finished) = cur.take() {
                    flush_para(
                        finished,
                        op.page,
                        &mut new_body_blocks,
                        &mut new_footnote_blocks,
                    );
                }
                cur = Some(AssembledPara {
                    is_footnote,
                    is_heading,
                    y_bottom: line.y_bottom,
                    last_h: line.avg_h,
                    last_x_right: line.x_right,
                    last_text: line.text,
                    font_size_pt: fs,
                    spans: vec![span],
                });
            }
        }

        if let Some(finished) = cur.take() {
            flush_para(
                finished,
                op.page,
                &mut new_body_blocks,
                &mut new_footnote_blocks,
            );
        }
    }

    if doc.typography.is_none() && !pages.is_empty() {
        doc.typography = Some(DocTypography {
            page_width_pt: pages[0].width_pt.max(200.0),
            page_height_pt: pages[0].height_pt.max(200.0),
            ..DocTypography::default()
        });
    }

    doc.body_blocks.extend(new_body_blocks);
    doc.footnote_blocks.extend(new_footnote_blocks);

    // Rust sort_by_key is stable: untouched digital pages retain exact column/table order
    doc.body_blocks.sort_by_key(|b| b.page);
    doc.footnote_blocks.sort_by_key(|b| b.page);

    for (idx, b) in doc.body_blocks.iter_mut().enumerate() {
        b.id = idx as u32;
    }
    for (idx, b) in doc.footnote_blocks.iter_mut().enumerate() {
        b.id = idx as u32;
    }

    doc.raw_tokens = doc
        .body_blocks
        .iter()
        .chain(doc.footnote_blocks.iter())
        .map(|b| b.tokens.len() as u32)
        .sum();
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ir::{make_tokens_for_text, DocKind, OcrLineInput};

    #[test]
    fn merge_ocr_pages_strips_edge_page_numbers_and_routes_footnotes_and_preserves_ids() {
        let mut doc = CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: 2,
            body_blocks: vec![
                IrBlock {
                    id: 0,
                    kind: BlockKind::Paragraph,
                    level: None,
                    cells: None,
                    tokens: make_tokens_for_text(
                        "Page 1 digital text.",
                        1,
                        Some(&BoxRect {
                            page: 1,
                            x: 72.0,
                            y: 100.0,
                            w: 200.0,
                            h: 11.0,
                        }),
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
                    space_after_pt: 0.0,
                    line_height_pt: 0.0,
                    font_size_pt: None,
                },
                IrBlock {
                    id: 1,
                    kind: BlockKind::Paragraph,
                    level: None,
                    cells: None,
                    tokens: make_tokens_for_text(
                        "stale hidden 3 Tr text",
                        2,
                        None,
                        11.0,
                        false,
                        false,
                        TokenSource::NativePdf,
                        1.0,
                    ),
                    page: 2,
                    align: TextAlign::Left,
                    indent_left_pt: 0.0,
                    first_line_indent_pt: 0.0,
                    space_before_pt: 0.0,
                    space_after_pt: 0.0,
                    line_height_pt: 0.0,
                    font_size_pt: None,
                },
            ],
            footnote_blocks: Vec::new(),
            stripped_margins: 0,
            raw_tokens: 8,
            typography: None,
        };

        let ocr_pages = vec![OcrPageInput {
            page: 2,
            width_pt: 612.0,
            height_pt: 792.0,
            lines: vec![
                OcrLineInput {
                    text: "Page 24".to_string(),
                    x: 280.0,
                    y: 24.0,
                    w: 50.0,
                    h: 11.0,
                    confidence: 0.99,
                },
                OcrLineInput {
                    text: "EXECUTION PAGE".to_string(),
                    x: 72.0,
                    y: 95.0,
                    w: 150.0,
                    h: 16.0,
                    confidence: 0.97,
                },
                OcrLineInput {
                    text: "Signed on behalf of the Buyer.".to_string(),
                    x: 72.0,
                    y: 140.0,
                    w: 260.0,
                    h: 12.0,
                    confidence: 0.95,
                },
                OcrLineInput {
                    text: "1 Drafting Note: Witnessed in duplicate.".to_string(),
                    x: 72.0,
                    y: 660.0,
                    w: 240.0,
                    h: 10.0,
                    confidence: 0.94,
                },
                OcrLineInput {
                    text: "- 24 -".to_string(),
                    x: 285.0,
                    y: 745.0,
                    w: 40.0,
                    h: 11.0,
                    confidence: 0.98,
                },
            ],
        }];

        merge_ocr_pages(&mut doc, &ocr_pages);

        assert_eq!(doc.stripped_margins, 2);
        assert_eq!(doc.body_blocks.len(), 3);
        assert_eq!(doc.footnote_blocks.len(), 1);
        assert_eq!(doc.body_blocks[1].kind, BlockKind::Heading);
        assert_eq!(doc.body_blocks[2].kind, BlockKind::Paragraph);
        assert!(doc
            .body_blocks
            .iter()
            .flat_map(|b| b.tokens.iter())
            .all(|t| t.raw != "stale"));
        assert!(doc
            .body_blocks
            .iter()
            .filter(|b| b.page == 2)
            .flat_map(|b| b.tokens.iter())
            .all(|t| t.source == TokenSource::Ocr && t.confidence > 0.9));
        for (idx, b) in doc.body_blocks.iter().enumerate() {
            assert_eq!(b.id, idx as u32);
        }
        assert_eq!(
            doc.raw_tokens,
            doc.body_blocks
                .iter()
                .chain(doc.footnote_blocks.iter())
                .map(|b| b.tokens.len() as u32)
                .sum::<u32>()
        );
    }
}
