use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub enum DocKind {
    Pdf,
    Docx,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub enum TokenSource {
    NativePdf,
    Ocr,
    Docx,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum OcrReason {
    Scanned,
    LowText,
    InvisibleTextLayer,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "PascalCase")]
pub enum BlockKind {
    Heading,
    Paragraph,
    TableRow,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum TextAlign {
    #[default]
    Left,
    Center,
    Right,
    Justify,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct StyledRun {
    pub text: String,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub font_size: Option<f32>,
    #[serde(default)]
    pub font_family: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DocTypography {
    pub page_width_pt: f32,
    pub page_height_pt: f32,
    pub margin_left_pt: f32,
    pub margin_right_pt: f32,
    pub margin_top_pt: f32,
    pub margin_bottom_pt: f32,
    pub body_font_family: String,
    pub body_font_size_pt: f32,
    pub body_line_height_pt: f32,
}

impl Default for DocTypography {
    fn default() -> Self {
        Self {
            page_width_pt: 612.0,
            page_height_pt: 792.0,
            margin_left_pt: 72.0,
            margin_right_pt: 72.0,
            margin_top_pt: 72.0,
            margin_bottom_pt: 72.0,
            body_font_family: "Times New Roman".to_string(),
            body_font_size_pt: 11.0,
            body_line_height_pt: 14.0,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct IrToken {
    pub raw: String,
    pub norm: String,
    pub page: u32,
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
    pub font_size: f32,
    pub bold: bool,
    pub italic: bool,
    pub caps: bool,
    pub source: TokenSource,
    pub confidence: f32,
    #[serde(default)]
    pub font_family: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct IrBlock {
    pub id: u32,
    pub kind: BlockKind,
    #[serde(default)]
    pub level: Option<u8>,
    #[serde(default)]
    pub cells: Option<Vec<Vec<IrToken>>>,
    pub tokens: Vec<IrToken>,
    pub page: u32,
    #[serde(default)]
    pub align: TextAlign,
    #[serde(default)]
    pub indent_left_pt: f32,
    #[serde(default)]
    pub first_line_indent_pt: f32,
    #[serde(default)]
    pub space_before_pt: f32,
    #[serde(default)]
    pub space_after_pt: f32,
    #[serde(default)]
    pub line_height_pt: f32,
    #[serde(default)]
    pub font_size_pt: Option<f32>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CanonicalDoc {
    pub source_kind: DocKind,
    pub page_count: u32,
    pub body_blocks: Vec<IrBlock>,
    pub footnote_blocks: Vec<IrBlock>,
    pub stripped_margins: u32,
    pub raw_tokens: u32,
    #[serde(default)]
    pub typography: Option<DocTypography>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct OcrPageNeed {
    pub page: u32,
    pub reasons: Vec<OcrReason>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PageFingerprint {
    pub page: u32,
    pub digest: String,
    pub has_raster_or_vector: bool,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PdfAnalysis {
    pub doc: CanonicalDoc,
    pub pages_needing_ocr: Vec<OcrPageNeed>,
    pub visual_fingerprints: Vec<PageFingerprint>,
    pub has_tr3_pages: bool,
    pub table_pages: Vec<u32>,
    pub multi_column_pages: Vec<u32>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct OcrLineInput {
    pub text: String,
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
    pub confidence: f32,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct OcrPageInput {
    pub page: u32,
    pub width_pt: f32,
    pub height_pt: f32,
    pub lines: Vec<OcrLineInput>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PageBox {
    pub page: u32,
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
}

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct DiffCounts {
    pub insertions: u32,
    pub deletions: u32,
    pub moves: u32,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DiffHunk {
    pub op: String,
    pub stream: String,
    #[serde(default)]
    pub move_id: Option<u32>,
    pub text: String,
    pub normalized: String,
    pub token_count: u32,
    pub orig_boxes: Vec<PageBox>,
    pub mod_boxes: Vec<PageBox>,
    #[serde(default)]
    pub runs: Vec<StyledRun>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PageMatch {
    #[serde(default)]
    pub orig_page: Option<u32>,
    #[serde(default)]
    pub mod_page: Option<u32>,
    pub kind: String,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct RenderedRedlineBlock {
    pub id: u32,
    pub kind: String,
    #[serde(default)]
    pub level: Option<u8>,
    pub stream: String,
    pub hunks: Vec<DiffHunk>,
    #[serde(default)]
    pub cells: Option<Vec<Vec<DiffHunk>>>,
    #[serde(default)]
    pub align: TextAlign,
    #[serde(default)]
    pub indent_left_pt: f32,
    #[serde(default)]
    pub first_line_indent_pt: f32,
    #[serde(default)]
    pub space_before_pt: f32,
    #[serde(default)]
    pub space_after_pt: f32,
    #[serde(default)]
    pub line_height_pt: f32,
    #[serde(default)]
    pub font_size_pt: Option<f32>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PdfCompareOutput {
    pub orig_tokens: u32,
    pub mod_tokens: u32,
    pub body_hunks: Vec<DiffHunk>,
    pub footnote_hunks: Vec<DiffHunk>,
    pub counts: DiffCounts,
    pub page_map: Vec<PageMatch>,
    pub body_blocks: Vec<RenderedRedlineBlock>,
    pub footnote_blocks: Vec<RenderedRedlineBlock>,
    #[serde(default)]
    pub typography: Option<DocTypography>,
}

#[derive(Debug, Clone, Copy)]
pub struct BoxRect {
    pub page: u32,
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
}

/// Normalize typography artifacts (soft hyphens, NBSP, smart quotes, ligatures,
/// dashes) while preserving alphanumeric characters, case, and punctuation.
pub fn normalize_token_text(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len());
    for ch in raw.chars() {
        match ch {
            '\u{00AD}' | '\u{200B}' | '\u{200C}' | '\u{200D}' | '\u{FEFF}' => {}
            '\u{00A0}' | '\u{2007}' | '\u{202F}' | '\u{2009}' => out.push(' '),
            '\u{2018}' | '\u{2019}' | '\u{201B}' | '\u{2032}' => out.push('\''),
            '\u{201C}' | '\u{201D}' | '\u{201F}' | '\u{2033}' => out.push('"'),
            '\u{2013}' | '\u{2014}' | '\u{2212}' => out.push('-'),
            '\u{FB00}' => out.push_str("ff"),
            '\u{FB01}' => out.push_str("fi"),
            '\u{FB02}' => out.push_str("fl"),
            '\u{FB03}' => out.push_str("ffi"),
            '\u{FB04}' => out.push_str("ffl"),
            _ => out.push(ch),
        }
    }
    out.trim().to_string()
}

/// Normalize header/footer candidate text for cross-page comparison:
/// replace digit runs and short roman numerals with `#`, collapse spaces, lowercase.
pub fn normalize_margin_signature(line: &str) -> String {
    let norm = normalize_token_text(line).to_lowercase();
    let mut result = String::with_capacity(norm.len());
    let mut in_space = false;
    let mut token_buf = String::new();

    let flush_word = |buf: &mut String, dest: &mut String| {
        if buf.is_empty() {
            return;
        }
        if is_short_roman(buf) {
            dest.push('#');
        } else {
            let mut prev_digit = false;
            for ch in buf.chars() {
                if ch.is_ascii_digit() {
                    if !prev_digit {
                        dest.push('#');
                        prev_digit = true;
                    }
                } else {
                    prev_digit = false;
                    dest.push(ch);
                }
            }
        }
        buf.clear();
    };

    for ch in norm.chars() {
        if ch.is_alphanumeric() {
            token_buf.push(ch);
            in_space = false;
        } else {
            flush_word(&mut token_buf, &mut result);
            if ch.is_whitespace() {
                if !in_space && !result.is_empty() {
                    result.push(' ');
                    in_space = true;
                }
            } else {
                result.push(ch);
                in_space = false;
            }
        }
    }
    flush_word(&mut token_buf, &mut result);
    result.trim().to_string()
}

fn is_short_roman(s: &str) -> bool {
    !s.is_empty()
        && s.len() <= 7
        && s.chars()
            .all(|c| matches!(c, 'i' | 'v' | 'x' | 'l' | 'c'))
        && (s == "i"
            || (s.len() >= 2
                && matches!(
                    s,
                    "ii" | "iii"
                        | "iv"
                        | "vi"
                        | "vii"
                        | "viii"
                        | "ix"
                        | "xi"
                        | "xii"
                        | "xiii"
                        | "xiv"
                        | "xv"
                        | "xvi"
                        | "xvii"
                        | "xviii"
                        | "xix"
                        | "xx"
                )))
}

pub fn is_standalone_page_number(norm_sig: &str) -> bool {
    let t = norm_sig
        .trim_matches(|c: char| c.is_whitespace() || matches!(c, '-' | '|' | '[' | ']' | '(' | ')'));
    matches!(
        t,
        "#" | "page #" | "page # of #" | "p. #" | "p #" | "# / #" | "#/ #" | "#/#"
    )
}

/// Deterministic word + legal punctuation tokenizer preserving numbers like 30,000 and 12.5.
pub fn split_legal_tokens(text: &str) -> Vec<(usize, usize, String)> {
    let cleaned = normalize_token_text(text);
    split_legal_tokens_normalized(&cleaned)
}

pub fn split_legal_tokens_normalized(cleaned: &str) -> Vec<(usize, usize, String)> {
    let chars: Vec<(usize, char)> = cleaned.char_indices().collect();
    let mut out = Vec::new();
    let mut i = 0;

    let is_word_char = |c: char| c.is_alphanumeric() || c == '_';

    while i < chars.len() {
        let (start_byte, ch) = chars[i];
        if ch.is_whitespace() {
            i += 1;
            continue;
        }
        if ch.is_ascii_digit() {
            let mut j = i + 1;
            while j < chars.len() {
                let c = chars[j].1;
                if c.is_ascii_digit()
                    || ((c == ',' || c == '.')
                        && j + 1 < chars.len()
                        && chars[j + 1].1.is_ascii_digit())
                {
                    j += 1;
                } else {
                    break;
                }
            }
            while j < chars.len() && chars[j].1.is_alphanumeric() {
                j += 1;
            }
            let end_byte = if j < chars.len() {
                chars[j].0
            } else {
                cleaned.len()
            };
            out.push((start_byte, end_byte, cleaned[start_byte..end_byte].to_string()));
            i = j;
            continue;
        }

        if is_word_char(ch) {
            let mut j = i + 1;
            while j < chars.len() {
                let c = chars[j].1;
                if is_word_char(c)
                    || ((c == '\'' || c == '-' || c == '\u{2019}')
                        && j + 1 < chars.len()
                        && is_word_char(chars[j + 1].1))
                {
                    j += 1;
                } else {
                    break;
                }
            }
            let end_byte = if j < chars.len() {
                chars[j].0
            } else {
                cleaned.len()
            };
            out.push((start_byte, end_byte, cleaned[start_byte..end_byte].to_string()));
            i = j;
            continue;
        }

        let end_byte = if i + 1 < chars.len() {
            chars[i + 1].0
        } else {
            cleaned.len()
        };
        out.push((start_byte, end_byte, cleaned[start_byte..end_byte].to_string()));
        i += 1;
    }

    out
}

pub fn is_all_caps_word(tok: &str) -> bool {
    let mut alpha_count = 0usize;
    for ch in tok.chars() {
        if ch.is_alphabetic() {
            if !ch.is_uppercase() {
                return false;
            }
            alpha_count += 1;
        }
    }
    alpha_count >= 2
}

fn strip_subset_prefix(raw_font: &str) -> &str {
    let trimmed = raw_font.trim().trim_start_matches('/');
    if let Some((prefix, rest)) = trimmed.split_once('+') {
        if prefix.len() == 6 && prefix.chars().all(|c| c.is_ascii_uppercase()) {
            return rest;
        }
    }
    trimmed
}

pub fn font_implies_bold(raw_font: &str) -> bool {
    let base = strip_subset_prefix(raw_font).to_ascii_lowercase();
    base.contains("bold")
        || base.contains("black")
        || base.contains("heavy")
        || base.contains("demi")
        || base.contains("semibold")
        || base.ends_with("-b")
        || base.ends_with("-bd")
        || base.contains("-bd,")
}

pub fn font_implies_italic(raw_font: &str) -> bool {
    let base = strip_subset_prefix(raw_font).to_ascii_lowercase();
    base.contains("italic")
        || base.contains("oblique")
        || base.contains("slant")
        || base.ends_with("-i")
        || base.ends_with("-o")
        || base.ends_with("-it")
}

pub fn normalize_pdf_font_family(raw_font: &str) -> String {
    let stripped = strip_subset_prefix(raw_font);
    let compact: String = stripped
        .chars()
        .filter(|c| c.is_ascii_alphanumeric())
        .flat_map(|c| c.to_lowercase())
        .collect();
    if compact.is_empty() {
        return "Times New Roman".to_string();
    }
    if compact.contains("arial")
        || compact.contains("helvetica")
        || compact.contains("arimo")
        || compact.contains("liberationsans")
        || compact.contains("nimbussan")
    {
        return "Arial".to_string();
    }
    if compact.contains("calibri") || compact.contains("carlito") {
        return "Calibri".to_string();
    }
    if compact.contains("cambria") || compact.contains("caladea") {
        return "Cambria".to_string();
    }
    if compact.contains("timesnewroman")
        || compact.starts_with("times")
        || compact.contains("liberationserif")
        || compact.contains("nimbusrom")
        || compact.contains("tinos")
    {
        return "Times New Roman".to_string();
    }
    if compact.contains("georgia") || compact.contains("gelasio") {
        return "Georgia".to_string();
    }
    if compact.contains("garamond") {
        return "Garamond".to_string();
    }
    if compact.contains("palatino") || compact.contains("bookantiqua") {
        return "Palatino".to_string();
    }
    if compact.contains("century") {
        return "Century Schoolbook".to_string();
    }
    if compact.contains("verdana") {
        return "Verdana".to_string();
    }
    if compact.contains("tahoma") {
        return "Tahoma".to_string();
    }
    if compact.contains("segoeui") {
        return "Segoe UI".to_string();
    }
    if compact.contains("trebuchet") {
        return "Trebuchet MS".to_string();
    }
    if compact.contains("aptos") {
        return "Aptos".to_string();
    }
    if compact.contains("bookman") {
        return "Bookman Old Style".to_string();
    }
    if compact.contains("baskerville") {
        return "Baskerville Old Face".to_string();
    }
    if compact.contains("lucidasans") {
        return "Lucida Sans".to_string();
    }
    if compact.contains("gillsans") {
        return "Gill Sans".to_string();
    }
    if compact.contains("courier")
        || compact.contains("consolas")
        || compact.contains("liberationmono")
        || compact.contains("cousine")
        || compact.contains("mono")
        || compact.contains("console")
    {
        return "Courier New".to_string();
    }
    if compact.contains("sans")
        || compact.contains("gothic")
        || compact.contains("grotesk")
        || compact.contains("inter")
        || compact.contains("roboto")
        || compact.contains("lato")
        || compact.contains("avenir")
        || compact.contains("myriad")
        || compact.contains("frutiger")
        || compact.contains("futura")
        || compact.contains("univers")
        || compact.contains("proxima")
    {
        return "Arial".to_string();
    }
    "Times New Roman".to_string()
}

#[expect(clippy::too_many_arguments, reason = "Keep the existing public constructor compatible with callers supplying individual style fields")]
pub fn make_tokens_for_text(
    text: &str,
    page: u32,
    bbox: Option<&BoxRect>,
    font_size: f32,
    bold: bool,
    italic: bool,
    source: TokenSource,
    confidence: f32,
) -> Vec<IrToken> {
    make_tokens_for_text_with_font(text, page, bbox, font_size, bold, italic, None, source, confidence)
}

#[allow(clippy::too_many_arguments)]
pub fn make_tokens_for_text_with_font(
    text: &str,
    page: u32,
    bbox: Option<&BoxRect>,
    font_size: f32,
    bold: bool,
    italic: bool,
    font_family: Option<&str>,
    source: TokenSource,
    confidence: f32,
) -> Vec<IrToken> {
    let cleaned = normalize_token_text(text);
    let total_chars = cleaned.len().max(1) as f32;
    let fam = font_family.map(|s| s.to_string());
    split_legal_tokens_normalized(&cleaned)
        .into_iter()
        .map(|(s, e, raw)| {
            let norm = raw.to_lowercase();
            let caps = is_all_caps_word(&raw);
            let (x, y, w, h) = match bbox {
                Some(b) => (
                    b.x + b.w * (s as f32 / total_chars),
                    b.y,
                    (b.w * ((e - s) as f32 / total_chars)).max(1.0),
                    b.h.max(1.0),
                ),
                None => (0.0, 0.0, 0.0, 0.0),
            };
            IrToken {
                raw,
                norm,
                page,
                x,
                y,
                w,
                h,
                font_size,
                bold,
                italic,
                caps,
                source,
                confidence,
                font_family: fam.clone(),
            }
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn normalizes_pdf_base_fonts_and_bold_italic_flags() {
        assert_eq!(normalize_pdf_font_family("BCDEEE+ArialMT"), "Arial");
        assert_eq!(normalize_pdf_font_family("BCDFEE+Arial-BoldMT"), "Arial");
        assert!(font_implies_bold("BCDFEE+Arial-BoldMT"));
        assert!(!font_implies_italic("BCDFEE+Arial-BoldMT"));
        assert_eq!(normalize_pdf_font_family("XYZABC+TimesNewRomanPS-BoldItalicMT"), "Times New Roman");
        assert!(font_implies_bold("XYZABC+TimesNewRomanPS-BoldItalicMT"));
        assert!(font_implies_italic("XYZABC+TimesNewRomanPS-BoldItalicMT"));
        assert_eq!(normalize_pdf_font_family("AAAAAA+Calibri"), "Calibri");
        assert!(!font_implies_bold("Cambria"));
        assert!(!font_implies_bold("BookAntiqua"));
        assert_eq!(normalize_pdf_font_family("Roboto-Regular"), "Arial");
        assert_eq!(normalize_pdf_font_family("CourierNewPSMT"), "Courier New");
    }
}
