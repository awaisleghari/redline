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
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CanonicalDoc {
    pub source_kind: DocKind,
    pub page_count: u32,
    pub body_blocks: Vec<IrBlock>,
    pub footnote_blocks: Vec<IrBlock>,
    pub stripped_margins: u32,
    pub raw_tokens: u32,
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
                if c.is_ascii_digit() {
                    j += 1;
                } else if (c == ',' || c == '.')
                    && j + 1 < chars.len()
                    && chars[j + 1].1.is_ascii_digit()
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
                if is_word_char(c) {
                    j += 1;
                } else if (c == '\'' || c == '-' || c == '\u{2019}')
                    && j + 1 < chars.len()
                    && is_word_char(chars[j + 1].1)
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
    let cleaned = normalize_token_text(text);
    let total_chars = cleaned.len().max(1) as f32;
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
            }
        })
        .collect()
}
