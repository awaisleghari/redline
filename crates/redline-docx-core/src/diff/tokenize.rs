use crate::styles::{EffectiveRunFormat, StyleSheet};
use crate::xml_tree::{XmlElement, XmlNode};
use std::collections::BTreeMap;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct LinkCtx {
    /// Monotonic per-paragraph `<w:hyperlink>` element instance id so two adjacent
    /// links to the same destination stay separate `<w:hyperlink>` elements.
    pub instance_id: usize,
    /// Original `r:id` attribute if present (used for rel lookup / preservation).
    pub r_id: Option<String>,
    /// Resolved target URL or internal path (used to compare whether two links point to the same place).
    pub target: String,
    /// Optional `w:anchor` attribute (internal bookmark jump).
    pub anchor: Option<String>,
    /// Original attributes of `w:hyperlink` (so we can reproduce it cleanly).
    pub attrs: Vec<(String, String)>,
}

impl LinkCtx {
    pub fn identity_key(&self) -> String {
        format!("{}#{}", self.target, self.anchor.as_deref().unwrap_or(""))
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SdtCtx {
    /// Monotonic per-paragraph `<w:sdt>` element instance id.
    pub instance_id: usize,
    /// Number of enclosing `<w:hyperlink>` elements when this `<w:sdt>` was opened.
    pub link_depth: usize,
    /// Cloned `<w:sdt>` shell (keeping attrs, `w:sdtPr`, `w:sdtEndPr`, and empty `w:sdtContent`).
    pub shell: XmlElement,
    /// Stable identity key (tag / alias / id) used to pair deleted tokens back into a surviving SDT.
    pub identity: String,
}

#[derive(Debug, Clone)]
pub enum TokenKind {
    Text(String),
    Tab,
    Break(XmlElement),
    Cr,
    NoBreakHyphen,
    SoftHyphen,
    FootnoteRef(String),
    EndnoteRef(String),
    /// Atomic inline element (drawing, pict, mc:AlternateContent, math, sym, field, commentRef, etc.).
    Atomic {
        key: String,
        el: XmlElement,
        /// True when this atomic element holds one or more `w:txbxContent` nodes (for internal text-box diffing).
        has_textbox: bool,
    },
    /// Complete complex field (`begin ... separate ... end`) kept atomic so markers never split.
    Field {
        key: String,
        runs: Vec<XmlNode>,
    },
}

#[derive(Debug, Clone)]
pub struct Token {
    pub key: String,
    pub kind: TokenKind,
    pub rpr: Option<XmlElement>,
    pub fmt_bits: u16,
    pub eff_fmt: EffectiveRunFormat,
    pub link_stack: Vec<LinkCtx>,
    pub sdt_stack: Vec<SdtCtx>,
    pub leading_markers: Vec<XmlNode>,
    pub trailing_markers: Vec<XmlNode>,
}

impl Token {
    pub fn link_key(&self) -> &str {
        self.link_stack.last().map_or("", |l| l.target.as_str())
    }

    pub fn link_identity(&self) -> String {
        if self.link_stack.is_empty() {
            String::new()
        } else {
            self.link_stack
                .iter()
                .map(LinkCtx::identity_key)
                .collect::<Vec<_>>()
                .join("\u{e005}")
        }
    }

    pub fn display_text(&self) -> String {
        match &self.kind {
            TokenKind::Text(s) => s.clone(),
            TokenKind::Tab => "\t".to_string(),
            TokenKind::Break(_) | TokenKind::Cr => "\n".to_string(),
            TokenKind::NoBreakHyphen => "\u{2011}".to_string(),
            TokenKind::SoftHyphen => "\u{00ad}".to_string(),
            TokenKind::FootnoteRef(id) => format!("\u{e001}fn:{id}"),
            TokenKind::EndnoteRef(id) => format!("\u{e001}en:{id}"),
            TokenKind::Atomic { el, .. } => el.word_text(),
            TokenKind::Field { runs, .. } => {
                let mut out = String::new();
                for n in runs {
                    if let XmlNode::Element(el) = n {
                        out.push_str(&el.word_text());
                    }
                }
                out
            }
        }
    }

    pub fn is_whitespace(&self) -> bool {
        match &self.kind {
            TokenKind::Text(s) => !s.is_empty() && s.chars().all(char::is_whitespace),
            TokenKind::Tab => true,
            _ => false,
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct ParsedParagraph {
    pub tokens: Vec<Token>,
    /// Zero-width markers appearing at the very end of the paragraph after the last token.
    pub tail_markers: Vec<XmlNode>,
}

/// Pre-scan a paragraph to decide whether complex fields can be buffered atomically.
/// When a field spans multiple paragraphs (unclosed `begin` or stray `end`) OR contains
/// a `<w:hyperlink>` (like a Word TOC), stream mode keeps field markers and hyperlinks intact.
fn should_stream_fields(nodes: &[XmlNode]) -> bool {
    let mut depth: isize = 0;
    let mut needs_stream = false;
    scan_fields_rec(nodes, &mut depth, &mut needs_stream);
    needs_stream || depth != 0
}

fn scan_fields_rec(nodes: &[XmlNode], depth: &mut isize, needs_stream: &mut bool) {
    if *needs_stream {
        return;
    }
    for node in nodes {
        let XmlNode::Element(el) = node else {
            continue;
        };
        let local = el.local();
        if local == "pPr" {
            continue;
        }
        if local == "hyperlink" {
            if *depth > 0 {
                *needs_stream = true;
                return;
            }
            scan_fields_rec(&el.children, depth, needs_stream);
            continue;
        }
        if local == "sdt" {
            if let Some(sc) = el.first_child("sdtContent") {
                scan_fields_rec(&sc.children, depth, needs_stream);
            }
            continue;
        }
        if matches!(local, "smartTag" | "customXml") {
            scan_fields_rec(&el.children, depth, needs_stream);
            continue;
        }
        if local == "r" {
            for c in el.child_elements() {
                if c.local() == "fldChar" {
                    match c.get_w_attr("fldCharType") {
                        Some("begin") => *depth += 1,
                        Some("separate") => {
                            if *depth <= 0 {
                                *needs_stream = true;
                                return;
                            }
                        }
                        Some("end") => {
                            *depth -= 1;
                            if *depth < 0 {
                                *needs_stream = true;
                                return;
                            }
                        }
                        _ => {}
                    }
                }
            }
        }
    }
}

/// Build a deterministic visual fingerprint for drawings/pictures/AlternateContent nodes
/// using referenced media content hashes, extents (`cx`/`cy`), VML style, and embedded text.
fn drawing_fingerprint(el: &XmlElement, media_hashes: &BTreeMap<String, String>) -> String {
    let mut parts: Vec<String> = Vec::new();
    collect_drawing_sig(el, media_hashes, &mut parts);
    let txt = el.text_content();
    if !txt.is_empty() {
        parts.push(format!("txt={txt}"));
    }
    format!("\u{e003}{}:{}", el.local(), parts.join("|"))
}

fn collect_drawing_sig(
    el: &XmlElement,
    media_hashes: &BTreeMap<String, String>,
    parts: &mut Vec<String>,
) {
    let local = el.local();
    if local == "extent" || local == "ext" {
        if let (Some(cx), Some(cy)) = (el.get_attr("cx"), el.get_attr("cy")) {
            parts.push(format!("ext={cx}x{cy}"));
        }
    }
    if matches!(local, "shape" | "rect" | "imagedata") {
        if let Some(st) = el.get_attr("style") {
            parts.push(format!("style={st}"));
        }
    }
    for (k, v) in &el.attrs {
        if k.starts_with("r:") && !v.is_empty() {
            if let Some(h) = media_hashes.get(v.as_str()) {
                parts.push(format!("{k}=#{h}"));
            } else {
                parts.push(format!("{k}={v}"));
            }
        }
    }
    for c in el.child_elements() {
        collect_drawing_sig(c, media_hashes, parts);
    }
}

fn is_drawing_like(el: &XmlElement) -> bool {
    let local = el.local();
    if matches!(local, "drawing" | "pict" | "object") {
        return true;
    }
    if local == "AlternateContent" {
        return el.child_elements().any(has_drawing_descendant);
    }
    false
}

fn has_drawing_descendant(el: &XmlElement) -> bool {
    matches!(el.local(), "drawing" | "pict" | "object" | "blip" | "imagedata")
        || el.child_elements().any(has_drawing_descendant)
}

/// Tokenize a paragraph's content (excluding `w:pPr`) into legal-aware atomic tokens.
pub fn tokenize_paragraph<F>(
    p: &XmlElement,
    styles: &StyleSheet,
    para_style: Option<&str>,
    resolve_rel_target: &F,
    media_hashes: &BTreeMap<String, String>,
) -> ParsedParagraph
where
    F: Fn(&str) -> String,
{
    let mut parsed = ParsedParagraph::default();
    let mut pending_markers: Vec<XmlNode> = Vec::new();
    let stream_fields = should_stream_fields(&p.children);
    let mut field_depth: usize = 0;
    let mut field_buf: Vec<XmlNode> = Vec::new();
    let mut field_link: Vec<LinkCtx> = Vec::new();
    let mut field_sdt: Vec<SdtCtx> = Vec::new();
    let mut link_stack: Vec<LinkCtx> = Vec::new();
    let mut sdt_stack: Vec<SdtCtx> = Vec::new();
    let mut next_link_id: usize = 1;
    let mut next_sdt_id: usize = 1;

    walk_children(
        &p.children,
        styles,
        para_style,
        &mut link_stack,
        &mut sdt_stack,
        &mut next_link_id,
        &mut next_sdt_id,
        resolve_rel_target,
        media_hashes,
        stream_fields,
        &mut parsed.tokens,
        &mut pending_markers,
        &mut field_depth,
        &mut field_buf,
        &mut field_link,
        &mut field_sdt,
    );

    // Flush any unclosed field safely as atomic.
    if !field_buf.is_empty() {
        flush_field(
            &mut field_buf,
            &field_link,
            &field_sdt,
            &mut parsed.tokens,
            &mut pending_markers,
        );
    }
    parsed.tokens = coalesce_split_text_tokens(parsed.tokens);
    parsed.tail_markers = pending_markers;
    parsed
}

fn is_zero_width_marker(local: &str) -> bool {
    matches!(
        local,
        "bookmarkStart"
            | "bookmarkEnd"
            | "commentRangeStart"
            | "commentRangeEnd"
            | "proofErr"
            | "permStart"
            | "permEnd"
    )
}

fn has_txbx_content(el: &XmlElement) -> bool {
    if el.local() == "txbxContent" {
        return true;
    }
    el.child_elements().any(has_txbx_content)
}

fn is_container_wrapper(local: &str) -> bool {
    matches!(local, "smartTag" | "customXml" | "sdt" | "fldSimple")
}

fn sdt_shell_and_identity(sdt: &XmlElement) -> (XmlElement, String) {
    let mut shell = sdt.clone();
    if let Some(sc) = shell.first_child_mut("sdtContent") {
        sc.children.clear();
    }
    let tag = sdt
        .first_child("sdtPr")
        .and_then(|pr| pr.first_child("tag"))
        .and_then(|e| e.get_w_attr("val"))
        .unwrap_or("");
    let alias = sdt
        .first_child("sdtPr")
        .and_then(|pr| pr.first_child("alias"))
        .and_then(|e| e.get_w_attr("val"))
        .unwrap_or("");
    let id = sdt
        .first_child("sdtPr")
        .and_then(|pr| pr.first_child("id"))
        .and_then(|e| e.get_w_attr("val"))
        .unwrap_or("");
    let identity = if !tag.is_empty() {
        format!("tag:{tag}")
    } else if !alias.is_empty() {
        format!("alias:{alias}")
    } else if !id.is_empty() {
        format!("id:{id}")
    } else {
        String::new()
    };
    (shell, identity)
}

fn rpr_canonical_sig(rpr: Option<&XmlElement>) -> Vec<(String, Vec<(String, String)>)> {
    let Some(el) = rpr else {
        return Vec::new();
    };
    let mut items: Vec<(String, Vec<(String, String)>)> = el
        .child_elements()
        .map(|c| {
            let mut attrs: Vec<(String, String)> = c
                .attrs
                .iter()
                .filter(|(k, _)| !crate::xml_tree::local_name(k).starts_with("rsid"))
                .map(|(k, v)| (k.clone(), v.clone()))
                .collect();
            attrs.sort();
            (c.local().to_string(), attrs)
        })
        .collect();
    items.sort();
    items
}

fn coalesce_split_text_tokens(tokens: Vec<Token>) -> Vec<Token> {
    let mut out: Vec<Token> = Vec::with_capacity(tokens.len());
    let mut i = 0usize;
    while i < tokens.len() {
        if !matches!(tokens[i].kind, TokenKind::Text(_)) {
            out.push(tokens[i].clone());
            i += 1;
            continue;
        }
        let base_sig = rpr_canonical_sig(tokens[i].rpr.as_ref());
        let mut j = i + 1;
        while j < tokens.len() {
            let cur = &tokens[j];
            if !matches!(cur.kind, TokenKind::Text(_)) || !cur.leading_markers.is_empty() {
                break;
            }
            if cur.eff_fmt != tokens[i].eff_fmt
                || cur.link_stack != tokens[i].link_stack
                || cur.sdt_stack != tokens[i].sdt_stack
                || rpr_canonical_sig(cur.rpr.as_ref()) != base_sig
            {
                break;
            }
            j += 1;
        }
        if j == i + 1 {
            out.push(tokens[i].clone());
            i = j;
            continue;
        }
        let mut joined = String::new();
        for t in &tokens[i..j] {
            if let TokenKind::Text(ref s) = t.kind {
                joined.push_str(s);
            }
        }
        let pieces = split_legal_tokens(&joined);
        for (idx, piece) in pieces.into_iter().enumerate() {
            out.push(Token {
                key: piece.clone(),
                kind: TokenKind::Text(piece),
                rpr: tokens[i].rpr.clone(),
                fmt_bits: tokens[i].fmt_bits,
                eff_fmt: tokens[i].eff_fmt.clone(),
                link_stack: tokens[i].link_stack.clone(),
                sdt_stack: tokens[i].sdt_stack.clone(),
                leading_markers: if idx == 0 {
                    tokens[i].leading_markers.clone()
                } else {
                    Vec::new()
                },
                trailing_markers: Vec::new(),
            });
        }
        i = j;
    }
    out
}

#[allow(clippy::too_many_arguments)]
fn walk_children<F>(
    nodes: &[XmlNode],
    styles: &StyleSheet,
    para_style: Option<&str>,
    link_stack: &mut Vec<LinkCtx>,
    sdt_stack: &mut Vec<SdtCtx>,
    next_link_id: &mut usize,
    next_sdt_id: &mut usize,
    resolve_rel_target: &F,
    media_hashes: &BTreeMap<String, String>,
    stream_fields: bool,
    tokens: &mut Vec<Token>,
    pending_markers: &mut Vec<XmlNode>,
    field_depth: &mut usize,
    field_buf: &mut Vec<XmlNode>,
    field_link: &mut Vec<LinkCtx>,
    field_sdt: &mut Vec<SdtCtx>,
) where
    F: Fn(&str) -> String,
{
    for node in nodes {
        let XmlNode::Element(el) = node else {
            continue;
        };
        let local = el.local();
        if matches!(local, "pPr" | "smartTagPr" | "customXmlPr") {
            continue;
        }
        if is_zero_width_marker(local) {
            if !stream_fields && *field_depth > 0 {
                field_buf.push(XmlNode::Element(el.clone()));
            } else {
                pending_markers.push(XmlNode::Element(el.clone()));
            }
            continue;
        }
        if local == "hyperlink" {
            let instance_id = *next_link_id;
            *next_link_id += 1;
            let r_id = el.get_r_attr("id").map(String::from);
            let target = r_id
                .as_deref()
                .map(resolve_rel_target)
                .unwrap_or_default();
            let anchor = el.get_w_attr("anchor").map(String::from);
            link_stack.push(LinkCtx {
                instance_id,
                r_id,
                target,
                anchor,
                attrs: el.attrs.clone(),
            });
            walk_children(
                &el.children,
                styles,
                para_style,
                link_stack,
                sdt_stack,
                next_link_id,
                next_sdt_id,
                resolve_rel_target,
                media_hashes,
                stream_fields,
                tokens,
                pending_markers,
                field_depth,
                field_buf,
                field_link,
                field_sdt,
            );
            link_stack.pop();
            continue;
        }
        if local == "sdt" {
            if let Some(sc) = el.first_child("sdtContent") {
                let instance_id = *next_sdt_id;
                *next_sdt_id += 1;
                let (shell, identity) = sdt_shell_and_identity(el);
                sdt_stack.push(SdtCtx {
                    instance_id,
                    link_depth: link_stack.len(),
                    shell,
                    identity,
                });
                walk_children(
                    &sc.children,
                    styles,
                    para_style,
                    link_stack,
                    sdt_stack,
                    next_link_id,
                    next_sdt_id,
                    resolve_rel_target,
                    media_hashes,
                    stream_fields,
                    tokens,
                    pending_markers,
                    field_depth,
                    field_buf,
                    field_link,
                    field_sdt,
                );
                sdt_stack.pop();
            }
            continue;
        }
        if local == "fldSimple" {
            // Keep simple fields atomic so instr attributes and results stay together.
            let instr = el.get_w_attr("instr").unwrap_or("");
            let key = format!("\u{e002}fldSimple:{instr}");
            let full_key = format!("{key}:{}", el.word_text());
            let eff_fmt = styles.effective_format(None, para_style);
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: full_key,
                    kind: TokenKind::Atomic {
                        key,
                        el: el.clone(),
                        has_textbox: false,
                    },
                    rpr: None,
                    fmt_bits: eff_fmt.bits,
                    eff_fmt,
                    link_stack: link_stack.clone(),
                    sdt_stack: sdt_stack.clone(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
            continue;
        }
        if is_container_wrapper(local) {
            walk_children(
                &el.children,
                styles,
                para_style,
                link_stack,
                sdt_stack,
                next_link_id,
                next_sdt_id,
                resolve_rel_target,
                media_hashes,
                stream_fields,
                tokens,
                pending_markers,
                field_depth,
                field_buf,
                field_link,
                field_sdt,
            );
            continue;
        }
        if local == "r" {
            process_run(
                el,
                styles,
                para_style,
                link_stack,
                sdt_stack,
                media_hashes,
                stream_fields,
                tokens,
                pending_markers,
                field_depth,
                field_buf,
                field_link,
                field_sdt,
            );
            continue;
        }
        // Any other inline element (m:oMath, w:object, w:drawing, mc:AlternateContent, etc.) kept atomic.
        let has_tb = has_txbx_content(el);
        let key = if has_tb {
            format!("\u{e004}tb:{}", el.word_text())
        } else if is_drawing_like(el) {
            drawing_fingerprint(el, media_hashes)
        } else {
            format!("\u{e003}{}:{}", el.tag, el.text_content())
        };
        if !stream_fields && *field_depth > 0 {
            field_buf.push(XmlNode::Element(el.clone()));
        } else {
            let eff_fmt = styles.effective_format(None, para_style);
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: key.clone(),
                    kind: TokenKind::Atomic {
                        key,
                        el: el.clone(),
                        has_textbox: has_tb,
                    },
                    rpr: None,
                    fmt_bits: eff_fmt.bits,
                    eff_fmt,
                    link_stack: link_stack.clone(),
                    sdt_stack: sdt_stack.clone(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
        }
    }
}

fn push_token(tokens: &mut Vec<Token>, pending_markers: &mut Vec<XmlNode>, mut tok: Token) {
    if !pending_markers.is_empty() {
        tok.leading_markers = std::mem::take(pending_markers);
    }
    tokens.push(tok);
}

fn flush_field(
    field_buf: &mut Vec<XmlNode>,
    field_link: &[LinkCtx],
    field_sdt: &[SdtCtx],
    tokens: &mut Vec<Token>,
    pending_markers: &mut Vec<XmlNode>,
) {
    let runs = std::mem::take(field_buf);
    let mut sig = String::from("\u{e002}field:");
    let mut instr_acc = String::new();
    let mut disp_acc = String::new();
    let mut in_instr = true;
    for n in &runs {
        if let XmlNode::Element(e) = n {
            if e.first_child("fldChar")
                .is_some_and(|fc| fc.get_w_attr("fldCharType") == Some("separate"))
            {
                in_instr = false;
                continue;
            }
            if in_instr {
                for c in e.child_elements() {
                    if matches!(c.local(), "instrText" | "delInstrText") {
                        instr_acc.push_str(&c.text_content());
                    }
                }
            } else {
                disp_acc.push_str(&e.text_content());
            }
        }
    }
    sig.push_str(&instr_acc);
    sig.push('\u{e000}');
    sig.push_str(&disp_acc);
    push_token(
        tokens,
        pending_markers,
        Token {
            key: sig.clone(),
            kind: TokenKind::Field { key: sig, runs },
            rpr: None,
            fmt_bits: 0,
            eff_fmt: EffectiveRunFormat::default(),
            link_stack: field_link.to_vec(),
            sdt_stack: field_sdt.to_vec(),
            leading_markers: Vec::new(),
            trailing_markers: Vec::new(),
        },
    );
}

#[allow(clippy::too_many_arguments)]
fn process_run(
    run: &XmlElement,
    styles: &StyleSheet,
    para_style: Option<&str>,
    link_stack: &[LinkCtx],
    sdt_stack: &[SdtCtx],
    media_hashes: &BTreeMap<String, String>,
    stream_fields: bool,
    tokens: &mut Vec<Token>,
    pending_markers: &mut Vec<XmlNode>,
    field_depth: &mut usize,
    field_buf: &mut Vec<XmlNode>,
    field_link: &mut Vec<LinkCtx>,
    field_sdt: &mut Vec<SdtCtx>,
) {
    let rpr = run.first_child("rPr").cloned();
    let eff_fmt = styles.effective_format(rpr.as_ref(), para_style);
    let fmt_bits = eff_fmt.bits;
    let r_prefix = if run.prefix().is_empty() {
        "w"
    } else {
        run.prefix()
    };

    if stream_fields {
        for child in run.child_elements() {
            if child.local() == "rPr" {
                continue;
            }
            if matches!(child.local(), "fldChar" | "instrText" | "delInstrText") {
                let key = if child.local() == "fldChar" {
                    format!(
                        "\u{e002}fldChar:{}",
                        child.get_w_attr("fldCharType").unwrap_or("")
                    )
                } else {
                    format!("\u{e002}instr:{}", child.text_content())
                };
                push_token(
                    tokens,
                    pending_markers,
                    Token {
                        key: key.clone(),
                        kind: TokenKind::Atomic {
                            key,
                            el: child.clone(),
                            has_textbox: false,
                        },
                        rpr: rpr.clone(),
                        fmt_bits,
                        eff_fmt: eff_fmt.clone(),
                        link_stack: link_stack.to_vec(),
                        sdt_stack: sdt_stack.to_vec(),
                        leading_markers: Vec::new(),
                        trailing_markers: Vec::new(),
                    },
                );
            } else {
                emit_run_child(
                    child,
                    &rpr,
                    fmt_bits,
                    &eff_fmt,
                    link_stack,
                    sdt_stack,
                    media_hashes,
                    tokens,
                    pending_markers,
                );
            }
        }
        return;
    }

    // Check whether this run contains any fldChar (Word complex field begin/separate/end).
    let has_fld_char = run.child_elements().any(|c| c.local() == "fldChar");
    if has_fld_char || *field_depth > 0 {
        // Split run per child element so fldChar begin/end transitions never swallow surrounding text.
        for child in run.child_elements() {
            if child.local() == "rPr" {
                continue;
            }
            let mut single = XmlElement::w(r_prefix, "r");
            if let Some(rp) = &rpr {
                single.children.push(XmlNode::Element(rp.clone()));
            }
            single.children.push(XmlNode::Element(child.clone()));

            if child.local() == "fldChar" {
                match child.get_w_attr("fldCharType") {
                    Some("begin") => {
                        if *field_depth == 0 {
                            *field_link = link_stack.to_vec();
                            *field_sdt = sdt_stack.to_vec();
                        }
                        *field_depth += 1;
                        field_buf.push(XmlNode::Element(single));
                    }
                    Some("end") => {
                        field_buf.push(XmlNode::Element(single));
                        if *field_depth > 0 {
                            *field_depth -= 1;
                        }
                        if *field_depth == 0 {
                            flush_field(field_buf, field_link, field_sdt, tokens, pending_markers);
                            field_link.clear();
                            field_sdt.clear();
                        }
                    }
                    _ => {
                        field_buf.push(XmlNode::Element(single));
                    }
                }
            } else if *field_depth > 0 {
                field_buf.push(XmlNode::Element(single));
            } else {
                emit_run_child(
                    child,
                    &rpr,
                    fmt_bits,
                    &eff_fmt,
                    link_stack,
                    sdt_stack,
                    media_hashes,
                    tokens,
                    pending_markers,
                );
            }
        }
        return;
    }

    for child in run.child_elements() {
        if child.local() == "rPr" {
            continue;
        }
        emit_run_child(
            child,
            &rpr,
            fmt_bits,
            &eff_fmt,
            link_stack,
            sdt_stack,
            media_hashes,
            tokens,
            pending_markers,
        );
    }
}

#[allow(clippy::too_many_arguments)]
fn emit_run_child(
    child: &XmlElement,
    rpr: &Option<XmlElement>,
    fmt_bits: u16,
    eff_fmt: &EffectiveRunFormat,
    link_stack: &[LinkCtx],
    sdt_stack: &[SdtCtx],
    media_hashes: &BTreeMap<String, String>,
    tokens: &mut Vec<Token>,
    pending_markers: &mut Vec<XmlNode>,
) {
    match child.local() {
        "t" | "delText" => {
            let text = child.text_content();
            for piece in split_legal_tokens(&text) {
                push_token(
                    tokens,
                    pending_markers,
                    Token {
                        key: piece.clone(),
                        kind: TokenKind::Text(piece),
                        rpr: rpr.clone(),
                        fmt_bits,
                        eff_fmt: eff_fmt.clone(),
                        link_stack: link_stack.to_vec(),
                        sdt_stack: sdt_stack.to_vec(),
                        leading_markers: Vec::new(),
                        trailing_markers: Vec::new(),
                    },
                );
            }
        }
        "tab" => {
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: "\t".to_string(),
                    kind: TokenKind::Tab,
                    rpr: rpr.clone(),
                    fmt_bits,
                    eff_fmt: eff_fmt.clone(),
                    link_stack: link_stack.to_vec(),
                    sdt_stack: sdt_stack.to_vec(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
        }
        "br" => {
            let btype = child.get_w_attr("type").unwrap_or("textWrapping");
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: format!("\u{e001}br:{btype}"),
                    kind: TokenKind::Break(child.clone()),
                    rpr: rpr.clone(),
                    fmt_bits,
                    eff_fmt: eff_fmt.clone(),
                    link_stack: link_stack.to_vec(),
                    sdt_stack: sdt_stack.to_vec(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
        }
        "cr" => {
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: "\u{e001}cr".to_string(),
                    kind: TokenKind::Cr,
                    rpr: rpr.clone(),
                    fmt_bits,
                    eff_fmt: eff_fmt.clone(),
                    link_stack: link_stack.to_vec(),
                    sdt_stack: sdt_stack.to_vec(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
        }
        "noBreakHyphen" => {
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: "\u{e001}nbh".to_string(),
                    kind: TokenKind::NoBreakHyphen,
                    rpr: rpr.clone(),
                    fmt_bits,
                    eff_fmt: eff_fmt.clone(),
                    link_stack: link_stack.to_vec(),
                    sdt_stack: sdt_stack.to_vec(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
        }
        "softHyphen" => {
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: "\u{e001}shy".to_string(),
                    kind: TokenKind::SoftHyphen,
                    rpr: rpr.clone(),
                    fmt_bits,
                    eff_fmt: eff_fmt.clone(),
                    link_stack: link_stack.to_vec(),
                    sdt_stack: sdt_stack.to_vec(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
        }
        "footnoteReference" => {
            let id = child.get_w_attr("id").unwrap_or("").to_string();
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: "\u{e001}fn".to_string(),
                    kind: TokenKind::FootnoteRef(id),
                    rpr: rpr.clone(),
                    fmt_bits,
                    eff_fmt: eff_fmt.clone(),
                    link_stack: link_stack.to_vec(),
                    sdt_stack: sdt_stack.to_vec(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
        }
        "endnoteReference" => {
            let id = child.get_w_attr("id").unwrap_or("").to_string();
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: "\u{e001}en".to_string(),
                    kind: TokenKind::EndnoteRef(id),
                    rpr: rpr.clone(),
                    fmt_bits,
                    eff_fmt: eff_fmt.clone(),
                    link_stack: link_stack.to_vec(),
                    sdt_stack: sdt_stack.to_vec(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
        }
        "lastRenderedPageBreak" => {
            // Pure layout cache hint — omit from diffing.
        }
        other => {
            let has_tb = has_txbx_content(child);
            let key = if has_tb {
                format!("\u{e004}tb:{}", child.word_text())
            } else if other == "commentReference" {
                format!("\u{e001}cm:{}", child.get_w_attr("id").unwrap_or(""))
            } else if is_drawing_like(child) {
                drawing_fingerprint(child, media_hashes)
            } else {
                format!("\u{e003}{other}:{}", child.attrs.iter().map(|(k, v)| format!("{k}={v}")).collect::<Vec<_>>().join(","))
            };
            push_token(
                tokens,
                pending_markers,
                Token {
                    key: key.clone(),
                    kind: TokenKind::Atomic {
                        key,
                        el: child.clone(),
                        has_textbox: has_tb,
                    },
                    rpr: rpr.clone(),
                    fmt_bits,
                    eff_fmt: eff_fmt.clone(),
                    link_stack: link_stack.to_vec(),
                    sdt_stack: sdt_stack.to_vec(),
                    leading_markers: Vec::new(),
                    trailing_markers: Vec::new(),
                },
            );
        }
    }
}

/// Legal-aware tokenizer:
/// - Keeps currency/numbers/grouped-digits/decimals/percentages atomic (`$300,000`, `1,500`, `12.5%`).
/// - Keeps words atomic, splitting at hyphens so `exclusive` -> `non-exclusive` emits only `non-` inserted.
/// - Splits whitespace runs and punctuation cleanly.
pub fn split_legal_tokens(text: &str) -> Vec<String> {
    let chars: Vec<char> = text.chars().collect();
    let mut out = Vec::new();
    let mut i = 0;

    while i < chars.len() {
        let ch = chars[i];
        if ch.is_whitespace() {
            let start = i;
            while i < chars.len() && chars[i].is_whitespace() {
                i += 1;
            }
            out.push(chars[start..i].iter().collect());
            continue;
        }

        // Currency / number token: optional currency symbol followed by digits, commas, dots, optional %.
        let is_currency = matches!(ch, '$' | '£' | '€' | '¥' | '₹');
        if (is_currency && i + 1 < chars.len() && chars[i + 1].is_ascii_digit())
            || ch.is_ascii_digit()
        {
            let start = i;
            if is_currency {
                i += 1;
            }
            while i < chars.len() {
                let c = chars[i];
                if c.is_ascii_digit()
                    || ((c == ',' || c == '.')
                        && i + 1 < chars.len()
                        && chars[i + 1].is_ascii_digit())
                {
                    i += 1;
                } else {
                    break;
                }
            }
            if i < chars.len() && chars[i] == '%' {
                i += 1;
            }
            out.push(chars[start..i].iter().collect());
            continue;
        }

        // Word token (Unicode alphabetic or underscore or apostrophe inside word).
        if ch.is_alphabetic() || ch == '_' {
            let start = i;
            while i < chars.len() {
                let c = chars[i];
                if c.is_alphanumeric()
                    || c == '_'
                    || ((c == '\'' || c == '\u{2019}')
                        && i + 1 < chars.len()
                        && chars[i + 1].is_alphabetic())
                {
                    i += 1;
                } else {
                    break;
                }
            }
            out.push(chars[start..i].iter().collect());
            continue;
        }

        // Single punctuation/symbol character.
        out.push(ch.to_string());
        i += 1;
    }

    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keeps_currency_and_grouped_numbers_atomic() {
        assert_eq!(
            split_legal_tokens("not exceed $300,000 or 12.5%."),
            vec!["not", " ", "exceed", " ", "$300,000", " ", "or", " ", "12.5%", "."]
        );
        assert_eq!(
            split_legal_tokens("USD 1,500"),
            vec!["USD", " ", "1,500"]
        );
    }

    #[test]
    fn splits_hyphenated_prefix_cleanly() {
        assert_eq!(
            split_legal_tokens("non-exclusive jurisdiction"),
            vec!["non", "-", "exclusive", " ", "jurisdiction"]
        );
    }
}
