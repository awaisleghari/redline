use crate::diff::ids::{IdGen, AUTHOR_DELETED, AUTHOR_FORMATTING, AUTHOR_INSERTED};
use crate::diff::tokenize::{tokenize_paragraph, LinkCtx, Token, TokenKind};
use crate::styles::{build_old_rpr_snapshot, materialize_format_overrides, StyleSheet};
use crate::xml_tree::{insert_rpr_child, needs_xml_space_preserve, XmlElement, XmlNode};
use similar::{capture_diff_slices, Algorithm, DiffOp};
use std::collections::{HashMap, HashSet};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ChangeMode {
    Normal,
    Insert,
    Delete,
    MoveFrom,
    MoveTo,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RelInfo {
    pub target: String,
    pub rel_type: String,
    pub external: bool,
}

#[derive(Debug)]
pub struct DiffContext<'a> {
    pub orig_styles: &'a StyleSheet,
    pub mod_styles: &'a StyleSheet,
    pub orig_rels: &'a HashMap<String, RelInfo>,
    pub mod_rels: &'a HashMap<String, RelInfo>,
    pub orig_media_hashes: &'a HashMap<String, String>,
    pub mod_media_hashes: &'a HashMap<String, String>,
    /// Map from `orig` numId -> `out` numId (applied ONLY to deleted paragraphs from orig).
    pub num_id_map: &'a HashMap<String, String>,
    /// Map from `orig` footnote id -> (new_out_id, is_deleted) collected during body diff.
    pub footnote_pairs: Vec<(Option<String>, Option<String>)>,
    pub endnote_pairs: Vec<(Option<String>, Option<String>)>,
    /// Remapped ids for deleted `orig` notes that collided with `mod` note ids.
    pub orig_footnote_remap: HashMap<String, String>,
    pub orig_endnote_remap: HashMap<String, String>,
    /// Link rels imported from `orig` into the current part: (rel_type, external, target) -> rId.
    pub imported_link_rels: HashMap<(String, bool, String), String>,
    pub new_link_rels_to_add: Vec<(String, String, String, bool)>,
    pub used_rel_ids: HashSet<String>,
    /// Original document part name for resource imports.
    pub orig_part_name: String,
}

impl<'a> DiffContext<'a> {
    #[allow(clippy::too_many_arguments)]
    pub fn new(
        orig_styles: &'a StyleSheet,
        mod_styles: &'a StyleSheet,
        orig_rels: &'a HashMap<String, RelInfo>,
        mod_rels: &'a HashMap<String, RelInfo>,
        orig_media_hashes: &'a HashMap<String, String>,
        mod_media_hashes: &'a HashMap<String, String>,
        num_id_map: &'a HashMap<String, String>,
        used_rel_ids: HashSet<String>,
        orig_part_name: String,
    ) -> Self {
        Self {
            orig_styles,
            mod_styles,
            orig_rels,
            mod_rels,
            orig_media_hashes,
            mod_media_hashes,
            num_id_map,
            footnote_pairs: Vec::new(),
            endnote_pairs: Vec::new(),
            orig_footnote_remap: HashMap::new(),
            orig_endnote_remap: HashMap::new(),
            imported_link_rels: HashMap::new(),
            new_link_rels_to_add: Vec::new(),
            used_rel_ids,
            orig_part_name,
        }
    }

    pub fn resolve_orig_rel(&self, rid: &str) -> String {
        self.orig_rels.get(rid).map(|r| r.target.clone()).unwrap_or_default()
    }

    pub fn resolve_mod_rel(&self, rid: &str) -> String {
        self.mod_rels.get(rid).map(|r| r.target.clone()).unwrap_or_default()
    }

    pub fn ensure_orig_link_rid(&mut self, link: &LinkCtx) -> Option<String> {
        let orig_rid = link.r_id.as_deref()?;
        if link.target.is_empty() {
            return Some(orig_rid.to_string());
        }
        let orig_info = self.orig_rels.get(orig_rid);
        let rel_type = orig_info
            .map(|r| r.rel_type.clone())
            .unwrap_or_else(|| {
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
                    .to_string()
            });
        let is_ext = orig_info.map(|r| r.external).unwrap_or_else(|| {
            link.target.contains("://")
                || link.target.starts_with("mailto:")
                || link.target.starts_with("tel:")
        });
        // Check if modified already has a rel with identical type, TargetMode, and target.
        for (rid, info) in self.mod_rels {
            if info.rel_type == rel_type && info.external == is_ext && info.target == link.target {
                return Some(rid.clone());
            }
        }
        let key = (rel_type.clone(), is_ext, link.target.clone());
        if let Some(existing) = self.imported_link_rels.get(&key) {
            return Some(existing.clone());
        }
        let mut n = 1usize;
        let new_rid = loop {
            let cand = format!("rId{n}");
            if !self.used_rel_ids.contains(&cand) {
                self.used_rel_ids.insert(cand.clone());
                break cand;
            }
            n += 1;
        };
        self.new_link_rels_to_add
            .push((new_rid.clone(), link.target.clone(), rel_type, is_ext));
        self.imported_link_rels.insert(key, new_rid.clone());
        Some(new_rid)
    }

    pub fn next_free_note_id(&mut self, is_footnote: bool, used: &mut HashSet<i64>, orig_id: &str) -> String {
        let existing_map = if is_footnote {
            &self.orig_footnote_remap
        } else {
            &self.orig_endnote_remap
        };
        if let Some(mapped) = existing_map.get(orig_id) {
            return mapped.clone();
        }
        let next_id = used
            .iter()
            .copied()
            .filter(|&v| v < i64::MAX)
            .max()
            .map_or(1, |v| v.saturating_add(1));
        used.insert(next_id);
        let s = next_id.to_string();
        if is_footnote {
            self.orig_footnote_remap.insert(orig_id.to_string(), s.clone());
        } else {
            self.orig_endnote_remap.insert(orig_id.to_string(), s.clone());
        }
        s
    }
}

/// Convert a single token's XML content into a run element inside `mode`.
fn token_to_run(
    tok: &Token,
    mode: ChangeMode,
    rpr: Option<&XmlElement>,
    ids: &mut IdGen,
) -> Option<XmlElement> {
    let prefix = ids.prefix.clone();
    let prefix = prefix.as_str();
    let mut run = XmlElement::w(prefix, "r");
    if let Some(rp) = rpr {
        if !rp.children.is_empty() {
            run.children.push(XmlNode::Element(rp.clone()));
        }
    }
    let in_del = mode == ChangeMode::Delete;
    match &tok.kind {
        TokenKind::Text(s) => {
            if s.is_empty() {
                return None;
            }
            let tag = if in_del { "delText" } else { "t" };
            run.children.push(XmlNode::Element(ids.make_text_el(tag, s)));
        }
        TokenKind::Tab => run.children.push(XmlNode::Element(XmlElement::w(prefix, "tab"))),
        TokenKind::Break(br) => run.children.push(XmlNode::Element(br.clone())),
        TokenKind::Cr => run.children.push(XmlNode::Element(XmlElement::w(prefix, "cr"))),
        TokenKind::NoBreakHyphen => run
            .children
            .push(XmlNode::Element(XmlElement::w(prefix, "noBreakHyphen"))),
        TokenKind::SoftHyphen => run
            .children
            .push(XmlNode::Element(XmlElement::w(prefix, "softHyphen"))),
        TokenKind::FootnoteRef(id) => {
            let mut el = XmlElement::w(prefix, "footnoteReference");
            el.set_attr(ids.qn("id"), id);
            run.children.push(XmlNode::Element(el));
        }
        TokenKind::EndnoteRef(id) => {
            let mut el = XmlElement::w(prefix, "endnoteReference");
            el.set_attr(ids.qn("id"), id);
            run.children.push(XmlNode::Element(el));
        }
        TokenKind::Atomic { el, .. } => {
            if el.local() == "fldSimple" || el.prefix() == "m" {
                let mut cloned = el.clone();
                if el.local() == "fldSimple" {
                    // Keep tracked-change wrapper INSIDE w:fldSimple so w:delText is always inside w:del!
                    match mode {
                        ChangeMode::Delete => {
                            let mut kids = std::mem::take(&mut cloned.children);
                            for k in &mut kids {
                                if let XmlNode::Element(e) = k {
                                    convert_t_to_del_text(e, prefix);
                                }
                            }
                            let mut w = ids.make_wrapper("del", AUTHOR_DELETED);
                            w.children = kids;
                            cloned.children = vec![XmlNode::Element(w)];
                        }
                        ChangeMode::Insert => {
                            let kids = std::mem::take(&mut cloned.children);
                            let mut w = ids.make_wrapper("ins", AUTHOR_INSERTED);
                            w.children = kids;
                            cloned.children = vec![XmlNode::Element(w)];
                        }
                        ChangeMode::MoveFrom => {
                            let kids = std::mem::take(&mut cloned.children);
                            let mut w = ids.make_wrapper("moveFrom", crate::diff::ids::AUTHOR_MOVED);
                            w.children = kids;
                            cloned.children = vec![XmlNode::Element(w)];
                        }
                        ChangeMode::MoveTo => {
                            let kids = std::mem::take(&mut cloned.children);
                            let mut w = ids.make_wrapper("moveTo", crate::diff::ids::AUTHOR_MOVED);
                            w.children = kids;
                            cloned.children = vec![XmlNode::Element(w)];
                        }
                        ChangeMode::Normal => {}
                    }
                    return Some(cloned);
                }
                // Wrap m:oMath directly in w:ins / w:del / w:moveFrom / w:moveTo (never inside w:r).
                let wrapped = match mode {
                    ChangeMode::Delete => {
                        let mut w = ids.make_wrapper("del", AUTHOR_DELETED);
                        w.children.push(XmlNode::Element(cloned));
                        w
                    }
                    ChangeMode::Insert => {
                        let mut w = ids.make_wrapper("ins", AUTHOR_INSERTED);
                        w.children.push(XmlNode::Element(cloned));
                        w
                    }
                    ChangeMode::MoveFrom => {
                        let mut w = ids.make_wrapper("moveFrom", crate::diff::ids::AUTHOR_MOVED);
                        w.children.push(XmlNode::Element(cloned));
                        w
                    }
                    ChangeMode::MoveTo => {
                        let mut w = ids.make_wrapper("moveTo", crate::diff::ids::AUTHOR_MOVED);
                        w.children.push(XmlNode::Element(cloned));
                        w
                    }
                    ChangeMode::Normal => cloned,
                };
                return Some(wrapped);
            }
            let mut cloned = el.clone();
            if in_del {
                convert_t_to_del_text(&mut cloned, prefix);
            }
            run.children.push(XmlNode::Element(cloned));
        }
        TokenKind::Field { .. } => {
            return None; // Handled directly as multiple runs by RunBuilder
        }
    }
    Some(run)
}

pub fn convert_t_to_del_text(el: &mut XmlElement, prefix: &str) {
    // Do NOT convert inside nested w:txbxContent — text boxes reset deletion context.
    if el.local() == "txbxContent" {
        return;
    }
    if el.local() == "t" && (el.prefix() == "w" || el.prefix().is_empty()) {
        el.tag = if prefix.is_empty() {
            "w:delText".to_string()
        } else {
            format!("{prefix}:delText")
        };
        return;
    }
    if el.local() == "instrText" && (el.prefix() == "w" || el.prefix().is_empty()) {
        el.tag = if prefix.is_empty() {
            "w:delInstrText".to_string()
        } else {
            format!("{prefix}:delInstrText")
        };
        return;
    }
    for c in el.child_elements_mut() {
        convert_t_to_del_text(c, prefix);
    }
}

/// Coalescing builder that merges adjacent text runs sharing the same `(ChangeMode, rPr, LinkCtx)`.
struct ParagraphBuilder {
    out: Vec<XmlNode>,
    open_mode: ChangeMode,
    open_link: Option<LinkCtx>,
    open_rpr: Option<XmlElement>,
    open_text: String,
    open_wrapper_children: Vec<XmlNode>,
    open_link_children: Vec<XmlNode>,
}

impl ParagraphBuilder {
    fn new() -> Self {
        Self {
            out: Vec::new(),
            open_mode: ChangeMode::Normal,
            open_link: None,
            open_rpr: None,
            open_text: String::new(),
            open_wrapper_children: Vec::new(),
            open_link_children: Vec::new(),
        }
    }

    fn flush_text(&mut self, ids: &IdGen) {
        if self.open_text.is_empty() {
            return;
        }
        let txt = std::mem::take(&mut self.open_text);
        let mut run = XmlElement::w(&ids.prefix, "r");
        if let Some(rp) = &self.open_rpr {
            if !rp.children.is_empty() {
                run.children.push(XmlNode::Element(rp.clone()));
            }
        }
        let tag = if self.open_mode == ChangeMode::Delete {
            "delText"
        } else {
            "t"
        };
        let mut tel = XmlElement::w(&ids.prefix, tag);
        if needs_xml_space_preserve(&txt) {
            tel.set_attr("xml:space", "preserve");
        }
        tel.children.push(XmlNode::Text(txt));
        run.children.push(XmlNode::Element(tel));
        self.open_wrapper_children.push(XmlNode::Element(run));
    }

    fn flush_wrapper(&mut self, ids: &mut IdGen) {
        self.flush_text(ids);
        if self.open_wrapper_children.is_empty() {
            return;
        }
        let kids = std::mem::take(&mut self.open_wrapper_children);
        let node = match self.open_mode {
            ChangeMode::Normal => {
                for k in kids {
                    self.open_link_children.push(k);
                }
                return;
            }
            ChangeMode::Insert => {
                let mut w = ids.make_wrapper("ins", AUTHOR_INSERTED);
                w.children = kids;
                XmlNode::Element(w)
            }
            ChangeMode::Delete => {
                let mut w = ids.make_wrapper("del", AUTHOR_DELETED);
                w.children = kids;
                XmlNode::Element(w)
            }
            ChangeMode::MoveFrom => {
                let mut w = ids.make_wrapper("moveFrom", crate::diff::ids::AUTHOR_MOVED);
                w.children = kids;
                XmlNode::Element(w)
            }
            ChangeMode::MoveTo => {
                let mut w = ids.make_wrapper("moveTo", crate::diff::ids::AUTHOR_MOVED);
                w.children = kids;
                XmlNode::Element(w)
            }
        };
        self.open_link_children.push(node);
    }

    fn flush_link(&mut self, ids: &mut IdGen) {
        self.flush_wrapper(ids);
        if self.open_link_children.is_empty() {
            return;
        }
        let kids = std::mem::take(&mut self.open_link_children);
        if let Some(link) = self.open_link.take() {
            let mut h = XmlElement::w(&ids.prefix, "hyperlink");
            h.attrs = link.attrs;
            if let Some(rid) = link.r_id {
                h.set_attr("r:id", rid);
            }
            if let Some(anc) = link.anchor {
                h.set_attr(ids.qn("anchor"), anc);
            }
            h.children = kids;
            self.out.push(XmlNode::Element(h));
        } else {
            self.out.extend(kids);
        }
    }

    fn push_raw_marker(&mut self, marker: XmlNode, ids: &mut IdGen) {
        // Keep markers outside text coalescing so comment/bookmark boundaries stay exact.
        self.flush_wrapper(ids);
        // Zero-width markers may live directly inside w:p (or w:hyperlink if already inside one).
        self.open_link_children.push(marker);
    }

    fn push_token(
        &mut self,
        tok: &Token,
        mode: ChangeMode,
        rpr: Option<XmlElement>,
        link: Option<LinkCtx>,
        ids: &mut IdGen,
    ) {
        // Handle leading markers from modified/orig BEFORE the token.
        let link_same = match (&self.open_link, &link) {
            (None, None) => true,
            (Some(a), Some(b)) => a.identity_key() == b.identity_key() && a.r_id == b.r_id,
            _ => false,
        };
        if !link_same {
            self.flush_link(ids);
            self.open_link = link;
        }
        if self.open_mode != mode {
            self.flush_wrapper(ids);
            self.open_mode = mode;
            self.open_rpr = None;
        }

        // Handle complex field tokens atomically (multiple runs).
        if let TokenKind::Field { runs, .. } = &tok.kind {
            self.flush_text(ids);
            for n in runs {
                let mut cloned = n.clone();
                if mode == ChangeMode::Delete {
                    if let XmlNode::Element(ref mut e) = cloned {
                        convert_t_to_del_text(e, &ids.prefix);
                    }
                }
                self.open_wrapper_children.push(cloned);
            }
            self.open_rpr = None;
            return;
        }

        // Handle plain text coalescing.
        if let TokenKind::Text(s) = &tok.kind {
            if self.open_rpr != rpr {
                self.flush_text(ids);
                self.open_rpr = rpr;
            }
            self.open_text.push_str(s);
            return;
        }

        // Handle non-text inline tokens.
        self.flush_text(ids);
        if let Some(el) = token_to_run(tok, mode, rpr.as_ref(), ids) {
            // `w:fldSimple` / `m:oMath` live directly inside `w:p`, not inside an extra `w:ins`/`w:del` wrapper.
            if el.local() == "fldSimple"
                || el.prefix() == "m"
                || (matches!(el.local(), "ins" | "del" | "moveFrom" | "moveTo")
                    && el.child_elements().any(|c| c.prefix() == "m"))
            {
                self.flush_wrapper(ids);
                self.open_link_children.push(XmlNode::Element(el));
            } else {
                self.open_wrapper_children.push(XmlNode::Element(el));
            }
        }
        self.open_rpr = None;
    }

    fn finish(mut self, ids: &mut IdGen) -> Vec<XmlNode> {
        self.flush_link(ids);
        self.out
    }
}

/// Emit all tokens of a single paragraph in one uniform change mode (`Insert`, `Delete`, `MoveFrom`, `MoveTo`).
pub fn emit_whole_paragraph_content(
    p: &XmlElement,
    mode: ChangeMode,
    target_para_style: Option<&str>,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    is_orig: bool,
) -> Vec<XmlNode> {
    let styles = if is_orig { ctx.orig_styles } else { ctx.mod_styles };
    let rels = if is_orig { ctx.orig_rels } else { ctx.mod_rels };
    let media_hashes = if is_orig {
        ctx.orig_media_hashes
    } else {
        ctx.mod_media_hashes
    };
    let resolver = |rid: &str| rels.get(rid).map(|r| r.target.clone()).unwrap_or_default();
    let parsed = tokenize_paragraph(p, styles, target_para_style, &resolver, media_hashes);

    let mut b = ParagraphBuilder::new();
    for tok in &parsed.tokens {
        // Keep modified's zero-width comment/bookmark markers; omit orig's markers and commentReference to avoid dangling comment refs.
        if !is_orig {
            for m in &tok.leading_markers {
                b.push_raw_marker(m.clone(), ids);
            }
        } else if matches!(&tok.kind, TokenKind::Atomic { el, .. } if el.local() == "commentReference") {
            continue;
        }
        let rpr = if is_orig && mode == ChangeMode::Delete {
            materialize_format_overrides(
                &ids.prefix,
                tok.rpr.as_ref(),
                tok.fmt_bits,
                ctx.mod_styles,
                target_para_style,
            )
        } else {
            tok.rpr.clone()
        };
        let mut link = tok.link.clone();
        if is_orig {
            if let Some(ref mut l) = link {
                l.r_id = ctx.ensure_orig_link_rid(l);
            }
        }
        b.push_token(tok, mode, rpr, link, ids);
    }
    if !is_orig {
        for m in &parsed.tail_markers {
            b.push_raw_marker(m.clone(), ids);
        }
    }
    b.finish(ids)
}

/// Diff two matched paragraphs inline and return the new child nodes (excluding `w:pPr`).
/// Handles:
/// - Legal-aware Myers diff + anti-confetti smoothing
/// - Full formatting-only changes via `<w:rPrChange>` (preserving exact original formatting for Reject All!)
/// - Hyperlink add/remove/retarget (never wrapping `w:hyperlink` inside `w:ins`/`w:del`)
/// - Inside-text-box diffing (`w:txbxContent` synced across Choice & Fallback)
/// - Balanced comment/bookmark markers from `modified`
#[allow(clippy::too_many_arguments)]
pub fn diff_paragraph_inline(
    orig_p: &XmlElement,
    mod_p: &XmlElement,
    orig_para_style: Option<&str>,
    mod_para_style: Option<&str>,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    diff_txbx: &mut dyn FnMut(&XmlElement, &XmlElement, &mut DiffContext<'_>, &mut IdGen) -> Vec<XmlNode>,
) -> Vec<XmlNode> {
    let orig_resolver = |rid: &str| ctx.orig_rels.get(rid).map(|r| r.target.clone()).unwrap_or_default();
    let mod_resolver = |rid: &str| ctx.mod_rels.get(rid).map(|r| r.target.clone()).unwrap_or_default();

    let orig_parsed = tokenize_paragraph(
        orig_p,
        ctx.orig_styles,
        orig_para_style,
        &orig_resolver,
        ctx.orig_media_hashes,
    );
    let mod_parsed = tokenize_paragraph(
        mod_p,
        ctx.mod_styles,
        mod_para_style,
        &mod_resolver,
        ctx.mod_media_hashes,
    );

    let orig_keys: Vec<&str> = orig_parsed.tokens.iter().map(|t| t.key.as_str()).collect();
    let mod_keys: Vec<&str> = mod_parsed.tokens.iter().map(|t| t.key.as_str()).collect();

    let ops = smooth_anti_confetti(
        &orig_parsed.tokens,
        &mod_parsed.tokens,
        capture_diff_slices(Algorithm::Myers, &orig_keys, &mod_keys),
    );

    let mut b = ParagraphBuilder::new();
    for op in ops {
        match op {
            DiffOp::Equal {
                old_index,
                new_index,
                len,
            } => {
                let mut off = 0usize;
                while off < len {
                    let ot0 = &orig_parsed.tokens[old_index + off];
                    let mt0 = &mod_parsed.tokens[new_index + off];
                    let old_link0 = ot0.link_identity();
                    let new_link0 = mt0.link_identity();

                    if old_link0 != new_link0 {
                        // Group contiguous Equal tokens sharing the same (old_link -> new_link) change
                        // so Accept All and Reject All each see ONE intact hyperlink span.
                        let start_off = off;
                        while off < len {
                            let ot = &orig_parsed.tokens[old_index + off];
                            let mt = &mod_parsed.tokens[new_index + off];
                            if ot.link_identity() != old_link0 || mt.link_identity() != new_link0 {
                                break;
                            }
                            off += 1;
                        }
                        // Preserve leading markers from modified before the link change.
                        for k in start_off..off {
                            let mt = &mod_parsed.tokens[new_index + k];
                            for m in &mt.leading_markers {
                                b.push_raw_marker(m.clone(), ids);
                            }
                        }
                        // Emit full old-link span as deleted.
                        for k in start_off..off {
                            let ot = &orig_parsed.tokens[old_index + k];
                            let mt = &mod_parsed.tokens[new_index + k];
                            if let (TokenKind::FootnoteRef(oid), TokenKind::FootnoteRef(mid)) = (&ot.kind, &mt.kind) {
                                ctx.footnote_pairs.push((Some(oid.clone()), Some(mid.clone())));
                            } else if let (TokenKind::EndnoteRef(oid), TokenKind::EndnoteRef(mid)) = (&ot.kind, &mt.kind) {
                                ctx.endnote_pairs.push((Some(oid.clone()), Some(mid.clone())));
                            }
                            let del_rpr = materialize_format_overrides(
                                &ids.prefix,
                                ot.rpr.as_ref(),
                                ot.fmt_bits,
                                ctx.mod_styles,
                                mod_para_style,
                            );
                            let mut olink = ot.link.clone();
                            if let Some(ref mut l) = olink {
                                l.r_id = ctx.ensure_orig_link_rid(l);
                            }
                            b.push_token(ot, ChangeMode::Delete, del_rpr, olink, ids);
                        }
                        // Emit full new-link span as inserted.
                        for k in start_off..off {
                            let mt = &mod_parsed.tokens[new_index + k];
                            b.push_token(mt, ChangeMode::Insert, mt.rpr.clone(), mt.link.clone(), ids);
                        }
                        continue;
                    }

                    // Preserve modified's markers (bookmarks, commentRangeStart/End).
                    for m in &mt0.leading_markers {
                        b.push_raw_marker(m.clone(), ids);
                    }

                    // Track paired footnote/endnote ids so note bodies diff in place.
                    if let (TokenKind::FootnoteRef(oid), TokenKind::FootnoteRef(mid)) = (&ot0.kind, &mt0.kind) {
                        ctx.footnote_pairs.push((Some(oid.clone()), Some(mid.clone())));
                    } else if let (TokenKind::EndnoteRef(oid), TokenKind::EndnoteRef(mid)) = (&ot0.kind, &mt0.kind) {
                        ctx.endnote_pairs.push((Some(oid.clone()), Some(mid.clone())));
                    }

                    // Check effective visible formatting difference -> emit real w:rPrChange!
                    let rpr = if !mt0.is_whitespace() && ot0.eff_fmt != mt0.eff_fmt {
                        let mut new_rpr = mt0
                            .rpr
                            .clone()
                            .unwrap_or_else(|| XmlElement::w(&ids.prefix, "rPr"));
                        let mut rpr_change = ids.make_wrapper("rPrChange", AUTHOR_FORMATTING);
                        let old_snap = build_old_rpr_snapshot(
                            &ids.prefix,
                            ot0.rpr.as_ref(),
                            &ot0.eff_fmt,
                            &mt0.eff_fmt,
                        );
                        rpr_change.children.push(XmlNode::Element(old_snap));
                        insert_rpr_child(&mut new_rpr, rpr_change);
                        crate::xml_tree::canonicalize_rpr(&mut new_rpr, false);
                        Some(new_rpr)
                    } else {
                        mt0.rpr.clone()
                    };

                    b.push_token(mt0, ChangeMode::Normal, rpr, mt0.link.clone(), ids);
                    off += 1;
                }
            }
            DiffOp::Delete {
                old_index,
                old_len,
                ..
            } => {
                for tok in &orig_parsed.tokens[old_index..old_index + old_len] {
                    if let TokenKind::FootnoteRef(oid) = &tok.kind {
                        ctx.footnote_pairs.push((Some(oid.clone()), None));
                    } else if let TokenKind::EndnoteRef(oid) = &tok.kind {
                        ctx.endnote_pairs.push((Some(oid.clone()), None));
                    }
                    let del_rpr = materialize_format_overrides(
                        &ids.prefix,
                        tok.rpr.as_ref(),
                        tok.fmt_bits,
                        ctx.mod_styles,
                        mod_para_style,
                    );
                    let mut olink = tok.link.clone();
                    if let Some(ref mut l) = olink {
                        l.r_id = ctx.ensure_orig_link_rid(l);
                    }
                    b.push_token(tok, ChangeMode::Delete, del_rpr, olink, ids);
                }
            }
            DiffOp::Insert {
                new_index,
                new_len,
                ..
            } => {
                for tok in &mod_parsed.tokens[new_index..new_index + new_len] {
                    for m in &tok.leading_markers {
                        b.push_raw_marker(m.clone(), ids);
                    }
                    if let TokenKind::FootnoteRef(mid) = &tok.kind {
                        ctx.footnote_pairs.push((None, Some(mid.clone())));
                    } else if let TokenKind::EndnoteRef(mid) = &tok.kind {
                        ctx.endnote_pairs.push((None, Some(mid.clone())));
                    }
                    b.push_token(tok, ChangeMode::Insert, tok.rpr.clone(), tok.link.clone(), ids);
                }
            }
            DiffOp::Replace {
                old_index,
                old_len,
                new_index,
                new_len,
            } => {
                // Check for aligned text-box pairs inside this replace hunk -> diff INSIDE w:txbxContent!
                let old_slice = &orig_parsed.tokens[old_index..old_index + old_len];
                let new_slice = &mod_parsed.tokens[new_index..new_index + new_len];
                if old_len == 1 && new_len == 1 {
                    if let (
                        TokenKind::Atomic {
                            el: oel,
                            has_textbox: true,
                            ..
                        },
                        TokenKind::Atomic {
                            el: mel,
                            has_textbox: true,
                            ..
                        },
                    ) = (&old_slice[0].kind, &new_slice[0].kind)
                    {
                        for m in &new_slice[0].leading_markers {
                            b.push_raw_marker(m.clone(), ids);
                        }
                        let mut merged_el = mel.clone();
                        diff_textboxes_in_element(oel, &mut merged_el, ctx, ids, diff_txbx);
                        let merged_tok = Token {
                            key: new_slice[0].key.clone(),
                            kind: TokenKind::Atomic {
                                key: new_slice[0].key.clone(),
                                el: merged_el,
                                has_textbox: true,
                            },
                            rpr: new_slice[0].rpr.clone(),
                            fmt_bits: new_slice[0].fmt_bits,
                            eff_fmt: new_slice[0].eff_fmt.clone(),
                            link: new_slice[0].link.clone(),
                            leading_markers: Vec::new(),
                            trailing_markers: Vec::new(),
                        };
                        b.push_token(&merged_tok, ChangeMode::Normal, new_slice[0].rpr.clone(), new_slice[0].link.clone(), ids);
                        continue;
                    }
                }

                // Ordinary replace: emit deletions then insertions (trimming shared outer markers cleanly).
                for tok in old_slice {
                    if let TokenKind::FootnoteRef(oid) = &tok.kind {
                        ctx.footnote_pairs.push((Some(oid.clone()), None));
                    } else if let TokenKind::EndnoteRef(oid) = &tok.kind {
                        ctx.endnote_pairs.push((Some(oid.clone()), None));
                    }
                    let del_rpr = materialize_format_overrides(
                        &ids.prefix,
                        tok.rpr.as_ref(),
                        tok.fmt_bits,
                        ctx.mod_styles,
                        mod_para_style,
                    );
                    let mut olink = tok.link.clone();
                    if let Some(ref mut l) = olink {
                        l.r_id = ctx.ensure_orig_link_rid(l);
                    }
                    b.push_token(tok, ChangeMode::Delete, del_rpr, olink, ids);
                }
                for tok in new_slice {
                    for m in &tok.leading_markers {
                        b.push_raw_marker(m.clone(), ids);
                    }
                    if let TokenKind::FootnoteRef(mid) = &tok.kind {
                        ctx.footnote_pairs.push((None, Some(mid.clone())));
                    } else if let TokenKind::EndnoteRef(mid) = &tok.kind {
                        ctx.endnote_pairs.push((None, Some(mid.clone())));
                    }
                    b.push_token(tok, ChangeMode::Insert, tok.rpr.clone(), tok.link.clone(), ids);
                }
            }
        }
    }

    for m in &mod_parsed.tail_markers {
        b.push_raw_marker(m.clone(), ids);
    }
    b.finish(ids)
}

/// Emit the origin side of an edited moved paragraph: unchanged words as sibling `w:moveFrom`
/// and deleted/replaced original words as sibling `w:del` (never nested inside `w:moveTo`).
#[allow(clippy::too_many_arguments)]
pub fn diff_paragraph_moved_from(
    orig_p: &XmlElement,
    mod_p: &XmlElement,
    orig_para_style: Option<&str>,
    mod_para_style: Option<&str>,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Vec<XmlNode> {
    let orig_resolver = |rid: &str| ctx.orig_rels.get(rid).map(|r| r.target.clone()).unwrap_or_default();
    let mod_resolver = |rid: &str| ctx.mod_rels.get(rid).map(|r| r.target.clone()).unwrap_or_default();

    let orig_parsed = tokenize_paragraph(
        orig_p,
        ctx.orig_styles,
        orig_para_style,
        &orig_resolver,
        ctx.orig_media_hashes,
    );
    let mod_parsed = tokenize_paragraph(
        mod_p,
        ctx.mod_styles,
        mod_para_style,
        &mod_resolver,
        ctx.mod_media_hashes,
    );

    let orig_keys: Vec<&str> = orig_parsed.tokens.iter().map(|t| t.key.as_str()).collect();
    let mod_keys: Vec<&str> = mod_parsed.tokens.iter().map(|t| t.key.as_str()).collect();

    let ops = smooth_anti_confetti(
        &orig_parsed.tokens,
        &mod_parsed.tokens,
        capture_diff_slices(Algorithm::Myers, &orig_keys, &mod_keys),
    );

    let mut b = ParagraphBuilder::new();
    for op in ops {
        match op {
            DiffOp::Equal { old_index, len, .. } => {
                for ot in &orig_parsed.tokens[old_index..old_index + len] {
                    let rpr = materialize_format_overrides(
                        &ids.prefix,
                        ot.rpr.as_ref(),
                        ot.fmt_bits,
                        ctx.mod_styles,
                        mod_para_style,
                    );
                    let mut olink = ot.link.clone();
                    if let Some(ref mut l) = olink {
                        l.r_id = ctx.ensure_orig_link_rid(l);
                    }
                    b.push_token(ot, ChangeMode::MoveFrom, rpr, olink, ids);
                }
            }
            DiffOp::Delete {
                old_index,
                old_len,
                ..
            }
            | DiffOp::Replace {
                old_index,
                old_len,
                ..
            } => {
                for ot in &orig_parsed.tokens[old_index..old_index + old_len] {
                    if let TokenKind::FootnoteRef(oid) = &ot.kind {
                        ctx.footnote_pairs.push((Some(oid.clone()), None));
                    } else if let TokenKind::EndnoteRef(oid) = &ot.kind {
                        ctx.endnote_pairs.push((Some(oid.clone()), None));
                    }
                    let rpr = materialize_format_overrides(
                        &ids.prefix,
                        ot.rpr.as_ref(),
                        ot.fmt_bits,
                        ctx.mod_styles,
                        mod_para_style,
                    );
                    let mut olink = ot.link.clone();
                    if let Some(ref mut l) = olink {
                        l.r_id = ctx.ensure_orig_link_rid(l);
                    }
                    b.push_token(ot, ChangeMode::Delete, rpr, olink, ids);
                }
            }
            DiffOp::Insert { .. } => {}
        }
    }
    b.finish(ids)
}

/// Emit the destination side of an edited moved paragraph: unchanged words as sibling `w:moveTo`
/// and inserted/replaced modified words as sibling `w:ins`.
#[allow(clippy::too_many_arguments)]
pub fn diff_paragraph_moved_to(
    orig_p: &XmlElement,
    mod_p: &XmlElement,
    orig_para_style: Option<&str>,
    mod_para_style: Option<&str>,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
) -> Vec<XmlNode> {
    let orig_resolver = |rid: &str| ctx.orig_rels.get(rid).map(|r| r.target.clone()).unwrap_or_default();
    let mod_resolver = |rid: &str| ctx.mod_rels.get(rid).map(|r| r.target.clone()).unwrap_or_default();

    let orig_parsed = tokenize_paragraph(
        orig_p,
        ctx.orig_styles,
        orig_para_style,
        &orig_resolver,
        ctx.orig_media_hashes,
    );
    let mod_parsed = tokenize_paragraph(
        mod_p,
        ctx.mod_styles,
        mod_para_style,
        &mod_resolver,
        ctx.mod_media_hashes,
    );

    let orig_keys: Vec<&str> = orig_parsed.tokens.iter().map(|t| t.key.as_str()).collect();
    let mod_keys: Vec<&str> = mod_parsed.tokens.iter().map(|t| t.key.as_str()).collect();

    let ops = smooth_anti_confetti(
        &orig_parsed.tokens,
        &mod_parsed.tokens,
        capture_diff_slices(Algorithm::Myers, &orig_keys, &mod_keys),
    );

    let mut b = ParagraphBuilder::new();
    for op in ops {
        match op {
            DiffOp::Equal {
                old_index,
                new_index,
                len,
            } => {
                for off in 0..len {
                    let ot = &orig_parsed.tokens[old_index + off];
                    let mt = &mod_parsed.tokens[new_index + off];
                    for m in &mt.leading_markers {
                        b.push_raw_marker(m.clone(), ids);
                    }
                    if let (TokenKind::FootnoteRef(oid), TokenKind::FootnoteRef(mid)) = (&ot.kind, &mt.kind) {
                        ctx.footnote_pairs.push((Some(oid.clone()), Some(mid.clone())));
                    } else if let (TokenKind::EndnoteRef(oid), TokenKind::EndnoteRef(mid)) = (&ot.kind, &mt.kind) {
                        ctx.endnote_pairs.push((Some(oid.clone()), Some(mid.clone())));
                    }
                    b.push_token(mt, ChangeMode::MoveTo, mt.rpr.clone(), mt.link.clone(), ids);
                }
            }
            DiffOp::Insert {
                new_index,
                new_len,
                ..
            }
            | DiffOp::Replace {
                new_index,
                new_len,
                ..
            } => {
                for mt in &mod_parsed.tokens[new_index..new_index + new_len] {
                    for m in &mt.leading_markers {
                        b.push_raw_marker(m.clone(), ids);
                    }
                    if let TokenKind::FootnoteRef(mid) = &mt.kind {
                        ctx.footnote_pairs.push((None, Some(mid.clone())));
                    } else if let TokenKind::EndnoteRef(mid) = &mt.kind {
                        ctx.endnote_pairs.push((None, Some(mid.clone())));
                    }
                    b.push_token(mt, ChangeMode::Insert, mt.rpr.clone(), mt.link.clone(), ids);
                }
            }
            DiffOp::Delete { .. } => {}
        }
    }

    for m in &mod_parsed.tail_markers {
        b.push_raw_marker(m.clone(), ids);
    }
    b.finish(ids)
}

/// Diff every `w:txbxContent` inside `orig_el` against the corresponding `w:txbxContent`
/// in `mod_el` (handles BOTH `mc:Choice` and `mc:Fallback` copies so Word/Checker agree).
fn diff_textboxes_in_element(
    orig_el: &XmlElement,
    mod_el: &mut XmlElement,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    diff_txbx: &mut dyn FnMut(&XmlElement, &XmlElement, &mut DiffContext<'_>, &mut IdGen) -> Vec<XmlNode>,
) {
    let mut orig_boxes = Vec::new();
    collect_txbx(orig_el, &mut orig_boxes);
    let mut idx = 0usize;
    replace_txbx(mod_el, &orig_boxes, &mut idx, ctx, ids, diff_txbx);
}

fn collect_txbx<'a>(el: &'a XmlElement, out: &mut Vec<&'a XmlElement>) {
    if el.local() == "txbxContent" {
        out.push(el);
        return;
    }
    for c in el.child_elements() {
        collect_txbx(c, out);
    }
}

fn replace_txbx(
    el: &mut XmlElement,
    orig_boxes: &[&XmlElement],
    idx: &mut usize,
    ctx: &mut DiffContext<'_>,
    ids: &mut IdGen,
    diff_txbx: &mut dyn FnMut(&XmlElement, &XmlElement, &mut DiffContext<'_>, &mut IdGen) -> Vec<XmlNode>,
) {
    if el.local() == "txbxContent" {
        if let Some(orig_box) = orig_boxes.get(*idx) {
            let new_children = diff_txbx(orig_box, el, ctx, ids);
            el.children = new_children;
        }
        *idx += 1;
        return;
    }
    for c in el.child_elements_mut() {
        replace_txbx(c, orig_boxes, idx, ctx, ids, diff_txbx);
    }
}

/// Smooth tiny isolated equalities (like a single space or comma) sandwiched between
/// Replace hunks so runs of 3+ adjacent changed words coalesce cleanly without confetti.
fn smooth_anti_confetti(orig: &[Token], modi: &[Token], ops: Vec<DiffOp>) -> Vec<DiffOp> {
    let _ = orig;
    let mut out: Vec<DiffOp> = Vec::with_capacity(ops.len());
    for op in ops {
        out.push(op);
        while out.len() >= 3 {
            let len = out.len();
            let (a, mid, c) = (out[len - 3], out[len - 2], out[len - 1]);
            let is_tiny_eq = matches!(mid, DiffOp::Equal { new_index, len: ml, .. } if ml == 1 && {
                let t = &modi[new_index];
                matches!(t.kind, TokenKind::Text(ref s) if s.chars().count() == 1 && !s.chars().next().unwrap().is_alphanumeric())
            });
            if !is_tiny_eq {
                break;
            }
            if let (
                DiffOp::Replace {
                    old_index: oa,
                    old_len: ola,
                    new_index: na,
                    new_len: nla,
                },
                DiffOp::Equal { len: ml, .. },
                DiffOp::Replace {
                    old_len: olc,
                    new_len: nlc,
                    ..
                },
            ) = (a, mid, c)
            {
                let merged = DiffOp::Replace {
                    old_index: oa,
                    old_len: ola + ml + olc,
                    new_index: na,
                    new_len: nla + ml + nlc,
                };
                out.truncate(len - 3);
                out.push(merged);
            } else {
                break;
            }
        }
    }
    out
}

/// Helper to build a single `w:del` or `w:ins` paragraph mark flag on `w:pPr/w:rPr`.
pub fn set_para_mark_change(ppr: &mut XmlElement, ids: &mut IdGen, flag: &str, author: &str) {
    let mut rpr = match ppr.first_child("rPr") {
        Some(existing) => existing.clone(),
        None => XmlElement::w(&ids.prefix, "rPr"),
    };
    ppr.remove_child_elements(|c| c.local() == "rPr");
    rpr.remove_child_elements(|c| matches!(c.local(), "ins" | "del" | "moveFrom" | "moveTo"));
    let el = ids.make_wrapper(flag, author);
    crate::xml_tree::insert_para_rpr_child(&mut rpr, el);
    crate::xml_tree::insert_ppr_child(ppr, rpr);
}
