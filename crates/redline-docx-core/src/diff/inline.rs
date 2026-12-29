use crate::diff::ids::{IdGen, AUTHOR_DELETED, AUTHOR_FORMATTING, AUTHOR_INSERTED};
use crate::diff::tokenize::{tokenize_paragraph, LinkCtx, SdtCtx, Token, TokenKind};
use crate::styles::{build_old_rpr_snapshot, materialize_format_overrides, StyleSheet};
use crate::xml_tree::{insert_rpr_child, needs_xml_space_preserve, XmlElement, XmlNode};
use similar::{capture_diff_slices, Algorithm, DiffOp};
use std::collections::{BTreeMap, BTreeSet};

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
    pub orig_rels: &'a BTreeMap<String, RelInfo>,
    pub mod_rels: &'a BTreeMap<String, RelInfo>,
    pub orig_media_hashes: &'a BTreeMap<String, String>,
    pub mod_media_hashes: &'a BTreeMap<String, String>,
    /// Map from `orig` numId -> `out` numId (applied ONLY to deleted paragraphs from orig).
    pub num_id_map: &'a BTreeMap<String, String>,
    /// Map from `orig` footnote id -> `mod` footnote id collected during body diff.
    pub footnote_pairs: Vec<(Option<String>, Option<String>)>,
    pub endnote_pairs: Vec<(Option<String>, Option<String>)>,
    /// Original note ids emitted inside `w:moveFrom` (need a cloned deleted copy if `mod` keeps the note).
    pub move_from_footnote_ids: BTreeSet<String>,
    pub move_from_endnote_ids: BTreeSet<String>,
    /// Remapped ids for deleted `orig` notes that collided with `mod` note ids.
    pub orig_footnote_remap: BTreeMap<String, String>,
    pub orig_endnote_remap: BTreeMap<String, String>,
    /// Link rels imported from `orig` into the current part: (rel_type, external, target) -> rId.
    pub imported_link_rels: BTreeMap<(String, bool, String), String>,
    pub new_link_rels_to_add: Vec<(String, String, String, bool)>,
    pub used_rel_ids: BTreeSet<String>,
    /// Original document part name for resource imports.
    pub orig_part_name: String,
}

impl<'a> DiffContext<'a> {
    #[allow(clippy::too_many_arguments)]
    pub fn new(
        orig_styles: &'a StyleSheet,
        mod_styles: &'a StyleSheet,
        orig_rels: &'a BTreeMap<String, RelInfo>,
        mod_rels: &'a BTreeMap<String, RelInfo>,
        orig_media_hashes: &'a BTreeMap<String, String>,
        mod_media_hashes: &'a BTreeMap<String, String>,
        num_id_map: &'a BTreeMap<String, String>,
        used_rel_ids: BTreeSet<String>,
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
            move_from_footnote_ids: BTreeSet::new(),
            move_from_endnote_ids: BTreeSet::new(),
            orig_footnote_remap: BTreeMap::new(),
            orig_endnote_remap: BTreeMap::new(),
            imported_link_rels: BTreeMap::new(),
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

    pub fn ensure_orig_link_rid(&mut self, link: &LinkCtx, preferred_rid: Option<&str>) -> Option<String> {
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
        // Honor an adjacent surviving modified link's rId when it points to the exact same destination.
        if let Some(prid) = preferred_rid {
            if let Some(info) = self.mod_rels.get(prid) {
                if info.rel_type == rel_type && info.external == is_ext && info.target == link.target {
                    return Some(prid.to_string());
                }
            }
        }
        // Check if modified already has a rel with identical type, TargetMode, and target (deterministic BTreeMap order).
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

    pub fn next_free_note_id(&mut self, is_footnote: bool, used: &mut BTreeSet<i64>, orig_id: &str) -> String {
        let existing_map = if is_footnote {
            &self.orig_footnote_remap
        } else {
            &self.orig_endnote_remap
        };
        if let Some(mapped) = existing_map.get(orig_id) {
            return mapped.clone();
        }
        let mut next_id = used
            .iter()
            .copied()
            .filter(|&v| v < i64::MAX)
            .max()
            .map_or(1, |v| v.saturating_add(1));
        if used.contains(&next_id) {
            next_id = (1i64..).find(|cand| !used.contains(cand)).unwrap_or(1);
        }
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
                let cloned = el.clone();
                if el.local() == "fldSimple" {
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

fn wrap_sdt(ctx: SdtCtx, kids: Vec<XmlNode>) -> XmlNode {
    let mut shell = ctx.shell;
    if let Some(sc) = shell.first_child_mut("sdtContent") {
        sc.children = kids;
    }
    XmlNode::Element(shell)
}

fn custom_xml_range_tags(mode: ChangeMode) -> Option<(&'static str, &'static str, &'static str)> {
    match mode {
        ChangeMode::Insert => Some(("customXmlInsRangeStart", "customXmlInsRangeEnd", AUTHOR_INSERTED)),
        ChangeMode::Delete => Some(("customXmlDelRangeStart", "customXmlDelRangeEnd", AUTHOR_DELETED)),
        ChangeMode::MoveFrom => Some((
            "customXmlMoveFromRangeStart",
            "customXmlMoveFromRangeEnd",
            crate::diff::ids::AUTHOR_MOVED,
        )),
        ChangeMode::MoveTo => Some((
            "customXmlMoveToRangeStart",
            "customXmlMoveToRangeEnd",
            crate::diff::ids::AUTHOR_MOVED,
        )),
        ChangeMode::Normal => None,
    }
}

/// Emit a wholly inserted, deleted, or moved `<w:sdt>` wrapped with two
/// `w:customXml{Ins,Del,MoveFrom,MoveTo}RangeStart/End` pairs covering its opening and closing edges.
pub fn emit_tracked_sdt(mut sdt: XmlElement, mode: ChangeMode, ids: &mut IdGen) -> Vec<XmlNode> {
    let Some((start_tag, end_tag, author)) = custom_xml_range_tags(mode) else {
        return vec![XmlNode::Element(sdt)];
    };
    if sdt.first_child("sdtContent").is_none() {
        return vec![XmlNode::Element(sdt)];
    }
    let start1 = ids.make_wrapper(start_tag, author);
    let id1 = start1.get_w_attr("id").unwrap_or("").to_string();
    let end1 = ids.make_range_end(end_tag, &id1);

    let start2 = ids.make_wrapper(start_tag, author);
    let id2 = start2.get_w_attr("id").unwrap_or("").to_string();
    let end2 = ids.make_range_end(end_tag, &id2);

    if let Some(sc) = sdt.first_child_mut("sdtContent") {
        sc.children.insert(0, XmlNode::Element(end1));
        sc.children.push(XmlNode::Element(start2));
    }
    vec![
        XmlNode::Element(start1),
        XmlNode::Element(sdt),
        XmlNode::Element(end2),
    ]
}

/// Emit a wholly inserted, deleted, or moved `<w:customXml>` wrapped with two
/// `w:customXml{Ins,Del,MoveFrom,MoveTo}RangeStart/End` pairs covering its opening and closing edges.
pub fn emit_tracked_custom_xml(mut el: XmlElement, mode: ChangeMode, ids: &mut IdGen) -> Vec<XmlNode> {
    let Some((start_tag, end_tag, author)) = custom_xml_range_tags(mode) else {
        return vec![XmlNode::Element(el)];
    };
    let start1 = ids.make_wrapper(start_tag, author);
    let id1 = start1.get_w_attr("id").unwrap_or("").to_string();
    let end1 = ids.make_range_end(end_tag, &id1);

    let start2 = ids.make_wrapper(start_tag, author);
    let id2 = start2.get_w_attr("id").unwrap_or("").to_string();
    let end2 = ids.make_range_end(end_tag, &id2);

    let insert_at = el
        .children
        .iter()
        .position(|n| !matches!(n, XmlNode::Element(c) if c.local() == "customXmlPr"))
        .unwrap_or(el.children.len());
    el.children.insert(insert_at, XmlNode::Element(end1));
    el.children.push(XmlNode::Element(start2));
    vec![
        XmlNode::Element(start1),
        XmlNode::Element(el),
        XmlNode::Element(end2),
    ]
}

#[derive(Debug, Default, Clone, Copy)]
pub struct SdtViewTrack {
    has_normal: bool,
    has_ins: bool,
    has_del: bool,
    has_move_from: bool,
    has_move_to: bool,
}

impl SdtViewTrack {
    pub fn record(&mut self, mode: ChangeMode) {
        match mode {
            ChangeMode::Normal => self.has_normal = true,
            ChangeMode::Insert => self.has_ins = true,
            ChangeMode::Delete => self.has_del = true,
            ChangeMode::MoveFrom => self.has_move_from = true,
            ChangeMode::MoveTo => self.has_move_to = true,
        }
    }

    pub fn whole_change_mode(&self) -> Option<ChangeMode> {
        if self.has_normal {
            return None;
        }
        let in_acc = self.has_ins || self.has_move_to;
        let in_rej = self.has_del || self.has_move_from;
        if in_acc && in_rej {
            return None;
        }
        if self.has_move_to {
            Some(ChangeMode::MoveTo)
        } else if self.has_ins {
            Some(ChangeMode::Insert)
        } else if self.has_move_from {
            Some(ChangeMode::MoveFrom)
        } else if self.has_del {
            Some(ChangeMode::Delete)
        } else {
            None
        }
    }
}

fn sdt_same(a: &SdtCtx, b: &SdtCtx) -> bool {
    a.instance_id == b.instance_id && a.link_depth == b.link_depth && a.identity == b.identity
}

fn link_same(a: &LinkCtx, b: &LinkCtx) -> bool {
    a.instance_id == b.instance_id && a.identity_key() == b.identity_key() && a.r_id == b.r_id
}

enum OpenContainer {
    Sdt(SdtCtx, Vec<XmlNode>, SdtViewTrack),
    Link(LinkCtx, Vec<XmlNode>),
}

enum ContainerSpec<'a> {
    Sdt(&'a SdtCtx),
    Link(&'a LinkCtx),
}

impl OpenContainer {
    fn matches(&self, spec: &ContainerSpec<'_>) -> bool {
        match (self, spec) {
            (OpenContainer::Sdt(a, _, _), ContainerSpec::Sdt(b)) => sdt_same(a, b),
            (OpenContainer::Link(a, _), ContainerSpec::Link(b)) => link_same(a, b),
            _ => false,
        }
    }

    fn kids_mut(&mut self) -> &mut Vec<XmlNode> {
        match self {
            OpenContainer::Sdt(_, k, _) | OpenContainer::Link(_, k) => k,
        }
    }
}

/// Coalescing builder that preserves exact nesting of `<w:sdt>` and nested `<w:hyperlink>`
/// elements while merging adjacent text runs sharing `(containers, ChangeMode, rPr)`.
struct ParagraphBuilder {
    out: Vec<XmlNode>,
    open_containers: Vec<OpenContainer>,
    open_mode: ChangeMode,
    open_rpr: Option<XmlElement>,
    open_text: String,
    open_wrapper_children: Vec<XmlNode>,
}

impl ParagraphBuilder {
    fn new() -> Self {
        Self {
            out: Vec::new(),
            open_containers: Vec::new(),
            open_mode: ChangeMode::Normal,
            open_rpr: None,
            open_text: String::new(),
            open_wrapper_children: Vec::new(),
        }
    }

    fn push_container_node(&mut self, node: XmlNode) {
        if let Some(top) = self.open_containers.last_mut() {
            top.kids_mut().push(node);
        } else {
            self.out.push(node);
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
        match self.open_mode {
            ChangeMode::Normal => {
                for k in kids {
                    self.push_container_node(k);
                }
            }
            ChangeMode::Insert => {
                let mut w = ids.make_wrapper("ins", AUTHOR_INSERTED);
                w.children = kids;
                self.push_container_node(XmlNode::Element(w));
            }
            ChangeMode::Delete => {
                let mut w = ids.make_wrapper("del", AUTHOR_DELETED);
                w.children = kids;
                self.push_container_node(XmlNode::Element(w));
            }
            ChangeMode::MoveFrom => {
                let mut w = ids.make_wrapper("moveFrom", crate::diff::ids::AUTHOR_MOVED);
                w.children = kids;
                self.push_container_node(XmlNode::Element(w));
            }
            ChangeMode::MoveTo => {
                let mut w = ids.make_wrapper("moveTo", crate::diff::ids::AUTHOR_MOVED);
                w.children = kids;
                self.push_container_node(XmlNode::Element(w));
            }
        }
    }

    fn pop_container(&mut self, ids: &mut IdGen) {
        let Some(top) = self.open_containers.pop() else {
            return;
        };
        match top {
            OpenContainer::Sdt(ctx, kids, track) => {
                if kids.is_empty() {
                    return;
                }
                let node = wrap_sdt(ctx, kids);
                match (node, track.whole_change_mode()) {
                    (XmlNode::Element(shell), Some(cm)) => {
                        for n in emit_tracked_sdt(shell, cm, ids) {
                            self.push_container_node(n);
                        }
                    }
                    (other, _) => self.push_container_node(other),
                }
            }
            OpenContainer::Link(link, kids) => {
                if kids.is_empty() {
                    return;
                }
                let mut h = XmlElement::w(&ids.prefix, "hyperlink");
                h.attrs = link.attrs;
                if let Some(rid) = link.r_id {
                    h.set_attr("r:id", rid);
                }
                if let Some(anc) = link.anchor {
                    h.set_attr(ids.qn("anchor"), anc);
                }
                h.children = kids;
                self.push_container_node(XmlNode::Element(h));
            }
        }
    }

    fn sync_containers(&mut self, sdts: &[SdtCtx], links: &[LinkCtx], ids: &mut IdGen) {
        let mut target: Vec<ContainerSpec<'_>> = Vec::with_capacity(sdts.len() + links.len());
        let max_depth = links.len();
        for (d, link) in links.iter().enumerate() {
            for s in sdts {
                if s.link_depth.min(max_depth) == d {
                    target.push(ContainerSpec::Sdt(s));
                }
            }
            target.push(ContainerSpec::Link(link));
        }
        for s in sdts {
            if s.link_depth.min(max_depth) == max_depth {
                target.push(ContainerSpec::Sdt(s));
            }
        }
        let common = self
            .open_containers
            .iter()
            .zip(target.iter())
            .take_while(|(open, spec)| open.matches(spec))
            .count();
        if common < self.open_containers.len() || target.len() > self.open_containers.len() {
            self.flush_wrapper(ids);
            while self.open_containers.len() > common {
                self.pop_container(ids);
            }
            for spec in &target[common..] {
                match spec {
                    ContainerSpec::Sdt(s) => {
                        self.open_containers.push(OpenContainer::Sdt(
                            (*s).clone(),
                            Vec::new(),
                            SdtViewTrack::default(),
                        ));
                    }
                    ContainerSpec::Link(l) => {
                        self.open_containers
                            .push(OpenContainer::Link((*l).clone(), Vec::new()));
                    }
                }
            }
        }
    }

    fn push_raw_marker(&mut self, marker: XmlNode, ids: &mut IdGen) {
        // Keep markers outside text coalescing so comment/bookmark boundaries stay exact.
        self.flush_wrapper(ids);
        self.push_container_node(marker);
    }

    fn push_token(
        &mut self,
        tok: &Token,
        mode: ChangeMode,
        rpr: Option<XmlElement>,
        link_override: Option<&[LinkCtx]>,
        sdt_override: Option<&[SdtCtx]>,
        ids: &mut IdGen,
    ) {
        let sdts: &[SdtCtx] = sdt_override.unwrap_or(&tok.sdt_stack);
        let links: &[LinkCtx] = link_override.unwrap_or(&tok.link_stack);
        self.sync_containers(sdts, links, ids);
        for c in &mut self.open_containers {
            if let OpenContainer::Sdt(_, _, track) = c {
                track.record(mode);
            }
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

        // Expand tracked w:fldSimple into a complex field inside w:ins/w:del/w:moveFrom/w:moveTo
        // so w:instr stays inside the tracked-change wrapper (schema-valid in CT_RunTrackChange).
        if mode != ChangeMode::Normal {
            if let TokenKind::Atomic { el, .. } = &tok.kind {
                if el.local() == "fldSimple" {
                    self.flush_text(ids);
                    let instr = el.get_w_attr("instr").unwrap_or("");
                    let mut r_begin = XmlElement::w(&ids.prefix, "r");
                    let mut fc_begin = XmlElement::w(&ids.prefix, "fldChar");
                    fc_begin.set_attr(ids.qn("fldCharType"), "begin");
                    if let Some(lock) = el.get_w_attr("fldLock") {
                        fc_begin.set_attr(ids.qn("fldLock"), lock);
                    }
                    r_begin.children.push(XmlNode::Element(fc_begin));
                    self.open_wrapper_children.push(XmlNode::Element(r_begin));

                    let mut r_instr = XmlElement::w(&ids.prefix, "r");
                    let instr_tag = if mode == ChangeMode::Delete {
                        "delInstrText"
                    } else {
                        "instrText"
                    };
                    r_instr
                        .children
                        .push(XmlNode::Element(ids.make_text_el(instr_tag, instr)));
                    self.open_wrapper_children.push(XmlNode::Element(r_instr));

                    let mut r_sep = XmlElement::w(&ids.prefix, "r");
                    let mut fc_sep = XmlElement::w(&ids.prefix, "fldChar");
                    fc_sep.set_attr(ids.qn("fldCharType"), "separate");
                    r_sep.children.push(XmlNode::Element(fc_sep));
                    self.open_wrapper_children.push(XmlNode::Element(r_sep));

                    fn push_fld_simple_kids(
                        kids: &[XmlNode],
                        mode: ChangeMode,
                        prefix: &str,
                        out: &mut Vec<XmlNode>,
                    ) {
                        for k in kids {
                            match k {
                                XmlNode::Element(e) if e.local() == "hyperlink" => {
                                    // Unwrap hyperlink runs so w:hyperlink is never placed inside w:ins/w:del.
                                    push_fld_simple_kids(&e.children, mode, prefix, out);
                                }
                                XmlNode::Element(e) => {
                                    let mut cloned = e.clone();
                                    if mode == ChangeMode::Delete {
                                        convert_t_to_del_text(&mut cloned, prefix);
                                    }
                                    out.push(XmlNode::Element(cloned));
                                }
                                other => out.push(other.clone()),
                            }
                        }
                    }
                    push_fld_simple_kids(
                        &el.children,
                        mode,
                        &ids.prefix,
                        &mut self.open_wrapper_children,
                    );

                    let mut r_end = XmlElement::w(&ids.prefix, "r");
                    let mut fc_end = XmlElement::w(&ids.prefix, "fldChar");
                    fc_end.set_attr(ids.qn("fldCharType"), "end");
                    r_end.children.push(XmlNode::Element(fc_end));
                    self.open_wrapper_children.push(XmlNode::Element(r_end));

                    self.open_rpr = None;
                    return;
                }
            }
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
            // `w:fldSimple` / `m:oMath` live directly inside `w:p` / `w:sdtContent`, not inside an extra `w:ins`/`w:del` wrapper.
            if el.local() == "fldSimple"
                || el.prefix() == "m"
                || (matches!(el.local(), "ins" | "del" | "moveFrom" | "moveTo")
                    && el.child_elements().any(|c| c.prefix() == "m"))
            {
                self.flush_wrapper(ids);
                self.push_container_node(XmlNode::Element(el));
            } else {
                self.open_wrapper_children.push(XmlNode::Element(el));
            }
        }
        self.open_rpr = None;
    }

    fn finish(mut self, ids: &mut IdGen) -> Vec<XmlNode> {
        self.flush_wrapper(ids);
        while !self.open_containers.is_empty() {
            self.pop_container(ids);
        }
        self.out
    }
}

fn record_note_ref(ctx: &mut DiffContext<'_>, tok: &Token, mode: ChangeMode) {
    match &tok.kind {
        TokenKind::FootnoteRef(id) => match mode {
            ChangeMode::Delete => ctx.footnote_pairs.push((Some(id.clone()), None)),
            ChangeMode::MoveFrom => {
                ctx.move_from_footnote_ids.insert(id.clone());
                ctx.footnote_pairs.push((Some(id.clone()), None));
            }
            ChangeMode::Insert | ChangeMode::MoveTo => {
                ctx.footnote_pairs.push((None, Some(id.clone())));
            }
            ChangeMode::Normal => {}
        },
        TokenKind::EndnoteRef(id) => match mode {
            ChangeMode::Delete => ctx.endnote_pairs.push((Some(id.clone()), None)),
            ChangeMode::MoveFrom => {
                ctx.move_from_endnote_ids.insert(id.clone());
                ctx.endnote_pairs.push((Some(id.clone()), None));
            }
            ChangeMode::Insert | ChangeMode::MoveTo => {
                ctx.endnote_pairs.push((None, Some(id.clone())));
            }
            ChangeMode::Normal => {}
        },
        _ => {}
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
        record_note_ref(ctx, tok, mode);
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
        let mut links = tok.link_stack.clone();
        if is_orig {
            for l in &mut links {
                l.r_id = ctx.ensure_orig_link_rid(l, None);
            }
        }
        b.push_token(tok, mode, rpr, Some(&links), None, ids);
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

    let mut orig_parsed = tokenize_paragraph(
        orig_p,
        ctx.orig_styles,
        orig_para_style,
        &orig_resolver,
        ctx.orig_media_hashes,
    );
    // Keep original and modified link/SDT instance_ids in disjoint namespaces so an unanchored
    // deleted original wrapper can never accidentally merge into a surviving modified wrapper.
    const ORIG_INSTANCE_BIT: usize = 1usize << (usize::BITS - 1);
    for tok in &mut orig_parsed.tokens {
        for l in &mut tok.link_stack {
            l.instance_id |= ORIG_INSTANCE_BIT;
        }
        for s in &mut tok.sdt_stack {
            s.instance_id |= ORIG_INSTANCE_BIT;
        }
    }
    let mod_parsed = tokenize_paragraph(
        mod_p,
        ctx.mod_styles,
        mod_para_style,
        &mod_resolver,
        ctx.mod_media_hashes,
    );

    let orig_keys: Vec<&str> = orig_parsed.tokens.iter().map(|t| t.key.as_str()).collect();
    let mod_keys: Vec<&str> = mod_parsed.tokens.iter().map(|t| t.key.as_str()).collect();

    let mut ops = smooth_anti_confetti(
        &orig_parsed.tokens,
        &mod_parsed.tokens,
        capture_diff_slices(Algorithm::Myers, &orig_keys, &mod_keys),
    );
    ops = expand_partial_word_edits(&orig_parsed.tokens, &mod_parsed.tokens, ops);
    ops = split_link_mismatched_equals(&orig_parsed.tokens, &mod_parsed.tokens, ops);
    ops = coalesce_link_runs(&orig_parsed.tokens, &mod_parsed.tokens, ops);

    // Pre-compute neighboring surviving mod link/sdt hints for each op so edits inside a
    // hyperlink or form field stay inside the single surviving wrapper.
    let mut preferred_mod_link: Vec<Option<Vec<LinkCtx>>> = vec![None; ops.len()];
    let mut preferred_mod_sdt: Vec<Option<Vec<SdtCtx>>> = vec![None; ops.len()];
    for (idx, op) in ops.iter().enumerate() {
        let Some((oi, ol, _, _)) = op_orig_range(op) else {
            continue;
        };
        if ol == 0 {
            continue;
        }
        let first_ot = &orig_parsed.tokens[oi];
        let last_ot = &orig_parsed.tokens[oi + ol - 1];
        let link_id = first_ot.link_identity();
        let same_link_inst = |a: &Token, b: &Token| -> bool {
            a.link_stack.len() == b.link_stack.len()
                && a.link_stack.iter().zip(b.link_stack.iter()).all(|(x, y)| {
                    x.instance_id == y.instance_id && x.identity_key() == y.identity_key()
                })
        };
        let same_sdt_inst = |a: &Token, b: &Token| -> bool {
            a.sdt_stack.len() == b.sdt_stack.len()
                && a.sdt_stack.iter().zip(b.sdt_stack.iter()).all(|(x, y)| {
                    x.instance_id == y.instance_id
                        && x.link_depth == y.link_depth
                        && x.identity == y.identity
                })
        };
        if !link_id.is_empty() && same_link_inst(first_ot, last_ot) {
            let mut found = None;
            if idx > 0 {
                if let DiffOp::Equal {
                    old_index,
                    new_index,
                    len,
                } = ops[idx - 1]
                {
                    if len > 0 {
                        let ot_prev = &orig_parsed.tokens[old_index + len - 1];
                        let mt = &mod_parsed.tokens[new_index + len - 1];
                        if same_link_inst(ot_prev, first_ot) && mt.link_identity() == link_id {
                            found = Some(mt.link_stack.clone());
                        }
                    }
                }
            }
            if found.is_none() && idx + 1 < ops.len() {
                if let DiffOp::Equal {
                    old_index,
                    new_index,
                    len,
                } = ops[idx + 1]
                {
                    if len > 0 {
                        let ot_next = &orig_parsed.tokens[old_index];
                        let mt = &mod_parsed.tokens[new_index];
                        if same_link_inst(ot_next, last_ot) && mt.link_identity() == link_id {
                            found = Some(mt.link_stack.clone());
                        }
                    }
                }
            }
            preferred_mod_link[idx] = found;
        }
        if !first_ot.sdt_stack.is_empty() && same_sdt_inst(first_ot, last_ot) {
            let mut found_sdt = None;
            let orig_ids: Vec<&str> = first_ot
                .sdt_stack
                .iter()
                .map(|s| s.identity.as_str())
                .collect();
            if idx > 0 {
                if let DiffOp::Equal {
                    old_index,
                    new_index,
                    len,
                } = ops[idx - 1]
                {
                    if len > 0 {
                        let ot_prev = &orig_parsed.tokens[old_index + len - 1];
                        let mt = &mod_parsed.tokens[new_index + len - 1];
                        let mod_ids: Vec<&str> =
                            mt.sdt_stack.iter().map(|s| s.identity.as_str()).collect();
                        if same_sdt_inst(ot_prev, first_ot)
                            && mod_ids == orig_ids
                            && orig_ids.iter().all(|s| !s.is_empty())
                        {
                            found_sdt = Some(mt.sdt_stack.clone());
                        }
                    }
                }
            }
            if found_sdt.is_none() && idx + 1 < ops.len() {
                if let DiffOp::Equal {
                    old_index,
                    new_index,
                    len,
                } = ops[idx + 1]
                {
                    if len > 0 {
                        let ot_next = &orig_parsed.tokens[old_index];
                        let mt = &mod_parsed.tokens[new_index];
                        let mod_ids: Vec<&str> =
                            mt.sdt_stack.iter().map(|s| s.identity.as_str()).collect();
                        if same_sdt_inst(ot_next, last_ot)
                            && mod_ids == orig_ids
                            && orig_ids.iter().all(|s| !s.is_empty())
                        {
                            found_sdt = Some(mt.sdt_stack.clone());
                        }
                    }
                }
            }
            preferred_mod_sdt[idx] = found_sdt;
        }
    }

    let mut b = ParagraphBuilder::new();
    for (op_idx, op) in ops.into_iter().enumerate() {
        let pref_links = preferred_mod_link[op_idx].as_deref();
        let pref_sdt = preferred_mod_sdt[op_idx].as_deref();
        match op {
            DiffOp::Equal {
                old_index,
                new_index,
                len,
            } => {
                for off in 0..len {
                    let ot0 = &orig_parsed.tokens[old_index + off];
                    let mt0 = &mod_parsed.tokens[new_index + off];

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
                    let rpr = if !mt0.is_whitespace()
                        && !ot0.eff_fmt.visible_eq(&mt0.eff_fmt, &mt0.display_text())
                    {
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

                    b.push_token(mt0, ChangeMode::Normal, rpr, None, None, ids);
                }
            }
            DiffOp::Delete {
                old_index,
                old_len,
                ..
            } => {
                for tok in &orig_parsed.tokens[old_index..old_index + old_len] {
                    record_note_ref(ctx, tok, ChangeMode::Delete);
                    let del_rpr = materialize_format_overrides(
                        &ids.prefix,
                        tok.rpr.as_ref(),
                        tok.fmt_bits,
                        ctx.mod_styles,
                        mod_para_style,
                    );
                    let mut olinks = tok.link_stack.clone();
                    for (depth, l) in olinks.iter_mut().enumerate() {
                        let pref = pref_links
                            .and_then(|pls| pls.get(depth))
                            .filter(|pl| pl.identity_key() == l.identity_key());
                        l.r_id = ctx.ensure_orig_link_rid(l, pref.and_then(|pl| pl.r_id.as_deref()));
                        if let Some(pl) = pref {
                            l.instance_id = pl.instance_id;
                        }
                    }
                    b.push_token(tok, ChangeMode::Delete, del_rpr, Some(&olinks), pref_sdt, ids);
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
                    record_note_ref(ctx, tok, ChangeMode::Insert);
                    b.push_token(tok, ChangeMode::Insert, tok.rpr.clone(), None, None, ids);
                }
            }
            DiffOp::Replace {
                old_index,
                old_len,
                new_index,
                new_len,
            } => {
                let old_slice = &orig_parsed.tokens[old_index..old_index + old_len];
                let new_slice = &mod_parsed.tokens[new_index..new_index + new_len];
                // Check for aligned text-box pairs inside this replace hunk -> diff INSIDE w:txbxContent!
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
                            link_stack: new_slice[0].link_stack.clone(),
                            sdt_stack: new_slice[0].sdt_stack.clone(),
                            leading_markers: Vec::new(),
                            trailing_markers: Vec::new(),
                        };
                        b.push_token(
                            &merged_tok,
                            ChangeMode::Normal,
                            new_slice[0].rpr.clone(),
                            None,
                            None,
                            ids,
                        );
                        continue;
                    }
                }

                // Same concatenated plain text across different run splits (e.g. `10`+`sup(6)` vs `106`):
                // emit matching pieces with real `<w:rPrChange>` instead of del/ins.
                if try_emit_same_text_replace(old_slice, new_slice, &mut b, ids) {
                    continue;
                }

                // Pair matching footnotes/endnotes in a pure link-change Replace so their bodies stay paired.
                if old_len == new_len
                    && old_slice
                        .iter()
                        .zip(new_slice.iter())
                        .all(|(o, m)| o.key == m.key)
                {
                    for (ot, mt) in old_slice.iter().zip(new_slice.iter()) {
                        if let (TokenKind::FootnoteRef(oid), TokenKind::FootnoteRef(mid)) =
                            (&ot.kind, &mt.kind)
                        {
                            ctx.footnote_pairs.push((Some(oid.clone()), Some(mid.clone())));
                        } else if let (TokenKind::EndnoteRef(oid), TokenKind::EndnoteRef(mid)) =
                            (&ot.kind, &mt.kind)
                        {
                            ctx.endnote_pairs.push((Some(oid.clone()), Some(mid.clone())));
                        }
                    }
                } else {
                    for tok in old_slice {
                        record_note_ref(ctx, tok, ChangeMode::Delete);
                    }
                    for tok in new_slice {
                        record_note_ref(ctx, tok, ChangeMode::Insert);
                    }
                }

                // Check if old_slice and new_slice each belong to a single hyperlink instance (in-place link edit).
                let uniform_old_links = !old_slice.is_empty()
                    && !old_slice[0].link_stack.is_empty()
                    && old_slice.iter().all(|t| {
                        t.link_stack.len() == old_slice[0].link_stack.len()
                            && t.link_stack
                                .iter()
                                .zip(old_slice[0].link_stack.iter())
                                .all(|(a, b)| {
                                    a.instance_id == b.instance_id
                                        && a.identity_key() == b.identity_key()
                                })
                    });
                let in_replace_mod_links = if uniform_old_links
                    && !new_slice.is_empty()
                    && !new_slice[0].link_stack.is_empty()
                    && new_slice.iter().all(|t| {
                        t.link_stack.len() == new_slice[0].link_stack.len()
                            && t.link_stack
                                .iter()
                                .zip(new_slice[0].link_stack.iter())
                                .all(|(a, b)| {
                                    a.instance_id == b.instance_id
                                        && a.identity_key() == b.identity_key()
                                })
                    })
                {
                    Some(new_slice[0].link_stack.as_slice())
                } else {
                    None
                };

                // Check if old_slice and new_slice each belong to a single matching SDT stack (in-place form-field edit).
                let uniform_old_sdts = !old_slice.is_empty()
                    && !old_slice[0].sdt_stack.is_empty()
                    && old_slice.iter().all(|t| {
                        t.sdt_stack.len() == old_slice[0].sdt_stack.len()
                            && t.sdt_stack
                                .iter()
                                .zip(old_slice[0].sdt_stack.iter())
                                .all(|(a, b)| {
                                    a.instance_id == b.instance_id
                                        && a.link_depth == b.link_depth
                                        && a.identity == b.identity
                                })
                    });
                let uniform_new_sdts = !new_slice.is_empty()
                    && !new_slice[0].sdt_stack.is_empty()
                    && new_slice.iter().all(|t| {
                        t.sdt_stack.len() == new_slice[0].sdt_stack.len()
                            && t.sdt_stack
                                .iter()
                                .zip(new_slice[0].sdt_stack.iter())
                                .all(|(a, b)| {
                                    a.instance_id == b.instance_id
                                        && a.link_depth == b.link_depth
                                        && a.identity == b.identity
                                })
                    });
                let in_replace_mod_sdts = if uniform_old_sdts
                    && uniform_new_sdts
                    && old_slice[0].sdt_stack.len() == new_slice[0].sdt_stack.len()
                    && old_slice[0]
                        .sdt_stack
                        .iter()
                        .zip(new_slice[0].sdt_stack.iter())
                        .all(|(o, m)| o.link_depth == m.link_depth && o.identity == m.identity)
                {
                    Some(new_slice[0].sdt_stack.as_slice())
                } else {
                    None
                };

                // Preserve modified's markers before the changed span (only for link-only replacements).
                let keep_markers_already = old_len == new_len
                    && old_slice.iter().zip(new_slice.iter()).all(|(o, m)| o.key == m.key);
                if keep_markers_already {
                    for tok in new_slice {
                        for m in &tok.leading_markers {
                            b.push_raw_marker(m.clone(), ids);
                        }
                    }
                }

                for tok in old_slice {
                    let del_rpr = materialize_format_overrides(
                        &ids.prefix,
                        tok.rpr.as_ref(),
                        tok.fmt_bits,
                        ctx.mod_styles,
                        mod_para_style,
                    );
                    let mut olinks = tok.link_stack.clone();
                    for (depth, l) in olinks.iter_mut().enumerate() {
                        let pref = pref_links
                            .and_then(|pls| pls.get(depth))
                            .filter(|pl| pl.identity_key() == l.identity_key());
                        let in_rep = in_replace_mod_links
                            .and_then(|mls| mls.get(depth))
                            .filter(|ml| ml.identity_key() == l.identity_key());
                        let anchor_link = pref.or(in_rep);
                        l.r_id = ctx.ensure_orig_link_rid(
                            l,
                            anchor_link.and_then(|pl| pl.r_id.as_deref()),
                        );
                        if let Some(pl) = anchor_link {
                            l.instance_id = pl.instance_id;
                        }
                    }
                    b.push_token(
                        tok,
                        ChangeMode::Delete,
                        del_rpr,
                        Some(&olinks),
                        pref_sdt.or(in_replace_mod_sdts),
                        ids,
                    );
                }
                for tok in new_slice {
                    if !keep_markers_already {
                        for m in &tok.leading_markers {
                            b.push_raw_marker(m.clone(), ids);
                        }
                    }
                    b.push_token(tok, ChangeMode::Insert, tok.rpr.clone(), None, None, ids);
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
                    record_note_ref(ctx, ot, ChangeMode::MoveFrom);
                    let rpr = materialize_format_overrides(
                        &ids.prefix,
                        ot.rpr.as_ref(),
                        ot.fmt_bits,
                        ctx.mod_styles,
                        mod_para_style,
                    );
                    let mut olinks = ot.link_stack.clone();
                    for l in &mut olinks {
                        l.r_id = ctx.ensure_orig_link_rid(l, None);
                    }
                    b.push_token(ot, ChangeMode::MoveFrom, rpr, Some(&olinks), None, ids);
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
                    record_note_ref(ctx, ot, ChangeMode::Delete);
                    let rpr = materialize_format_overrides(
                        &ids.prefix,
                        ot.rpr.as_ref(),
                        ot.fmt_bits,
                        ctx.mod_styles,
                        mod_para_style,
                    );
                    let mut olinks = ot.link_stack.clone();
                    for l in &mut olinks {
                        l.r_id = ctx.ensure_orig_link_rid(l, None);
                    }
                    b.push_token(ot, ChangeMode::Delete, rpr, Some(&olinks), None, ids);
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
                    b.push_token(mt, ChangeMode::MoveTo, mt.rpr.clone(), None, None, ids);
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
                    record_note_ref(ctx, mt, ChangeMode::Insert);
                    b.push_token(mt, ChangeMode::Insert, mt.rpr.clone(), None, None, ids);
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

fn op_orig_range(op: &DiffOp) -> Option<(usize, usize, usize, usize)> {
    match *op {
        DiffOp::Equal { .. } => None,
        DiffOp::Delete {
            old_index,
            old_len,
            new_index,
        } => Some((old_index, old_len, new_index, 0)),
        DiffOp::Insert {
            old_index,
            new_index,
            new_len,
        } => Some((old_index, 0, new_index, new_len)),
        DiffOp::Replace {
            old_index,
            old_len,
            new_index,
            new_len,
        } => Some((old_index, old_len, new_index, new_len)),
    }
}

fn is_word_join_boundary(left: &Token, right: &Token) -> bool {
    if left.link_identity() != right.link_identity() {
        return false;
    }
    let (TokenKind::Text(ls), TokenKind::Text(rs)) = (&left.kind, &right.kind) else {
        return false;
    };
    let Some(lc) = ls.chars().last() else {
        return false;
    };
    let Some(rc) = rs.chars().next() else {
        return false;
    };
    if lc.is_whitespace() || rc.is_whitespace() {
        return false;
    }
    let is_word_or_num = |c: char| c.is_alphanumeric() || matches!(c, '_' | '$' | '£' | '€' | '¥' | '₹');
    if is_word_or_num(lc) && is_word_or_num(rc) {
        return true;
    }
    // Keep apostrophe suffixes (e.g. Guarantor + 's) and trailing percent sign attached to a number.
    if (matches!(lc, '\'' | '\u{2019}') && rc.is_alphabetic())
        || (lc.is_alphabetic() && matches!(rc, '\'' | '\u{2019}'))
    {
        return true;
    }
    if lc.is_ascii_digit() && rc == '%' {
        return true;
    }
    false
}

/// Expand partial-word / partial-figure edits (e.g. `202` + `<b>5</b>` -> `202` + `<b>6</b>`)
/// into the abutting `Equal` fragments so the whole word or figure is marked cleanly
/// while preserving each run's exact original formatting.
fn expand_partial_word_edits(orig: &[Token], modi: &[Token], ops: Vec<DiffOp>) -> Vec<DiffOp> {
    let mut out = ops;
    let mut changed = true;
    while changed {
        changed = false;
        let mut i = 0usize;
        while i < out.len() {
            let Some((mut oi, mut ol, mut ni, mut nl)) = op_orig_range(&out[i]) else {
                i += 1;
                continue;
            };
            // Expand left into an abutting, strictly contiguous Equal op.
            if i > 0 {
                if let DiffOp::Equal {
                    old_index: eq_oi,
                    new_index: eq_ni,
                    len: eq_len,
                } = out[i - 1]
                {
                    if eq_len > 0 && oi == eq_oi + eq_len && ni == eq_ni + eq_len {
                        let eq_o_last = &orig[eq_oi + eq_len - 1];
                        let eq_m_last = &modi[eq_ni + eq_len - 1];
                        let joins_old = ol > 0 && is_word_join_boundary(eq_o_last, &orig[oi]);
                        let joins_new = nl > 0 && is_word_join_boundary(eq_m_last, &modi[ni]);
                        if joins_old || joins_new {
                            let new_eq_len = eq_len - 1;
                            oi -= 1;
                            ol += 1;
                            ni -= 1;
                            nl += 1;
                            out[i] = DiffOp::Replace {
                                old_index: oi,
                                old_len: ol,
                                new_index: ni,
                                new_len: nl,
                            };
                            if new_eq_len == 0 {
                                out.remove(i - 1);
                                i -= 1;
                            } else {
                                out[i - 1] = DiffOp::Equal {
                                    old_index: eq_oi,
                                    new_index: eq_ni,
                                    len: new_eq_len,
                                };
                            }
                            changed = true;
                            continue;
                        }
                    }
                }
            }
            // Expand right into an abutting, strictly contiguous Equal op.
            if i + 1 < out.len() {
                if let DiffOp::Equal {
                    old_index: eq_oi,
                    new_index: eq_ni,
                    len: eq_len,
                } = out[i + 1]
                {
                    if eq_len > 0 && oi + ol == eq_oi && ni + nl == eq_ni {
                        let eq_o_first = &orig[eq_oi];
                        let eq_m_first = &modi[eq_ni];
                        let joins_old = ol > 0 && is_word_join_boundary(&orig[oi + ol - 1], eq_o_first);
                        let joins_new = nl > 0 && is_word_join_boundary(&modi[ni + nl - 1], eq_m_first);
                        if joins_old || joins_new {
                            ol += 1;
                            nl += 1;
                            out[i] = DiffOp::Replace {
                                old_index: oi,
                                old_len: ol,
                                new_index: ni,
                                new_len: nl,
                            };
                            if eq_len == 1 {
                                out.remove(i + 1);
                            } else {
                                out[i + 1] = DiffOp::Equal {
                                    old_index: eq_oi + 1,
                                    new_index: eq_ni + 1,
                                    len: eq_len - 1,
                                };
                            }
                            changed = true;
                            continue;
                        }
                    }
                }
            }
            i += 1;
        }
    }
    // Coalesce any adjacent non-Equal ops only when strictly contiguous in both streams.
    let mut merged: Vec<DiffOp> = Vec::with_capacity(out.len());
    for op in out {
        if let (Some(prev), Some((oi2, ol2, ni2, nl2))) = (merged.last().copied(), op_orig_range(&op)) {
            if let Some((oi1, ol1, ni1, nl1)) = op_orig_range(&prev) {
                if oi1 + ol1 == oi2 && ni1 + nl1 == ni2 {
                    *merged.last_mut().unwrap() = DiffOp::Replace {
                        old_index: oi1,
                        old_len: ol1 + ol2,
                        new_index: ni1,
                        new_len: nl1 + nl2,
                    };
                    continue;
                }
            }
        }
        merged.push(op);
    }
    merged
}

/// Split `DiffOp::Equal` runs wherever the underlying hyperlink destination changed so
/// subsequent link-run coalescing keeps each hyperlink intact across Accept All / Reject All.
fn split_link_mismatched_equals(orig: &[Token], modi: &[Token], ops: Vec<DiffOp>) -> Vec<DiffOp> {
    let mut out = Vec::with_capacity(ops.len());
    for op in ops {
        let DiffOp::Equal {
            old_index,
            new_index,
            len,
        } = op
        else {
            out.push(op);
            continue;
        };
        let mut off = 0usize;
        while off < len {
            let mismatch = orig[old_index + off].link_identity()
                != modi[new_index + off].link_identity();
            let start = off;
            while off < len
                && (orig[old_index + off].link_identity()
                    != modi[new_index + off].link_identity())
                    == mismatch
            {
                off += 1;
            }
            if mismatch {
                out.push(DiffOp::Replace {
                    old_index: old_index + start,
                    old_len: off - start,
                    new_index: new_index + start,
                    new_len: off - start,
                });
            } else {
                out.push(DiffOp::Equal {
                    old_index: old_index + start,
                    new_index: new_index + start,
                    len: off - start,
                });
            }
        }
    }
    out
}

fn is_single_textbox_replace(orig: &[Token], modi: &[Token], op: &DiffOp) -> bool {
    matches!(
        op,
        DiffOp::Replace {
            old_index,
            old_len: 1,
            new_index,
            new_len: 1,
        } if matches!(orig[*old_index].kind, TokenKind::Atomic { has_textbox: true, .. })
            && matches!(modi[*new_index].kind, TokenKind::Atomic { has_textbox: true, .. })
    )
}

/// Coalesce adjacent non-Equal ops continuing the same `orig` or `mod` hyperlink instance
/// (including across an intervening pure Delete/Insert of non-linked text) so Accept All
/// and Reject All each see ONE intact hyperlink instead of split fragments.
fn coalesce_link_runs(orig: &[Token], modi: &[Token], ops: Vec<DiffOp>) -> Vec<DiffOp> {
    let mut out: Vec<DiffOp> = Vec::with_capacity(ops.len());
    let mut i = 0usize;
    while i < ops.len() {
        let op = ops[i];
        // First check 3-op bridge: [A, pure-Del, C] sharing mod link, or [A, pure-Ins, C] sharing orig link.
        if let Some(prev) = out.last().copied() {
            if i + 1 < ops.len()
                && !is_single_textbox_replace(orig, modi, &prev)
                && !is_single_textbox_replace(orig, modi, &op)
                && !is_single_textbox_replace(orig, modi, &ops[i + 1])
            {
                if let (
                    Some((oi1, ol1, ni1, nl1)),
                    Some((oi2, ol2, ni2, nl2)),
                    Some((oi3, ol3, ni3, nl3)),
                ) = (op_orig_range(&prev), op_orig_range(&op), op_orig_range(&ops[i + 1]))
                {
                    let bridge_mod = oi1 + ol1 == oi2
                        && oi2 + ol2 == oi3
                        && ni1 + nl1 == ni2
                        && ni2 + nl2 == ni3
                        && nl2 == 0
                        && nl1 > 0
                        && nl3 > 0
                        && modi[ni1 + nl1 - 1]
                            .link_stack
                            .first()
                            .zip(modi[ni3].link_stack.first())
                            .is_some_and(|(a, b)| a.instance_id == b.instance_id);
                    let bridge_orig = oi1 + ol1 == oi2
                        && oi2 + ol2 == oi3
                        && ni1 + nl1 == ni2
                        && ni2 + nl2 == ni3
                        && ol2 == 0
                        && ol1 > 0
                        && ol3 > 0
                        && orig[oi1 + ol1 - 1]
                            .link_stack
                            .first()
                            .zip(orig[oi3].link_stack.first())
                            .is_some_and(|(a, b)| a.instance_id == b.instance_id);
                    if bridge_mod || bridge_orig {
                        *out.last_mut().unwrap() = DiffOp::Replace {
                            old_index: oi1,
                            old_len: ol1 + ol2 + ol3,
                            new_index: ni1,
                            new_len: nl1 + nl2 + nl3,
                        };
                        i += 2;
                        continue;
                    }
                }
            }
            if !is_single_textbox_replace(orig, modi, &prev)
                && !is_single_textbox_replace(orig, modi, &op)
            {
                if let (Some((oi1, ol1, ni1, nl1)), Some((oi2, ol2, ni2, nl2))) =
                    (op_orig_range(&prev), op_orig_range(&op))
                {
                    let same_orig_link = ol1 > 0
                        && ol2 > 0
                        && oi1 + ol1 == oi2
                        && ni1 + nl1 == ni2
                        && orig[oi1 + ol1 - 1]
                            .link_stack
                            .first()
                            .zip(orig[oi2].link_stack.first())
                            .is_some_and(|(a, b)| a.instance_id == b.instance_id);
                    let same_mod_link = nl1 > 0
                        && nl2 > 0
                        && oi1 + ol1 == oi2
                        && ni1 + nl1 == ni2
                        && modi[ni1 + nl1 - 1]
                            .link_stack
                            .first()
                            .zip(modi[ni2].link_stack.first())
                            .is_some_and(|(a, b)| a.instance_id == b.instance_id);
                    if same_orig_link || same_mod_link {
                        *out.last_mut().unwrap() = DiffOp::Replace {
                            old_index: oi1,
                            old_len: ol1 + ol2,
                            new_index: ni1,
                            new_len: nl1 + nl2,
                        };
                        i += 1;
                        continue;
                    }
                }
            }
        }
        out.push(op);
        i += 1;
    }
    out
}

/// When a `Replace` has identical concatenated plain text on both sides (e.g. `10` + `<sup>6</sup>`
/// vs coalesced `106`), split both sides at the union of their run boundaries and emit matching
/// pieces as Normal runs with `<w:rPrChange>` where visible formatting differs.
fn try_emit_same_text_replace(
    old_slice: &[Token],
    new_slice: &[Token],
    b: &mut ParagraphBuilder,
    ids: &mut IdGen,
) -> bool {
    if old_slice.is_empty() || new_slice.is_empty() {
        return false;
    }
    let link_id = old_slice[0].link_identity();
    if old_slice.iter().any(|t| !matches!(t.kind, TokenKind::Text(_)) || t.link_identity() != link_id)
        || new_slice.iter().any(|t| !matches!(t.kind, TokenKind::Text(_)) || t.link_identity() != link_id)
    {
        return false;
    }
    if old_slice.iter().any(|t| !t.sdt_stack.is_empty()) || new_slice.iter().any(|t| !t.sdt_stack.is_empty()) {
        return false;
    }
    let mut old_text = String::new();
    let mut old_bounds = Vec::new();
    for (ti, t) in old_slice.iter().enumerate() {
        if let TokenKind::Text(ref s) = t.kind {
            let start = old_text.len();
            old_text.push_str(s);
            old_bounds.push((start, old_text.len(), ti));
        }
    }
    let mut new_text = String::new();
    let mut new_bounds = Vec::new();
    for (ti, t) in new_slice.iter().enumerate() {
        if let TokenKind::Text(ref s) = t.kind {
            let start = new_text.len();
            new_text.push_str(s);
            new_bounds.push((start, new_text.len(), ti));
        }
    }
    if old_text != new_text || old_text.is_empty() {
        return false;
    }

    let mut splits: BTreeSet<usize> = BTreeSet::new();
    splits.insert(0);
    splits.insert(old_text.len());
    for &(s, e, _) in &old_bounds {
        splits.insert(s);
        splits.insert(e);
    }
    for &(s, e, _) in &new_bounds {
        splits.insert(s);
        splits.insert(e);
    }
    let pts: Vec<usize> = splits.into_iter().collect();
    for w in pts.windows(2) {
        let (s, e) = (w[0], w[1]);
        if s >= e {
            continue;
        }
        let seg = &old_text[s..e];
        let Some(&(_, _, oi)) = old_bounds.iter().find(|&&(os, oe, _)| os <= s && e <= oe) else {
            return false;
        };
        let Some(&(_, _, ni)) = new_bounds.iter().find(|&&(ns, ne, _)| ns <= s && e <= ne) else {
            return false;
        };
        let ot = &old_slice[oi];
        let mt = &new_slice[ni];
        for m in &mt.leading_markers {
            if new_bounds[ni].0 == s {
                b.push_raw_marker(m.clone(), ids);
            }
        }
        let rpr = if !seg.chars().all(char::is_whitespace)
            && !ot.eff_fmt.visible_eq(&mt.eff_fmt, seg)
        {
            let mut new_rpr = mt
                .rpr
                .clone()
                .unwrap_or_else(|| XmlElement::w(&ids.prefix, "rPr"));
            let mut rpr_change = ids.make_wrapper("rPrChange", AUTHOR_FORMATTING);
            let old_snap = build_old_rpr_snapshot(
                &ids.prefix,
                ot.rpr.as_ref(),
                &ot.eff_fmt,
                &mt.eff_fmt,
            );
            rpr_change.children.push(XmlNode::Element(old_snap));
            insert_rpr_child(&mut new_rpr, rpr_change);
            crate::xml_tree::canonicalize_rpr(&mut new_rpr, false);
            Some(new_rpr)
        } else {
            mt.rpr.clone()
        };
        let mut piece_tok = mt.clone();
        piece_tok.key = seg.to_string();
        piece_tok.kind = TokenKind::Text(seg.to_string());
        b.push_token(&piece_tok, ChangeMode::Normal, rpr, None, None, ids);
    }
    true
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
