use quick_xml::events::Event;
use quick_xml::Reader;
use std::collections::HashMap;

pub const W_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub const W_STRICT_NS: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
pub const R_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub const R_STRICT_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
pub const XML_NS: &str = "http://www.w3.org/XML/1998/namespace";
pub const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
pub const MATH_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";
pub const DRAWING_MAIN_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
pub const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
pub const CONTENT_TYPES_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";

#[inline]
pub fn is_word_ns(ns: Option<&str>) -> bool {
    matches!(ns, Some(W_NS) | Some(W_STRICT_NS))
}

#[inline]
pub fn is_rels_ns(ns: Option<&str>) -> bool {
    matches!(ns, Some(R_NS) | Some(R_STRICT_NS))
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XmlDoc {
    pub decl: Option<String>,
    pub prologue: Vec<XmlNode>,
    pub root: XmlElement,
    pub epilogue: Vec<XmlNode>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum XmlNode {
    Element(XmlElement),
    Text(String),
    CData(String),
    Comment(String),
    PI(String),
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XmlElement {
    pub tag: String,
    pub attrs: Vec<(String, String)>,
    pub children: Vec<XmlNode>,
}

impl XmlDoc {
    pub fn parse(xml: &str) -> Result<Self, String> {
        let xml = xml.strip_prefix('\u{feff}').unwrap_or(xml);
        let mut reader = Reader::from_str(xml);
        reader.config_mut().trim_text(false);
        reader.config_mut().expand_empty_elements = false;

        let mut decl = None;
        let mut prologue = Vec::new();
        let mut epilogue = Vec::new();
        let mut stack: Vec<XmlElement> = Vec::new();
        let mut root: Option<XmlElement> = None;

        loop {
            match reader.read_event() {
                Ok(Event::Decl(e)) => {
                    let s = std::str::from_utf8(e.as_ref()).map_err(|err| err.to_string())?;
                    decl = Some(format!("<?{s}?>"));
                }
                Ok(Event::Start(e)) => stack.push(start_to_element(&e)?),
                Ok(Event::Empty(e)) => {
                    push_node(&mut stack, &mut root, XmlNode::Element(start_to_element(&e)?))?;
                }
                Ok(Event::End(e)) => {
                    let qname = e.name();
                    let end_name = std::str::from_utf8(qname.as_ref()).map_err(|err| err.to_string())?;
                    let elem = stack
                        .pop()
                        .ok_or_else(|| format!("unexpected </{end_name}>"))?;
                    if elem.tag != end_name {
                        return Err(format!("expected </{}>, got </{end_name}>", elem.tag));
                    }
                    push_node(&mut stack, &mut root, XmlNode::Element(elem))?;
                }
                Ok(Event::Text(e)) => {
                    let txt = e.unescape().map_err(|err| err.to_string())?.into_owned();
                    if let Some(top) = stack.last_mut() {
                        top.children.push(XmlNode::Text(txt));
                    }
                }
                Ok(Event::CData(e)) => {
                    let txt = std::str::from_utf8(e.as_ref()).map_err(|err| err.to_string())?.to_string();
                    if let Some(top) = stack.last_mut() {
                        top.children.push(XmlNode::CData(txt));
                    }
                }
                Ok(Event::Comment(e)) => {
                    let txt = std::str::from_utf8(e.as_ref()).map_err(|err| err.to_string())?.to_string();
                    let node = XmlNode::Comment(txt);
                    if let Some(top) = stack.last_mut() {
                        top.children.push(node);
                    } else if root.is_none() {
                        prologue.push(node);
                    } else {
                        epilogue.push(node);
                    }
                }
                Ok(Event::PI(e)) => {
                    let txt = std::str::from_utf8(e.as_ref()).map_err(|err| err.to_string())?.to_string();
                    let node = XmlNode::PI(txt);
                    if let Some(top) = stack.last_mut() {
                        top.children.push(node);
                    } else if root.is_none() {
                        prologue.push(node);
                    } else {
                        epilogue.push(node);
                    }
                }
                Ok(Event::DocType(_)) => {}
                Ok(Event::Eof) => break,
                Err(err) => return Err(format!("xml parse error: {err}")),
            }
        }

        if let Some(open) = stack.pop() {
            return Err(format!("unclosed <{}>", open.tag));
        }
        let root = root.ok_or_else(|| "empty xml document".to_string())?;
        Ok(Self {
            decl,
            prologue,
            root,
            epilogue,
        })
    }

    pub fn parse_bytes(bytes: &[u8]) -> Result<Self, String> {
        let s = std::str::from_utf8(bytes).map_err(|e| format!("invalid utf-8: {e}"))?;
        Self::parse(s)
    }

    pub fn serialize(&self) -> String {
        let mut out = String::with_capacity(1024);
        if let Some(d) = &self.decl {
            out.push_str(d);
        }
        for n in &self.prologue {
            write_node(n, &mut out);
        }
        write_element(&self.root, &mut out);
        for n in &self.epilogue {
            write_node(n, &mut out);
        }
        out
    }

    pub fn to_bytes(&self) -> Vec<u8> {
        self.serialize().into_bytes()
    }

    pub fn word_prefix(&self) -> Option<String> {
        for (k, v) in &self.root.attrs {
            if is_word_ns(Some(v.as_str())) {
                if k == "xmlns" {
                    return Some(String::new());
                }
                if let Some(p) = k.strip_prefix("xmlns:") {
                    return Some(p.to_string());
                }
            }
        }
        None
    }

    pub fn ensure_xmlns(&mut self, prefix: &str, uri: &str) {
        let key = if prefix.is_empty() {
            "xmlns".to_string()
        } else {
            format!("xmlns:{prefix}")
        };
        if !self.root.attrs.iter().any(|(k, _)| k == &key) {
            self.root.attrs.push((key, uri.to_string()));
        }
    }

    pub fn normalize_xml_space(&mut self) -> bool {
        let mut changed = false;
        let scopes = NsScope::new();
        normalize_space_rec(&mut self.root, false, &scopes, &mut changed);
        changed
    }
}

fn push_node(stack: &mut [XmlElement], root: &mut Option<XmlElement>, node: XmlNode) -> Result<(), String> {
    if let Some(top) = stack.last_mut() {
        top.children.push(node);
        Ok(())
    } else if root.is_none() {
        match node {
            XmlNode::Element(el) => {
                *root = Some(el);
                Ok(())
            }
            _ => Err("non-element root node".to_string()),
        }
    } else {
        Err("multiple root elements".to_string())
    }
}

fn start_to_element(e: &quick_xml::events::BytesStart<'_>) -> Result<XmlElement, String> {
    let tag = std::str::from_utf8(e.name().as_ref()).map_err(|err| err.to_string())?.to_string();
    let mut attrs: Vec<(String, String)> = Vec::new();
    for a in e.attributes().with_checks(false) {
        let a = a.map_err(|err| err.to_string())?;
        let key = std::str::from_utf8(a.key.as_ref()).map_err(|err| err.to_string())?.to_string();
        let val = a.unescape_value().map_err(|err| err.to_string())?.into_owned();
        if let Some(existing) = attrs.iter_mut().find(|(k, _)| k == &key) {
            existing.1 = val;
        } else {
            attrs.push((key, val));
        }
    }
    Ok(XmlElement {
        tag,
        attrs,
        children: Vec::new(),
    })
}

fn write_node(node: &XmlNode, out: &mut String) {
    match node {
        XmlNode::Element(el) => write_element(el, out),
        XmlNode::Text(t) => escape_text(t, out),
        XmlNode::CData(c) => {
            out.push_str("<![CDATA[");
            out.push_str(c);
            out.push_str("]]>");
        }
        XmlNode::Comment(c) => {
            out.push_str("<!--");
            out.push_str(c);
            out.push_str("-->");
        }
        XmlNode::PI(p) => {
            out.push_str("<?");
            out.push_str(p);
            out.push_str("?>");
        }
    }
}

fn write_element(el: &XmlElement, out: &mut String) {
    out.push('<');
    out.push_str(&el.tag);
    for (k, v) in &el.attrs {
        out.push(' ');
        out.push_str(k);
        out.push_str("=\"");
        escape_attr(v, out);
        out.push('"');
    }
    if el.children.is_empty() {
        out.push_str("/>");
    } else {
        out.push('>');
        for c in &el.children {
            write_node(c, out);
        }
        out.push_str("</");
        out.push_str(&el.tag);
        out.push('>');
    }
}

pub fn escape_text(s: &str, out: &mut String) {
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            c => out.push(c),
        }
    }
}

pub fn escape_attr(s: &str, out: &mut String) {
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\r' => out.push_str("&#xD;"),
            '\n' => out.push_str("&#xA;"),
            '\t' => out.push_str("&#x9;"),
            c => out.push(c),
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct NsScope {
    bindings: HashMap<String, String>,
}

impl NsScope {
    pub fn new() -> Self {
        let mut bindings = HashMap::new();
        bindings.insert("xml".to_string(), XML_NS.to_string());
        Self { bindings }
    }

    pub fn push_element(&self, el: &XmlElement) -> Self {
        let mut next = self.clone();
        for (k, v) in &el.attrs {
            if k == "xmlns" {
                next.bindings.insert(String::new(), v.clone());
            } else if let Some(prefix) = k.strip_prefix("xmlns:") {
                next.bindings.insert(prefix.to_string(), v.clone());
            }
        }
        next
    }

    pub fn resolve_tag<'a>(&'a self, tag: &'a str) -> (Option<&'a str>, &'a str) {
        if let Some((prefix, local)) = tag.split_once(':') {
            (self.bindings.get(prefix).map(String::as_str), local)
        } else {
            (self.bindings.get("").map(String::as_str), tag)
        }
    }

    pub fn resolve_attr<'a>(&'a self, name: &'a str) -> (Option<&'a str>, &'a str) {
        if let Some((prefix, local)) = name.split_once(':') {
            (self.bindings.get(prefix).map(String::as_str), local)
        } else {
            (None, name)
        }
    }
}

pub fn split_qname(qname: &str) -> (&str, &str) {
    qname.split_once(':').unwrap_or(("", qname))
}

pub fn local_name(tag: &str) -> &str {
    split_qname(tag).1
}

pub fn prefix_of(tag: &str) -> &str {
    split_qname(tag).0
}

pub fn make_qname(prefix: &str, local: &str) -> String {
    if prefix.is_empty() {
        local.to_string()
    } else {
        format!("{prefix}:{local}")
    }
}

impl XmlElement {
    pub fn new(tag: impl Into<String>) -> Self {
        Self {
            tag: tag.into(),
            attrs: Vec::new(),
            children: Vec::new(),
        }
    }

    pub fn w(prefix: &str, local: &str) -> Self {
        Self::new(make_qname(prefix, local))
    }

    pub fn local(&self) -> &str {
        local_name(&self.tag)
    }

    pub fn prefix(&self) -> &str {
        prefix_of(&self.tag)
    }

    pub fn is_w(&self, name: &str) -> bool {
        self.local() == name && (self.prefix() == "w" || self.prefix().is_empty())
    }

    pub fn is_w_ns(&self, scope: &NsScope, name: Option<&str>) -> bool {
        let (ns, local) = scope.resolve_tag(&self.tag);
        is_word_ns(ns) && name.is_none_or(|wanted| local == wanted)
    }

    pub fn get_attr(&self, name: &str) -> Option<&str> {
        self.attrs.iter().find(|(k, _)| k == name).map(|(_, v)| v.as_str())
    }

    pub fn get_w_attr(&self, local: &str) -> Option<&str> {
        for (k, v) in &self.attrs {
            let (p, l) = split_qname(k);
            if l == local && (p == "w" || p.is_empty()) {
                return Some(v.as_str());
            }
        }
        self.attrs
            .iter()
            .find(|(k, _)| local_name(k) == local && !k.starts_with("xmlns"))
            .map(|(_, v)| v.as_str())
    }

    pub fn get_r_attr(&self, local: &str) -> Option<&str> {
        for (k, v) in &self.attrs {
            let (p, l) = split_qname(k);
            if l == local && p == "r" {
                return Some(v.as_str());
            }
        }
        None
    }

    pub fn set_attr(&mut self, name: impl Into<String>, value: impl Into<String>) {
        let name = name.into();
        let value = value.into();
        if let Some(existing) = self.attrs.iter_mut().find(|(k, _)| k == &name) {
            existing.1 = value;
        } else {
            self.attrs.push((name, value));
        }
    }

    pub fn remove_attr(&mut self, name: &str) -> Option<String> {
        let idx = self.attrs.iter().position(|(k, _)| k == name)?;
        Some(self.attrs.remove(idx).1)
    }

    pub fn child_elements(&self) -> impl Iterator<Item = &XmlElement> {
        self.children.iter().filter_map(|n| match n {
            XmlNode::Element(el) => Some(el),
            _ => None,
        })
    }

    pub fn child_elements_mut(&mut self) -> impl Iterator<Item = &mut XmlElement> {
        self.children.iter_mut().filter_map(|n| match n {
            XmlNode::Element(el) => Some(el),
            _ => None,
        })
    }

    pub fn first_child(&self, local: &str) -> Option<&XmlElement> {
        self.child_elements().find(|c| c.local() == local)
    }

    pub fn first_child_mut(&mut self, local: &str) -> Option<&mut XmlElement> {
        self.child_elements_mut().find(|c| c.local() == local)
    }

    pub fn first_w_child(&self, local: &str) -> Option<&XmlElement> {
        self.child_elements()
            .find(|c| c.local() == local && (c.prefix() == "w" || c.prefix().is_empty()))
    }

    pub fn first_w_child_mut(&mut self, local: &str) -> Option<&mut XmlElement> {
        self.child_elements_mut()
            .find(|c| c.local() == local && (c.prefix() == "w" || c.prefix().is_empty()))
    }

    pub fn remove_child_elements(&mut self, mut pred: impl FnMut(&XmlElement) -> bool) {
        self.children.retain(|n| match n {
            XmlNode::Element(el) => !pred(el),
            _ => true,
        });
    }

    pub fn text_content(&self) -> String {
        let mut out = String::new();
        self.collect_text(&mut out);
        out
    }

    fn collect_text(&self, out: &mut String) {
        for c in &self.children {
            match c {
                XmlNode::Text(t) | XmlNode::CData(t) => out.push_str(t),
                XmlNode::Element(el) => el.collect_text(out),
                _ => {}
            }
        }
    }

    pub fn set_text_content(&mut self, text: impl Into<String>) {
        self.children.clear();
        let text = text.into();
        if !text.is_empty() {
            self.children.push(XmlNode::Text(text));
        }
    }

    pub fn word_text(&self) -> String {
        let mut out = String::new();
        self.collect_word_text(&mut out, false);
        out
    }

    fn collect_word_text(&self, out: &mut String, inherited_preserve: bool) {
        let l = self.local();
        let wp = self.prefix() == "w" || self.prefix().is_empty();
        let preserve = match self.get_attr("xml:space") {
            Some("preserve") => true,
            Some("default") => false,
            _ => inherited_preserve,
        };
        if wp && (l == "t" || l == "delText") {
            let mut txt = String::new();
            self.collect_text(&mut txt);
            if preserve {
                out.push_str(&txt);
            } else {
                out.push_str(trim_xml_ws(&txt));
            }
            return;
        }
        if wp && l == "tab" {
            out.push('\t');
            return;
        }
        if wp && (l == "br" || l == "cr") {
            out.push('\n');
            return;
        }
        if matches!(l, "pPr" | "rPr" | "trPr" | "tcPr" | "tblPr" | "sectPr") {
            return;
        }
        for c in self.child_elements() {
            c.collect_word_text(out, preserve);
        }
    }
}

pub fn trim_xml_ws(s: &str) -> &str {
    s.trim_matches(|c| matches!(c, ' ' | '\t' | '\r' | '\n'))
}

fn is_text_carrier(ns: Option<&str>, local: &str) -> bool {
    (is_word_ns(ns) && matches!(local, "t" | "delText" | "instrText" | "delInstrText"))
        || (ns == Some(MATH_NS) && local == "t")
        || (ns == Some(DRAWING_MAIN_NS) && local == "t")
}

pub fn needs_xml_space_preserve(text: &str) -> bool {
    if text.is_empty() {
        return false;
    }
    text.starts_with(char::is_whitespace)
        || text.ends_with(char::is_whitespace)
        || text.contains('\t')
        || text.contains('\n')
        || text.contains('\r')
        || text.contains("  ")
}

fn normalize_space_rec(
    el: &mut XmlElement,
    inherited_preserve: bool,
    parent_scope: &NsScope,
    changed: &mut bool,
) {
    let scope = parent_scope.push_element(el);
    let (ns, local) = scope.resolve_tag(&el.tag);
    let carrier = is_text_carrier(ns, local);

    let mut own_space: Option<String> = None;
    let mut own_key: Option<String> = None;
    for (k, v) in &el.attrs {
        let (ans, alocal) = scope.resolve_attr(k);
        if ans == Some(XML_NS) && alocal == "space" {
            own_space = Some(v.clone());
            own_key = Some(k.clone());
            break;
        }
    }

    let effective_preserve = match own_space.as_deref() {
        Some("preserve") => true,
        Some("default") => false,
        _ => inherited_preserve,
    };

    if carrier {
        let txt = el.text_content();
        if effective_preserve {
            if own_space.as_deref() != Some("preserve") {
                if let Some(k) = own_key {
                    el.set_attr(k, "preserve");
                } else {
                    el.set_attr("xml:space", "preserve");
                }
                *changed = true;
            }
        } else {
            // Source element did NOT specify xml:space="preserve": Word drops leading/trailing XML whitespace.
            if is_word_ns(ns) && matches!(local, "t" | "delText") {
                let trimmed = trim_xml_ws(&txt);
                if trimmed.len() != txt.len() {
                    el.set_text_content(trimmed);
                    *changed = true;
                }
            }
            if let Some(k) = own_key {
                el.remove_attr(&k);
                *changed = true;
            }
        }
        return;
    }

    if let Some(k) = own_key {
        el.remove_attr(&k);
        *changed = true;
    }
    for node in &mut el.children {
        if let XmlNode::Element(child) = node {
            normalize_space_rec(child, effective_preserve, &scope, changed);
        }
    }
}

pub fn set_text_xml_space(el: &mut XmlElement, text: &str) {
    if needs_xml_space_preserve(text) {
        el.set_attr("xml:space", "preserve");
    } else {
        el.remove_attr("xml:space");
    }
}

/// Extract declared `prefix -> uri` bindings on a single element (`""` for default `xmlns`).
pub fn element_ns_map(el: &XmlElement) -> std::collections::BTreeMap<String, String> {
    let mut map = std::collections::BTreeMap::new();
    for (k, v) in &el.attrs {
        if k == "xmlns" {
            map.insert(String::new(), v.clone());
        } else if let Some(prefix) = k.strip_prefix("xmlns:") {
            map.insert(prefix.to_string(), v.clone());
        }
    }
    map
}

fn is_word_extension_prefix(prefix: &str) -> bool {
    matches!(
        prefix,
        "w14"
            | "w15"
            | "w16"
            | "w16se"
            | "w16cid"
            | "w16cex"
            | "w16sdtdh"
            | "w16du"
            | "wp14"
            | "wps"
            | "wpg"
            | "wpc"
            | "wpi"
            | "cx"
            | "cx1"
            | "cx2"
            | "cx3"
            | "cx4"
            | "cx5"
            | "cx6"
            | "cx7"
            | "cx8"
            | "aink"
            | "am3d"
    )
}

/// Remap any namespace prefix used inside `el` (when copied from `orig_root`) whose URI
/// conflicts with a different URI bound to the same prefix on `target_root`.
pub fn remap_conflicting_prefixes(
    el: &mut XmlElement,
    orig_ns: &std::collections::BTreeMap<String, String>,
    target_root: &mut XmlElement,
) {
    let target_ns = element_ns_map(target_root);
    let mut renames: std::collections::BTreeMap<String, String> = std::collections::BTreeMap::new();
    for (prefix, orig_uri) in orig_ns {
        if prefix.is_empty() || prefix == "xml" {
            continue;
        }
        if let Some(target_uri) = target_ns.get(prefix) {
            if target_uri != orig_uri {
                let mut n = 1usize;
                let fresh = loop {
                    let cand = format!("{prefix}_o{n}");
                    if !target_ns.contains_key(&cand) && !renames.values().any(|v| v == &cand) {
                        break cand;
                    }
                    n += 1;
                };
                renames.insert(prefix.clone(), fresh);
            }
        }
    }
    if renames.is_empty() {
        return;
    }
    let mut used_renames = std::collections::BTreeSet::new();
    apply_prefix_renames(el, &renames, &mut used_renames);
    for old_p in used_renames {
        let new_p = &renames[&old_p];
        let uri = &orig_ns[&old_p];
        target_root.set_attr(format!("xmlns:{new_p}"), uri);
    }
}

fn apply_prefix_renames(
    el: &mut XmlElement,
    renames: &std::collections::BTreeMap<String, String>,
    used: &mut std::collections::BTreeSet<String>,
) {
    if let Some((p, local)) = el.tag.split_once(':') {
        if let Some(np) = renames.get(p) {
            used.insert(p.to_string());
            el.tag = format!("{np}:{local}");
        }
    }
    for (k, _) in &mut el.attrs {
        if k.starts_with("xmlns") {
            continue;
        }
        if let Some((p, local)) = k.split_once(':') {
            if let Some(np) = renames.get(p) {
                used.insert(p.to_string());
                *k = format!("{np}:{local}");
            }
        }
    }
    for child in el.child_elements_mut() {
        apply_prefix_renames(child, renames, used);
    }
}

/// Ensure every namespace prefix used anywhere inside `target_root` (e.g. `w14:paraId`
/// copied from `original`) is declared on `target_root`, and extend `mc:Ignorable` accordingly.
pub fn carry_over_namespaces(orig_root: &XmlElement, target_root: &mut XmlElement) {
    let orig_ns = element_ns_map(orig_root);
    let mut target_ns = element_ns_map(target_root);
    let mut missing: std::collections::BTreeSet<String> = std::collections::BTreeSet::new();
    let scope = NsScope::new();
    collect_unbound_prefixes(target_root, &scope, &mut missing);

    let mut added: Vec<String> = Vec::new();
    for prefix in missing {
        if prefix.is_empty() || prefix == "xml" || prefix == "xmlns" {
            continue;
        }
        if target_ns.contains_key(&prefix) {
            continue;
        }
        if let Some(uri) = orig_ns.get(&prefix) {
            target_root.set_attr(format!("xmlns:{prefix}"), uri);
            target_ns.insert(prefix.clone(), uri.clone());
            added.push(prefix);
        }
    }

    // Collect mc:Ignorable tokens from orig_root plus any added Word extension prefixes.
    let mut mc_prefix = target_ns
        .iter()
        .find(|(_, uri)| uri.as_str() == MC_NS)
        .map(|(p, _)| p.clone());
    let orig_mc_prefix = orig_ns
        .iter()
        .find(|(_, uri)| uri.as_str() == MC_NS)
        .map(|(p, _)| p.clone());

    let mut desired_ignorable: Vec<String> = Vec::new();
    if let Some(ref omp) = orig_mc_prefix {
        let attr_name = if omp.is_empty() {
            "Ignorable".to_string()
        } else {
            format!("{omp}:Ignorable")
        };
        if let Some(val) = orig_root.get_attr(&attr_name) {
            for tok in val.split_whitespace() {
                if target_ns.contains_key(tok) && !desired_ignorable.iter().any(|x| x == tok) {
                    desired_ignorable.push(tok.to_string());
                }
            }
        }
    }
    for p in &added {
        if is_word_extension_prefix(p) && !desired_ignorable.iter().any(|x| x == p) {
            desired_ignorable.push(p.clone());
        }
    }

    if !desired_ignorable.is_empty() {
        let mp = match mc_prefix.take() {
            Some(p) if !p.is_empty() => p,
            _ => {
                target_root.set_attr("xmlns:mc", MC_NS);
                "mc".to_string()
            }
        };
        let ign_attr = format!("{mp}:Ignorable");
        let mut tokens: Vec<String> = target_root
            .get_attr(&ign_attr)
            .map(|s| s.split_whitespace().map(String::from).collect())
            .unwrap_or_default();
        let mut changed = false;
        for tok in desired_ignorable {
            if !tokens.iter().any(|x| x == &tok) {
                tokens.push(tok);
                changed = true;
            }
        }
        if changed || target_root.get_attr(&ign_attr).is_none() {
            target_root.set_attr(ign_attr, tokens.join(" "));
        }
    }
}

fn collect_unbound_prefixes(
    el: &XmlElement,
    parent_scope: &NsScope,
    missing: &mut std::collections::BTreeSet<String>,
) {
    let scope = parent_scope.push_element(el);
    if let Some((p, _)) = el.tag.split_once(':') {
        if p != "xml" && !scope.bindings.contains_key(p) {
            missing.insert(p.to_string());
        }
    }
    for (k, _) in &el.attrs {
        if k == "xmlns" || k.starts_with("xmlns:") {
            continue;
        }
        if let Some((p, _)) = k.split_once(':') {
            if p != "xml" && !scope.bindings.contains_key(p) {
                missing.insert(p.to_string());
            }
        }
    }
    for child in el.child_elements() {
        collect_unbound_prefixes(child, &scope, missing);
    }
}

fn ppr_rank(name: &str) -> u16 {
    match name {
        "pStyle" => 10,
        "keepNext" => 20,
        "keepLines" => 30,
        "pageBreakBefore" => 40,
        "framePr" => 50,
        "widowControl" => 60,
        "numPr" => 70,
        "suppressLineNumbers" => 80,
        "pBdr" => 90,
        "shd" => 100,
        "tabs" => 110,
        "suppressAutoHyphens" => 120,
        "kinsoku" => 130,
        "wordWrap" => 140,
        "overflowPunct" => 150,
        "topLinePunct" => 160,
        "autoSpaceDE" => 170,
        "autoSpaceDN" => 180,
        "bidi" => 190,
        "adjustRightInd" => 200,
        "snapToGrid" => 210,
        "spacing" => 220,
        "ind" => 230,
        "contextualSpacing" => 240,
        "mirrorIndents" => 250,
        "suppressOverlap" => 260,
        "jc" => 270,
        "textDirection" => 280,
        "textAlignment" => 290,
        "textboxTightWrap" => 300,
        "outlineLvl" => 310,
        "divId" => 320,
        "cnfStyle" => 330,
        "rPr" => 400,
        "sectPr" => 410,
        "pPrChange" => 420,
        _ => 390,
    }
}

fn rpr_rank(name: &str, is_para_mark: bool) -> u16 {
    if is_para_mark {
        match name {
            "ins" => return 1,
            "del" => return 2,
            "moveFrom" => return 3,
            "moveTo" => return 4,
            _ => {}
        }
    }
    match name {
        "rStyle" => 10,
        "rFonts" => 20,
        "b" => 30,
        "bCs" => 35,
        "i" => 40,
        "iCs" => 45,
        "caps" => 50,
        "smallCaps" => 60,
        "strike" => 70,
        "dstrike" => 80,
        "outline" => 90,
        "shadow" => 100,
        "emboss" => 110,
        "imprint" => 120,
        "noProof" => 130,
        "snapToGrid" => 140,
        "vanish" => 150,
        "webHidden" => 160,
        "color" => 170,
        "spacing" => 180,
        "w" => 190,
        "kern" => 200,
        "position" => 210,
        "sz" => 220,
        "szCs" => 225,
        "highlight" => 230,
        "u" => 240,
        "effect" => 250,
        "bdr" => 260,
        "shd" => 270,
        "fitText" => 280,
        "vertAlign" => 290,
        "rtl" => 300,
        "cs" => 310,
        "em" => 320,
        "lang" => 330,
        "eastAsianLayout" => 340,
        "specVanish" => 350,
        "oMath" => 360,
        "rPrChange" => 420,
        _ => 390,
    }
}

fn trpr_rank(name: &str) -> u16 {
    match name {
        "cnfStyle" => 10,
        "divId" => 20,
        "gridBefore" => 30,
        "gridAfter" => 40,
        "wBefore" => 50,
        "wAfter" => 60,
        "cantSplit" => 70,
        "trHeight" => 80,
        "tblHeader" => 90,
        "tblCellSpacing" => 100,
        "jc" => 110,
        "hidden" => 120,
        "ins" => 200,
        "del" => 210,
        "trPrChange" => 220,
        _ => 190,
    }
}

fn sectpr_rank(name: &str) -> u16 {
    match name {
        "headerReference" => 10,
        "footerReference" => 20,
        "footnotePr" => 30,
        "endnotePr" => 40,
        "type" => 50,
        "pgSz" => 60,
        "pgMar" => 70,
        "paperSrc" => 80,
        "pgBorders" => 90,
        "lnNumType" => 100,
        "pgNumType" => 110,
        "cols" => 120,
        "formProt" => 130,
        "vAlign" => 140,
        "noEndnote" => 150,
        "titlePg" => 160,
        "textDirection" => 170,
        "bidi" => 180,
        "rtlGutter" => 190,
        "docGrid" => 200,
        "printerSettings" => 210,
        "sectPrChange" => 220,
        _ => 215,
    }
}

fn insert_by_rank(parent: &mut XmlElement, child: XmlElement, rank_fn: impl Fn(&str) -> u16) {
    let target_rank = rank_fn(child.local());
    let pos = parent
        .children
        .iter()
        .position(|n| matches!(n, XmlNode::Element(e) if rank_fn(e.local()) > target_rank))
        .unwrap_or(parent.children.len());
    parent.children.insert(pos, XmlNode::Element(child));
}

pub fn insert_ppr_child(ppr: &mut XmlElement, child: XmlElement) {
    insert_by_rank(ppr, child, ppr_rank);
}

pub fn insert_rpr_child(rpr: &mut XmlElement, child: XmlElement) {
    insert_by_rank(rpr, child, |n| rpr_rank(n, false));
}

pub fn insert_para_rpr_child(rpr: &mut XmlElement, child: XmlElement) {
    insert_by_rank(rpr, child, |n| rpr_rank(n, true));
}

fn tcpr_rank(local: &str) -> u16 {
    match local {
        "cnfStyle" => 10,
        "tcW" => 20,
        "gridSpan" => 30,
        "hMerge" => 40,
        "vMerge" => 50,
        "tcBorders" => 60,
        "shd" => 70,
        "noWrap" => 80,
        "tcMar" => 90,
        "textDirection" => 100,
        "tcFitText" => 110,
        "vAlign" => 120,
        "hideMark" => 130,
        "headers" => 140,
        "cellIns" => 150,
        "cellDel" => 160,
        "cellMerge" => 170,
        "tcPrChange" => 180,
        _ => 145,
    }
}

pub fn insert_tcpr_child(tcpr: &mut XmlElement, child: XmlElement) {
    insert_by_rank(tcpr, child, tcpr_rank);
}

pub fn insert_trpr_child(trpr: &mut XmlElement, child: XmlElement) {
    insert_by_rank(trpr, child, trpr_rank);
}

pub fn insert_sectpr_child(sectpr: &mut XmlElement, child: XmlElement) {
    insert_by_rank(sectpr, child, sectpr_rank);
}

pub fn canonicalize_rpr(rpr: &mut XmlElement, is_para_mark: bool) {
    let prev = std::mem::take(&mut rpr.children);
    for node in prev {
        match node {
            XmlNode::Element(el) => {
                if is_para_mark {
                    insert_para_rpr_child(rpr, el);
                } else {
                    insert_rpr_child(rpr, el);
                }
            }
            other => rpr.children.push(other),
        }
    }
}

pub fn canonicalize_ppr(ppr: &mut XmlElement) {
    let prev = std::mem::take(&mut ppr.children);
    for node in prev {
        match node {
            XmlNode::Element(mut el) => {
                if el.local() == "rPr" {
                    canonicalize_rpr(&mut el, true);
                }
                insert_ppr_child(ppr, el);
            }
            other => ppr.children.push(other),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn roundtrips_xml_with_comments_and_namespaces() {
        let input = r#"<?xml version="1.0" encoding="UTF-8"?><!-- c --><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body><w:p><w:r><w:t xml:space="preserve">Hi </w:t></w:r><w:r><w:drawing><a:blip/></w:drawing></w:r></w:p></w:body></w:document>"#;
        let doc = XmlDoc::parse(input).unwrap();
        assert_eq!(doc.serialize(), input);
    }

    #[test]
    fn lifts_inherited_xml_space_to_text_nodes_only() {
        let input = format!(
            r#"<w:document xmlns:w="{W_NS}" xml:space="preserve"><w:body><w:p xml:space="preserve"><w:r><w:t>Hello</w:t></w:r><w:r xml:space="default"><w:t>world</w:t></w:r></w:p></w:body></w:document>"#
        );
        let mut doc = XmlDoc::parse(&input).unwrap();
        assert!(doc.normalize_xml_space());
        let p = doc.root.first_child("body").unwrap().first_child("p").unwrap();
        assert!(doc.root.get_attr("xml:space").is_none());
        assert!(p.get_attr("xml:space").is_none());
        let runs: Vec<_> = p.child_elements().collect();
        assert_eq!(runs[0].first_child("t").unwrap().get_attr("xml:space"), Some("preserve"));
        assert_eq!(runs[1].first_child("t").unwrap().get_attr("xml:space"), None);
    }

    #[test]
    fn sorts_property_children_in_xsd_order() {
        let mut ppr = XmlElement::w("w", "pPr");
        insert_ppr_child(&mut ppr, XmlElement::w("w", "pPrChange"));
        insert_ppr_child(&mut ppr, XmlElement::w("w", "sectPr"));
        insert_ppr_child(&mut ppr, XmlElement::w("w", "jc"));
        insert_ppr_child(&mut ppr, XmlElement::w("w", "pStyle"));
        assert_eq!(
            ppr.child_elements().map(|e| e.local()).collect::<Vec<_>>(),
            vec!["pStyle", "jc", "sectPr", "pPrChange"]
        );

        let mut mark = XmlElement::w("w", "rPr");
        insert_para_rpr_child(&mut mark, XmlElement::w("w", "rPrChange"));
        insert_para_rpr_child(&mut mark, XmlElement::w("w", "b"));
        insert_para_rpr_child(&mut mark, XmlElement::w("w", "del"));
        assert_eq!(
            mark.child_elements().map(|e| e.local()).collect::<Vec<_>>(),
            vec!["del", "b", "rPrChange"]
        );

        let mut tcpr = XmlElement::w("w", "tcPr");
        insert_tcpr_child(&mut tcpr, XmlElement::w("w", "tcPrChange"));
        insert_tcpr_child(&mut tcpr, XmlElement::w("w", "cellMerge"));
        insert_tcpr_child(&mut tcpr, XmlElement::w("w", "cellDel"));
        insert_tcpr_child(&mut tcpr, XmlElement::w("w", "cellIns"));
        insert_tcpr_child(&mut tcpr, XmlElement::w("w", "vMerge"));
        insert_tcpr_child(&mut tcpr, XmlElement::w("w", "tcW"));
        assert_eq!(
            tcpr.child_elements().map(|e| e.local()).collect::<Vec<_>>(),
            vec!["tcW", "vMerge", "cellIns", "cellDel", "cellMerge", "tcPrChange"]
        );
    }
}
