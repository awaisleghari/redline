use crate::xml_tree::{XmlDoc, XmlElement, XmlNode};

pub const AUTHOR_INSERTED: &str = "Redline (inserted)";
pub const AUTHOR_DELETED: &str = "Redline (deleted)";
pub const AUTHOR_MOVED: &str = "Redline (moved)";
pub const AUTHOR_FORMATTING: &str = "Redline (formatting)";
pub const DEFAULT_DATE: &str = "2026-12-23T00:00:00Z";

#[derive(Debug, Clone)]
pub struct IdGen {
    next_id: u64,
    next_move: u64,
    pub date: String,
    pub prefix: String,
}

impl IdGen {
    pub fn new(date: Option<&str>, prefix: &str) -> Self {
        Self {
            next_id: 1,
            next_move: 1,
            date: date.unwrap_or(DEFAULT_DATE).to_string(),
            prefix: prefix.to_string(),
        }
    }

    pub fn seed_from_doc(&mut self, doc: &XmlDoc) {
        self.seed_from_el(&doc.root);
    }

    fn seed_from_el(&mut self, el: &XmlElement) {
        if let Some(id_str) = el.get_w_attr("id") {
            if let Ok(n) = id_str.parse::<u64>() {
                if n < u64::MAX && n >= self.next_id {
                    self.next_id = n.saturating_add(1);
                }
            }
        }
        for c in el.child_elements() {
            self.seed_from_el(c);
        }
    }

    #[allow(clippy::should_implement_trait)]
    pub fn next(&mut self) -> String {
        let id = self.next_id;
        self.next_id += 1;
        id.to_string()
    }

    pub fn next_move_name(&mut self) -> String {
        let m = self.next_move;
        self.next_move += 1;
        format!("move{m}")
    }

    pub fn qn(&self, local: &str) -> String {
        if self.prefix.is_empty() {
            format!("w:{local}")
        } else {
            format!("{}:{local}", self.prefix)
        }
    }

    pub fn make_wrapper(&mut self, local: &str, author: &str) -> XmlElement {
        let mut el = XmlElement::w(&self.prefix, local);
        el.set_attr(self.qn("id"), self.next());
        el.set_attr(self.qn("author"), author);
        el.set_attr(self.qn("date"), &self.date);
        el
    }

    pub fn make_range_start(&mut self, local: &str, name: &str) -> (String, XmlElement) {
        let id = self.next();
        let mut el = XmlElement::w(&self.prefix, local);
        el.set_attr(self.qn("id"), &id);
        el.set_attr(self.qn("author"), AUTHOR_MOVED);
        el.set_attr(self.qn("date"), &self.date);
        el.set_attr(self.qn("name"), name);
        (id, el)
    }

    pub fn make_range_end(&self, local: &str, id: &str) -> XmlElement {
        let mut el = XmlElement::w(&self.prefix, local);
        el.set_attr(self.qn("id"), id);
        el
    }

    pub fn make_text_el(&self, local: &str, text: &str) -> XmlElement {
        let mut el = XmlElement::w(&self.prefix, local);
        if crate::xml_tree::needs_xml_space_preserve(text) {
            el.set_attr("xml:space", "preserve");
        }
        el.children.push(XmlNode::Text(text.to_string()));
        el
    }
}
