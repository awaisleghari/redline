use crate::xml_tree::{XmlDoc, XmlElement, XmlNode, CONTENT_TYPES_NS, RELS_NS};
use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Relationship {
    pub id: String,
    pub rel_type: String,
    pub target: String,
    pub external: bool,
}

#[derive(Debug, Clone)]
pub struct DocxPackage {
    entries: BTreeMap<String, Vec<u8>>,
}

pub fn rels_path_for(part_name: &str) -> String {
    if part_name.is_empty() {
        return "_rels/.rels".to_string();
    }
    match part_name.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{part_name}.rels"),
    }
}

pub fn resolve_target(source_part: &str, target: &str) -> String {
    let base_target = target.split('#').next().unwrap_or("");
    let mut parts: Vec<&str> = if base_target.starts_with('/') {
        Vec::new()
    } else {
        let mut v: Vec<&str> = source_part.split('/').collect();
        if !v.is_empty() {
            v.pop();
        }
        v
    };
    for seg in base_target.split('/') {
        if seg.is_empty() || seg == "." {
            continue;
        }
        if seg == ".." {
            parts.pop();
        } else {
            parts.push(seg);
        }
    }
    parts.join("/")
}

pub fn is_xml_part(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    lower.ends_with(".xml") && lower != "[content_types].xml"
}

pub fn is_word_xml_part(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    lower.starts_with("word/") && lower.ends_with(".xml")
}

const MAX_ZIP_ENTRIES: usize = 10_000;
const MAX_ZIP_ENTRY_BYTES: u64 = 128 * 1024 * 1024; // 128 MiB per entry
const MAX_ZIP_TOTAL_BYTES: u64 = 512 * 1024 * 1024; // 512 MiB total decompressed
const MAX_PREALLOC_BYTES: usize = 1024 * 1024; // 1 MiB cap on header-hinted Vec capacity

impl DocxPackage {
    pub fn from_bytes(bytes: &[u8]) -> Result<Self, String> {
        let cursor = Cursor::new(bytes);
        let mut archive = ZipArchive::new(cursor).map_err(|e| format!("invalid zip: {e}"))?;
        if archive.len() > MAX_ZIP_ENTRIES {
            return Err(format!("zip has too many entries ({})", archive.len()));
        }
        let mut entries = BTreeMap::new();
        let mut total_bytes: u64 = 0;
        for i in 0..archive.len() {
            let file = archive.by_index(i).map_err(|e| format!("zip entry error: {e}"))?;
            if file.is_dir() {
                continue;
            }
            let name = file.name().to_string();
            let hint = file.size().min(MAX_PREALLOC_BYTES as u64) as usize;
            let mut buf = Vec::with_capacity(hint);
            let mut limited = file.take(MAX_ZIP_ENTRY_BYTES + 1);
            limited.read_to_end(&mut buf).map_err(|e| format!("zip read error: {e}"))?;
            if buf.len() as u64 > MAX_ZIP_ENTRY_BYTES {
                return Err(format!("zip entry {name} exceeds size limit"));
            }
            total_bytes = total_bytes
                .checked_add(buf.len() as u64)
                .ok_or_else(|| "zip total size overflow".to_string())?;
            if total_bytes > MAX_ZIP_TOTAL_BYTES {
                return Err("zip total decompressed size exceeds limit".to_string());
            }
            entries.insert(name, buf);
        }
        Ok(Self { entries })
    }

    pub fn to_bytes(&self) -> Result<Vec<u8>, String> {
        let mut cursor = Cursor::new(Vec::new());
        {
            let mut writer = ZipWriter::new(&mut cursor);
            let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
            for (name, data) in &self.entries {
                writer.start_file(name, opts).map_err(|e| format!("zip write start: {e}"))?;
                writer.write_all(data).map_err(|e| format!("zip write data: {e}"))?;
            }
            writer.finish().map_err(|e| format!("zip finish: {e}"))?;
        }
        Ok(cursor.into_inner())
    }

    pub fn resolve_name(&self, name: &str) -> Option<String> {
        if self.entries.contains_key(name) {
            return Some(name.to_string());
        }
        let lower = name.to_ascii_lowercase();
        self.entries
            .keys()
            .find(|k| k.to_ascii_lowercase() == lower)
            .cloned()
    }

    pub fn has(&self, name: &str) -> bool {
        self.resolve_name(name).is_some()
    }

    pub fn get(&self, name: &str) -> Option<&[u8]> {
        let key = self.resolve_name(name)?;
        self.entries.get(&key).map(Vec::as_slice)
    }

    pub fn set(&mut self, name: impl Into<String>, bytes: Vec<u8>) {
        let name = name.into();
        if let Some(existing) = self.resolve_name(&name) {
            self.entries.insert(existing, bytes);
        } else {
            self.entries.insert(name, bytes);
        }
    }

    pub fn remove(&mut self, name: &str) -> Option<Vec<u8>> {
        let key = self.resolve_name(name)?;
        self.entries.remove(&key)
    }

    pub fn part_names(&self) -> Vec<String> {
        self.entries.keys().cloned().collect()
    }

    pub fn parse_xml(&self, name: &str) -> Result<XmlDoc, String> {
        let bytes = self.get(name).ok_or_else(|| format!("missing part {name}"))?;
        XmlDoc::parse_bytes(bytes).map_err(|e| format!("{name}: {e}"))
    }

    pub fn write_xml(&mut self, name: &str, doc: &XmlDoc) {
        self.set(name, doc.to_bytes());
    }

    pub fn normalize_all_xml_space(&mut self) -> Result<(), String> {
        let names: Vec<String> = self
            .entries
            .keys()
            .filter(|k| is_word_xml_part(k))
            .cloned()
            .collect();
        for name in names {
            let mut doc = self.parse_xml(&name)?;
            if doc.normalize_xml_space() {
                self.write_xml(&name, &doc);
            }
        }
        Ok(())
    }

    pub fn relationships(&self, source_part: &str) -> Vec<Relationship> {
        let path = rels_path_for(source_part);
        let Ok(doc) = self.parse_xml(&path) else {
            return Vec::new();
        };
        let mut out = Vec::new();
        for el in doc.root.child_elements() {
            if el.local() != "Relationship" {
                continue;
            }
            let id = el.get_attr("Id").unwrap_or("").to_string();
            let rel_type = el.get_attr("Type").unwrap_or("").to_string();
            let target = el.get_attr("Target").unwrap_or("").to_string();
            let external = el.get_attr("TargetMode") == Some("External");
            out.push(Relationship {
                id,
                rel_type,
                target,
                external,
            });
        }
        out
    }

    pub fn set_relationships(&mut self, source_part: &str, rels: &[Relationship]) {
        let path = rels_path_for(source_part);
        let mut root = XmlElement::new("Relationships");
        root.set_attr("xmlns", RELS_NS);
        for rel in rels {
            let mut el = XmlElement::new("Relationship");
            el.set_attr("Id", &rel.id);
            el.set_attr("Type", &rel.rel_type);
            el.set_attr("Target", &rel.target);
            if rel.external {
                el.set_attr("TargetMode", "External");
            }
            root.children.push(XmlNode::Element(el));
        }
        let doc = XmlDoc {
            decl: Some(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#.to_string()),
            prologue: Vec::new(),
            root,
            epilogue: Vec::new(),
        };
        self.write_xml(&path, &doc);
    }

    pub fn relationships_of_type(&self, source_part: &str, suffix: &str) -> Vec<Relationship> {
        let needle = format!("/{suffix}");
        self.relationships(source_part)
            .into_iter()
            .filter(|r| r.rel_type.ends_with(&needle))
            .collect()
    }

    pub fn allocate_rel_id(&self, source_part: &str) -> String {
        let used: BTreeSet<String> = self
            .relationships(source_part)
            .into_iter()
            .map(|r| r.id)
            .collect();
        let mut n = 1usize;
        loop {
            let cand = format!("rId{n}");
            if !used.contains(&cand) {
                return cand;
            }
            n += 1;
        }
    }

    pub fn main_document_part(&self) -> Result<String, String> {
        let rel = self
            .relationships_of_type("", "officeDocument")
            .into_iter()
            .next()
            .ok_or_else(|| "missing officeDocument relationship".to_string())?;
        let resolved = resolve_target("", &rel.target);
        self.resolve_name(&resolved)
            .ok_or_else(|| format!("missing main part {resolved}"))
    }

    pub fn content_type_of(&self, part_name: &str) -> Option<String> {
        let doc = self.parse_xml("[Content_Types].xml").ok()?;
        let norm = part_name.trim_start_matches('/').to_ascii_lowercase();
        let mut default_type = None;
        let ext = norm.rsplit_once('.').map(|(_, e)| e);
        for el in doc.root.child_elements() {
            match el.local() {
                "Override" => {
                    let pn = el.get_attr("PartName").unwrap_or("").trim_start_matches('/').to_ascii_lowercase();
                    if pn == norm {
                        return el.get_attr("ContentType").map(String::from);
                    }
                }
                "Default" => {
                    if let Some(e) = ext {
                        if el.get_attr("Extension").map(str::to_ascii_lowercase).as_deref() == Some(e) {
                            default_type = el.get_attr("ContentType").map(String::from);
                        }
                    }
                }
                _ => {}
            }
        }
        default_type
    }

    pub fn set_content_type_override(&mut self, part_name: &str, content_type: &str) -> Result<(), String> {
        let mut doc = self.parse_xml("[Content_Types].xml")?;
        let full = format!("/{}", part_name.trim_start_matches('/'));
        let lower = full.to_ascii_lowercase();
        let mut updated = false;
        for el in doc.root.child_elements_mut() {
            if el.local() == "Override"
                && el.get_attr("PartName").map(str::to_ascii_lowercase).as_deref() == Some(lower.as_str())
            {
                el.set_attr("ContentType", content_type);
                updated = true;
                break;
            }
        }
        if updated {
            self.write_xml("[Content_Types].xml", &doc);
            return Ok(());
        }
        let mut ov = XmlElement::new("Override");
        ov.set_attr("PartName", &full);
        ov.set_attr("ContentType", content_type);
        if doc.root.get_attr("xmlns").is_none() {
            doc.root.set_attr("xmlns", CONTENT_TYPES_NS);
        }
        doc.root.children.push(XmlNode::Element(ov));
        self.write_xml("[Content_Types].xml", &doc);
        Ok(())
    }

    pub fn remove_content_type_override(&mut self, part_name: &str) -> Result<(), String> {
        let mut doc = self.parse_xml("[Content_Types].xml")?;
        let full = format!("/{}", part_name.trim_start_matches('/')).to_ascii_lowercase();
        doc.root.remove_child_elements(|el| {
            el.local() == "Override"
                && el.get_attr("PartName").map(str::to_ascii_lowercase).as_deref() == Some(full.as_str())
        });
        self.write_xml("[Content_Types].xml", &doc);
        Ok(())
    }

    pub fn ensure_default_content_type(&mut self, ext: &str, content_type: &str) -> Result<(), String> {
        let mut doc = self.parse_xml("[Content_Types].xml")?;
        let lower_ext = ext.to_ascii_lowercase();
        let exists = doc.root.child_elements().any(|el| {
            el.local() == "Default"
                && el.get_attr("Extension").map(str::to_ascii_lowercase).as_deref() == Some(lower_ext.as_str())
        });
        if !exists {
            let mut def = XmlElement::new("Default");
            def.set_attr("Extension", &lower_ext);
            def.set_attr("ContentType", content_type);
            doc.root.children.insert(0, XmlNode::Element(def));
            self.write_xml("[Content_Types].xml", &doc);
        }
        Ok(())
    }

    /// Ensure any `r:id`/`r:embed`/`r:link`/`r:blip` attributes referenced inside `node`
    /// from `src_pkg`'s `src_part` exist in `self`'s `dst_part` without ID collisions.
    pub fn import_subtree_resources(
        &mut self,
        dst_part: &str,
        src_pkg: &DocxPackage,
        src_part: &str,
        node: &mut XmlElement,
    ) -> Result<(), String> {
        let src_rels = src_pkg.relationships(src_part);
        let mut dst_rels = self.relationships(dst_part);
        let mut remapped: BTreeMap<String, String> = BTreeMap::new();
        self.import_rec(dst_part, src_pkg, src_part, &src_rels, &mut dst_rels, &mut remapped, node)?;
        if dst_rels.len() != self.relationships(dst_part).len() {
            self.set_relationships(dst_part, &dst_rels);
        }
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    fn import_rec(
        &mut self,
        dst_part: &str,
        src_pkg: &DocxPackage,
        src_part: &str,
        src_rels: &[Relationship],
        dst_rels: &mut Vec<Relationship>,
        remapped: &mut BTreeMap<String, String>,
        el: &mut XmlElement,
    ) -> Result<(), String> {
        for (k, v) in &mut el.attrs {
            if !k.starts_with("r:") || v.is_empty() {
                continue;
            }
            if let Some(existing) = remapped.get(v.as_str()) {
                *v = existing.clone();
                continue;
            }
            let Some(src_rel) = src_rels.iter().find(|r| r.id == *v) else {
                continue;
            };
            // Reuse matching relationship ONLY if identical type+mode+target AND (for internal parts) identical bytes.
            if let Some(found) = dst_rels.iter().find(|r| {
                if r.external != src_rel.external || r.rel_type != src_rel.rel_type || r.target != src_rel.target {
                    return false;
                }
                if r.external {
                    return true;
                }
                let src_part_path = resolve_target(src_part, &src_rel.target);
                let dst_part_path = resolve_target(dst_part, &r.target);
                match (src_pkg.get(&src_part_path), self.get(&dst_part_path)) {
                    (Some(a), Some(b)) => a == b,
                    _ => false,
                }
            }) {
                remapped.insert(v.clone(), found.id.clone());
                *v = found.id.clone();
                continue;
            }

            let mut used: BTreeSet<String> = dst_rels.iter().map(|r| r.id.clone()).collect();
            let mut n = 1usize;
            let new_id = loop {
                let c = format!("rId{n}");
                if !used.contains(&c) {
                    used.insert(c.clone());
                    break c;
                }
                n += 1;
            };

            let new_target = if src_rel.external {
                src_rel.target.clone()
            } else {
                let src_target_part = resolve_target(src_part, &src_rel.target);
                let mut visited = BTreeMap::new();
                let dst_target_part = self.copy_missing_part(src_pkg, &src_target_part, &mut visited)?;
                relative_target(dst_part, &dst_target_part)
            };

            dst_rels.push(Relationship {
                id: new_id.clone(),
                rel_type: src_rel.rel_type.clone(),
                target: new_target,
                external: src_rel.external,
            });
            remapped.insert(v.clone(), new_id.clone());
            *v = new_id;
        }
        for child in el.child_elements_mut() {
            self.import_rec(dst_part, src_pkg, src_part, src_rels, dst_rels, remapped, child)?;
        }
        Ok(())
    }

    pub fn unique_part_name(&self, preferred: &str) -> String {
        if !self.has(preferred) {
            return preferred.to_string();
        }
        let (dir, file) = preferred.rsplit_once('/').unwrap_or(("", preferred));
        let (stem, ext) = file.rsplit_once('.').unwrap_or((file, ""));
        let mut idx = 1usize;
        loop {
            let fname = if ext.is_empty() {
                format!("{stem}_orig{idx}")
            } else {
                format!("{stem}_orig{idx}.{ext}")
            };
            let cand = if dir.is_empty() { fname } else { format!("{dir}/{fname}") };
            if !self.has(&cand) {
                return cand;
            }
            idx += 1;
        }
    }

    fn copy_missing_part(
        &mut self,
        src_pkg: &DocxPackage,
        src_part: &str,
        visited: &mut BTreeMap<String, String>,
    ) -> Result<String, String> {
        let Some(src_bytes) = src_pkg.get(src_part) else {
            return Ok(src_part.to_string());
        };
        let norm_src = src_pkg.resolve_name(src_part).unwrap_or_else(|| src_part.to_string());
        if let Some(prev_dest) = visited.get(&norm_src) {
            return Ok(prev_dest.clone());
        }
        let dest = if let Some(existing) = self.get(src_part) {
            if existing == src_bytes {
                let resolved = self.resolve_name(src_part).unwrap_or_else(|| src_part.to_string());
                visited.insert(norm_src, resolved.clone());
                return Ok(resolved);
            }
            self.unique_part_name(src_part)
        } else {
            src_part.to_string()
        };
        visited.insert(norm_src, dest.clone());

        self.set(&dest, src_bytes.to_vec());
        self.copy_content_type(src_pkg, src_part, &dest)?;

        // Recursively copy any sub-part relationships and their target parts (e.g. charts/diagrams/embeddings).
        let sub_rels = src_pkg.relationships(src_part);
        if !sub_rels.is_empty() {
            let mut new_sub_rels = Vec::with_capacity(sub_rels.len());
            for rel in sub_rels {
                if rel.external {
                    new_sub_rels.push(rel);
                } else {
                    let child_src = resolve_target(src_part, &rel.target);
                    let child_dst = self.copy_missing_part(src_pkg, &child_src, visited)?;
                    new_sub_rels.push(Relationship {
                        id: rel.id,
                        rel_type: rel.rel_type,
                        target: relative_target(&dest, &child_dst),
                        external: false,
                    });
                }
            }
            self.set_relationships(&dest, &new_sub_rels);
        }
        Ok(dest)
    }

    /// Map each internal relationship id of `part` to a deterministic content fingerprint
    /// (length + two-seed 64-bit FNV-1a hash) so swapped images/media are detected.
    pub fn media_hash_map(&self, part: &str) -> std::collections::HashMap<String, String> {
        let mut map = std::collections::HashMap::new();
        for rel in self.relationships(part) {
            if rel.external {
                continue;
            }
            let target = resolve_target(part, &rel.target);
            if let Some(bytes) = self.get(&target) {
                map.insert(rel.id, content_fingerprint(bytes));
            }
        }
        map
    }

    fn copy_content_type(&mut self, src_pkg: &DocxPackage, src_part: &str, dst_part: &str) -> Result<(), String> {
        if let Some(ct) = src_pkg.content_type_of(src_part) {
            if self.content_type_of(dst_part).as_deref() != Some(ct.as_str()) {
                self.set_content_type_override(dst_part, &ct)?;
            }
        }
        Ok(())
    }
}

pub fn content_fingerprint(bytes: &[u8]) -> String {
    let mut h1: u64 = 0xcbf29ce484222325;
    let mut h2: u64 = 0x84222325cbf29ce4;
    for &b in bytes {
        h1 ^= b as u64;
        h1 = h1.wrapping_mul(0x100000001b3);
        h2 = h2.wrapping_mul(0x100000001b3);
        h2 ^= b as u64;
    }
    format!("{}:{h1:016x}{h2:016x}", bytes.len())
}

pub fn relative_target(from_part: &str, to_part: &str) -> String {
    let from_dir: Vec<&str> = match from_part.rsplit_once('/') {
        Some((d, _)) => d.split('/').filter(|s| !s.is_empty()).collect(),
        None => Vec::new(),
    };
    let to_segs: Vec<&str> = to_part.split('/').filter(|s| !s.is_empty()).collect();
    let mut common = 0;
    while common < from_dir.len() && common < to_segs.len() && from_dir[common] == to_segs[common] {
        common += 1;
    }
    let mut out: Vec<String> = std::iter::repeat_n("..".to_string(), from_dir.len() - common).collect();
    for s in &to_segs[common..] {
        out.push((*s).to_string());
    }
    out.join("/")
}

#[cfg(test)]
mod tests {
    use super::*;

    fn minimal_pkg() -> DocxPackage {
        let mut entries = BTreeMap::new();
        entries.insert(
            "[Content_Types].xml".to_string(),
            br#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
        );
        entries.insert(
            "_rels/.rels".to_string(),
            br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        );
        entries.insert(
            "word/document.xml".to_string(),
            br#"<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>"#.to_vec(),
        );
        entries.insert("word/media/logo.svg".to_string(), b"<svg><circle/></svg>".to_vec());
        DocxPackage { entries }
    }

    #[test]
    fn roundtrips_zip_and_preserves_binary_and_svg_byte_for_byte() {
        let pkg = minimal_pkg();
        let bytes = pkg.to_bytes().unwrap();
        let reopened = DocxPackage::from_bytes(&bytes).unwrap();
        assert_eq!(reopened.main_document_part().unwrap(), "word/document.xml");
        assert_eq!(reopened.get("word/media/logo.svg").unwrap(), b"<svg><circle/></svg>");
        assert_eq!(reopened.get("WORD/MEDIA/LOGO.SVG").unwrap(), b"<svg><circle/></svg>");
    }

    #[test]
    fn allocates_collision_free_rel_ids() {
        let mut pkg = minimal_pkg();
        pkg.set_relationships(
            "word/document.xml",
            &[
                Relationship {
                    id: "rId1".into(),
                    rel_type: "http://example.com/a".into(),
                    target: "https://a.example".into(),
                    external: true,
                },
                Relationship {
                    id: "Rdeadbeef".into(),
                    rel_type: "http://example.com/b".into(),
                    target: "https://b.example".into(),
                    external: true,
                },
            ],
        );
        assert_eq!(pkg.allocate_rel_id("word/document.xml"), "rId2");
    }

    #[test]
    fn resolves_relative_paths_correctly() {
        assert_eq!(resolve_target("word/document.xml", "header1.xml"), "word/header1.xml");
        assert_eq!(resolve_target("word/document.xml", "/word/styles.xml"), "word/styles.xml");
        assert_eq!(relative_target("word/document.xml", "word/media/img.png"), "media/img.png");
    }
}
