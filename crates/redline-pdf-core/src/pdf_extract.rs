use crate::ir::{
    make_tokens_for_text, normalize_margin_signature, normalize_token_text, is_standalone_page_number,
    BlockKind, BoxRect, CanonicalDoc, DocKind, IrBlock, IrToken, OcrPageNeed, OcrReason,
    PageFingerprint, PdfAnalysis, TokenSource,
};
use lopdf::content::Content;
use lopdf::{Document, Object, ObjectId};
use pdf_inspector::structure_tree::StructTree;
use pdf_inspector::tables::{
    detect_tables, detect_tables_from_lines, detect_tables_from_rects,
    detect_tables_from_struct_tree, Table, TableKind,
};
use pdf_inspector::types::ItemType;
use pdf_inspector::{
    extract_text_with_positions_and_rotations_mem_with_options, process_pdf_mem_with_options,
    DetectionConfig, PdfLine, PdfOptions, PdfRect, PositionFrame, PositionOptions, ProcessMode,
    ScanStrategy, TextItem, OCR_REASON_INVISIBLE_TEXT_LAYER, OCR_REASON_NO_TEXT, OCR_REASON_SCANNED,
    OCR_REASON_SUSPECTED_GARBLED_TEXT, OCR_REASON_VECTOR_TEXT,
};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

/// Minimal self-contained FIPS 180-4 SHA-256 hasher so crates/redline-pdf-core
/// requires zero extra dependencies for deterministic visual page fingerprints.
struct Sha256 {
    state: [u32; 8],
    buf: [u8; 64],
    buf_len: usize,
    total_bits: u64,
}

impl Sha256 {
    fn new() -> Self {
        Self {
            state: [
                0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a,
                0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19,
            ],
            buf: [0u8; 64],
            buf_len: 0,
            total_bits: 0,
        }
    }

    fn update(&mut self, data: &[u8]) {
        self.total_bits = self.total_bits.wrapping_add((data.len() as u64) * 8);
        let mut idx = 0;
        if self.buf_len > 0 {
            let take = (64 - self.buf_len).min(data.len());
            self.buf[self.buf_len..self.buf_len + take].copy_from_slice(&data[..take]);
            self.buf_len += take;
            idx += take;
            if self.buf_len == 64 {
                let block = self.buf;
                self.compress(&block);
                self.buf_len = 0;
            }
        }
        while idx + 64 <= data.len() {
            let mut block = [0u8; 64];
            block.copy_from_slice(&data[idx..idx + 64]);
            self.compress(&block);
            idx += 64;
        }
        if idx < data.len() {
            let rem = data.len() - idx;
            self.buf[..rem].copy_from_slice(&data[idx..]);
            self.buf_len = rem;
        }
    }

    fn update_tag(&mut self, tag: &[u8]) {
        self.update(&(tag.len() as u32).to_le_bytes());
        self.update(tag);
    }

    fn update_f32(&mut self, v: f32) {
        let q = (v * 100.0).round() as i64;
        self.update(&q.to_le_bytes());
    }

    fn compress(&mut self, block: &[u8; 64]) {
        const K: [u32; 64] = [
            0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
            0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
            0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
            0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
            0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
            0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
            0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
            0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
        ];
        let mut w = [0u32; 64];
        for i in 0..16 {
            w[i] = u32::from_be_bytes([
                block[i * 4],
                block[i * 4 + 1],
                block[i * 4 + 2],
                block[i * 4 + 3],
            ]);
        }
        for i in 16..64 {
            let s0 = w[i - 15].rotate_right(7) ^ w[i - 15].rotate_right(18) ^ (w[i - 15] >> 3);
            let s1 = w[i - 2].rotate_right(17) ^ w[i - 2].rotate_right(19) ^ (w[i - 2] >> 10);
            w[i] = w[i - 16]
                .wrapping_add(s0)
                .wrapping_add(w[i - 7])
                .wrapping_add(s1);
        }
        let [mut a, mut b, mut c, mut d, mut e, mut f, mut g, mut h] = self.state;
        for i in 0..64 {
            let s1 = e.rotate_right(6) ^ e.rotate_right(11) ^ e.rotate_right(25);
            let ch = (e & f) ^ ((!e) & g);
            let temp1 = h
                .wrapping_add(s1)
                .wrapping_add(ch)
                .wrapping_add(K[i])
                .wrapping_add(w[i]);
            let s0 = a.rotate_right(2) ^ a.rotate_right(13) ^ a.rotate_right(22);
            let maj = (a & b) ^ (a & c) ^ (b & c);
            let temp2 = s0.wrapping_add(maj);

            h = g;
            g = f;
            f = e;
            e = d.wrapping_add(temp1);
            d = c;
            c = b;
            b = a;
            a = temp1.wrapping_add(temp2);
        }
        self.state[0] = self.state[0].wrapping_add(a);
        self.state[1] = self.state[1].wrapping_add(b);
        self.state[2] = self.state[2].wrapping_add(c);
        self.state[3] = self.state[3].wrapping_add(d);
        self.state[4] = self.state[4].wrapping_add(e);
        self.state[5] = self.state[5].wrapping_add(f);
        self.state[6] = self.state[6].wrapping_add(g);
        self.state[7] = self.state[7].wrapping_add(h);
    }

    fn finalize_hex(mut self) -> String {
        let total_bits = self.total_bits;
        self.buf[self.buf_len] = 0x80;
        self.buf_len += 1;
        if self.buf_len > 56 {
            for b in &mut self.buf[self.buf_len..64] {
                *b = 0;
            }
            let block = self.buf;
            self.compress(&block);
            self.buf_len = 0;
        }
        for b in &mut self.buf[self.buf_len..56] {
            *b = 0;
        }
        self.buf[56..64].copy_from_slice(&total_bits.to_be_bytes());
        let block = self.buf;
        self.compress(&block);

        let mut hex = String::with_capacity(64);
        for word in self.state {
            use std::fmt::Write;
            let _ = write!(&mut hex, "{word:08x}");
        }
        hex
    }
}

fn empty_page_visual_digest() -> String {
    let mut h = Sha256::new();
    h.update(b"redline-visual-fp-v1:empty");
    h.finalize_hex()
}

#[derive(Debug, Clone)]
struct PageGeom {
    display_w: f32,
    display_h: f32,
    sheet_x0: f32,
    sheet_y0: f32,
    sheet_w: f32,
    sheet_h: f32,
    rotate_deg: i32,
    rects: Vec<PdfRect>,
    lines: Vec<PdfLine>,
}

struct LopdfScan {
    page_geoms: HashMap<u32, PageGeom>,
    struct_tables: Vec<pdf_inspector::structure_tree::StructTable>,
    tr3_bytes_by_page: HashMap<u32, usize>,
    visual_fingerprints: Vec<PageFingerprint>,
}

fn obj_to_f32(doc: &Document, obj: &Object) -> Option<f32> {
    let resolved = resolve_obj(doc, obj)?;
    match resolved {
        Object::Real(v) => Some(*v as f32),
        Object::Integer(v) => Some(*v as f32),
        _ => None,
    }
}

fn resolve_obj<'a>(doc: &'a Document, mut obj: &'a Object) -> Option<&'a Object> {
    for _ in 0..8 {
        match obj {
            Object::Reference(id) => obj = doc.get_object(*id).ok()?,
            other => return Some(other),
        }
    }
    None
}

fn get_inheritable_box(doc: &Document, page_id: ObjectId, key: &[u8]) -> Option<[f32; 4]> {
    let mut id = page_id;
    for _ in 0..32 {
        let dict = doc.get_dictionary(id).ok()?;
        if let Ok(obj) = dict.get(key) {
            if let Some(Object::Array(arr)) = resolve_obj(doc, obj) {
                if arr.len() == 4 {
                    let a = obj_to_f32(doc, &arr[0])?;
                    let b = obj_to_f32(doc, &arr[1])?;
                    let c = obj_to_f32(doc, &arr[2])?;
                    let d = obj_to_f32(doc, &arr[3])?;
                    return Some([a.min(c), b.min(d), a.max(c), b.max(d)]);
                }
            }
        }
        let Ok(parent) = dict.get(b"Parent") else {
            break;
        };
        let Object::Reference(pid) = parent else {
            break;
        };
        id = *pid;
    }
    None
}

fn get_inheritable_rotate(doc: &Document, page_id: ObjectId) -> i32 {
    let mut id = page_id;
    for _ in 0..32 {
        let Ok(dict) = doc.get_dictionary(id) else {
            return 0;
        };
        if let Ok(obj) = dict.get(b"Rotate") {
            if let Some(deg) = obj_to_f32(doc, obj) {
                let d = ((deg.round() as i32) % 360 + 360) % 360;
                return match ((d + 45) / 90) % 4 {
                    1 => 90,
                    2 => 180,
                    3 => 270,
                    _ => 0,
                };
            }
        }
        let Ok(Object::Reference(pid)) = dict.get(b"Parent") else {
            break;
        };
        id = *pid;
    }
    0
}

type Mat = [f32; 6];
const MAT_ID: Mat = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];

fn mul_mat(a: Mat, b: Mat) -> Mat {
    [
        a[0] * b[0] + a[1] * b[2],
        a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2],
        a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4],
        a[4] * b[1] + a[5] * b[3] + b[5],
    ]
}

fn transform_pt(m: Mat, x: f32, y: f32) -> (f32, f32) {
    (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])
}

fn sheet_pt_to_display(geom: &PageGeom, raw_x: f32, raw_y: f32) -> (f32, f32) {
    let sx = raw_x - geom.sheet_x0;
    let sy = raw_y - geom.sheet_y0;
    match geom.rotate_deg {
        90 => (sy, geom.sheet_w - sx),
        180 => (geom.sheet_w - sx, geom.sheet_h - sy),
        270 => (geom.sheet_h - sy, sx),
        _ => (sx, sy),
    }
}

fn ctm_scale(m: Mat) -> f32 {
    let sx = (m[0] * m[0] + m[1] * m[1]).sqrt();
    let sy = (m[2] * m[2] + m[3] * m[3]).sqrt();
    sx.max(sy).max(0.01)
}

#[derive(Debug, Clone)]
enum PathSeg {
    Line(f32, f32, f32, f32),
    Curve(f32, f32, f32, f32, f32, f32),
    Rect(f32, f32, f32, f32),
}

#[derive(Clone)]
struct GfxState {
    ctm: Mat,
    tr_mode: u8,
    line_width: f32,
    fill_color: [f32; 4],
    stroke_color: [f32; 4],
}

impl Default for GfxState {
    fn default() -> Self {
        Self {
            ctm: MAT_ID,
            tr_mode: 0,
            line_width: 1.0,
            fill_color: [0.0; 4],
            stroke_color: [0.0; 4],
        }
    }
}

fn is_only_thin_horizontal_rules(segs: &[PathSeg], eff_line_width: f32, is_stroked: bool) -> bool {
    if segs.is_empty() {
        return false;
    }
    for seg in segs {
        match *seg {
            PathSeg::Curve(..) => return false,
            PathSeg::Line(x1, y1, x2, y2) => {
                let dx = (x2 - x1).abs();
                let dy = (y2 - y1).abs();
                if dy > 1.5 || dx <= 0.5 {
                    return false;
                }
                if eff_line_width > 3.0 {
                    return false;
                }
            }
            PathSeg::Rect(_x, _y, w, h) => {
                if h > 3.0 || w <= h * 2.0 {
                    return false;
                }
                if is_stroked && eff_line_width > 3.0 {
                    return false;
                }
            }
        }
    }
    true
}

fn count_op_string_bytes(obj: &Object) -> usize {
    match obj {
        Object::String(bytes, _) => bytes.len(),
        Object::Array(arr) => arr.iter().map(count_op_string_bytes).sum(),
        _ => 0,
    }
}

fn hash_object_brief(hasher: &mut Sha256, doc: &Document, obj: &Object, depth: u8) {
    if depth > 4 {
        return;
    }
    match resolve_obj(doc, obj).unwrap_or(obj) {
        Object::Integer(v) => {
            hasher.update(b"I");
            hasher.update(&v.to_le_bytes());
        }
        Object::Real(v) => {
            hasher.update(b"R");
            hasher.update_f32(*v as f32);
        }
        Object::Boolean(b) => {
            hasher.update(if *b { b"T" } else { b"F" });
        }
        Object::Name(n) => hasher.update_tag(n),
        Object::String(s, _) => hasher.update_tag(s),
        Object::Array(arr) => {
            hasher.update(b"[");
            hasher.update(&(arr.len() as u32).to_le_bytes());
            for item in arr {
                hash_object_brief(hasher, doc, item, depth + 1);
            }
        }
        Object::Dictionary(d) => {
            hasher.update(b"{");
            let mut keys: Vec<&Vec<u8>> = d.iter().map(|(k, _)| k).collect();
            keys.sort();
            for k in keys {
                if k.as_slice() == b"Parent" {
                    continue;
                }
                hasher.update_tag(k);
                if let Ok(val) = d.get(k) {
                    hash_object_brief(hasher, doc, val, depth + 1);
                }
            }
        }
        Object::Stream(st) => {
            hasher.update(b"S");
            hash_object_brief(hasher, doc, &Object::Dictionary(st.dict.clone()), depth + 1);
            hasher.update_tag(&st.content);
        }
        _ => {}
    }
}

fn hash_image_xobject(
    hasher: &mut Sha256,
    doc: &Document,
    st: &lopdf::Stream,
    ctm: Mat,
) {
    hasher.update_tag(b"IMG");
    for v in ctm {
        hasher.update_f32(v);
    }
    for key in [
        b"Subtype".as_slice(),
        b"Width",
        b"Height",
        b"BitsPerComponent",
        b"ColorSpace",
        b"Filter",
        b"ImageMask",
        b"Mask",
        b"SMask",
    ] {
        if let Ok(val) = st.dict.get(key) {
            hasher.update_tag(key);
            hash_object_brief(hasher, doc, val, 0);
        }
    }
    hasher.update(&(st.content.len() as u64).to_le_bytes());
    hasher.update(&st.content);
}

fn collect_page_resource_dicts<'a>(
    doc: &'a Document,
    page_id: ObjectId,
) -> Vec<&'a lopdf::Dictionary> {
    let mut chain: Vec<&'a lopdf::Dictionary> = Vec::new();
    let mut seen_nodes: HashSet<ObjectId> = HashSet::new();
    let mut cur_id = Some(page_id);
    for _ in 0..32 {
        let Some(node_id) = cur_id else {
            break;
        };
        if !seen_nodes.insert(node_id) {
            break;
        }
        let Ok(node_dict) = doc.get_dictionary(node_id) else {
            break;
        };
        if let Ok(res_obj) = node_dict.get(b"Resources") {
            if let Some(Object::Dictionary(res_dict)) = resolve_obj(doc, res_obj) {
                chain.push(res_dict);
            }
        }
        cur_id = node_dict
            .get(b"Parent")
            .ok()
            .and_then(|o| match o {
                Object::Reference(pid) => Some(*pid),
                _ => None,
            });
    }
    if let Ok((opt_dict, res_ids)) = doc.get_page_resources(page_id) {
        if let Some(d) = opt_dict {
            if !chain.iter().any(|existing| std::ptr::eq(*existing, d)) {
                chain.push(d);
            }
        }
        for rid in res_ids {
            if let Ok(d) = doc.get_dictionary(rid) {
                if !chain.iter().any(|existing| std::ptr::eq(*existing, d)) {
                    chain.push(d);
                }
            }
        }
    }
    chain
}

fn lookup_resource_entry<'a>(
    doc: &'a Document,
    resources_chain: &[&'a lopdf::Dictionary],
    category: &[u8],
    name: &[u8],
) -> Option<&'a Object> {
    for &res_dict in resources_chain {
        if let Ok(cat_obj) = res_dict.get(category) {
            if let Some(Object::Dictionary(cat_dict)) = resolve_obj(doc, cat_obj) {
                if let Ok(target) = cat_dict.get(name) {
                    return Some(target);
                }
            }
        }
    }
    None
}

#[allow(clippy::too_many_arguments)]
fn scan_content_stream(
    doc: &Document,
    stream_bytes: &[u8],
    resources_chain: &[&lopdf::Dictionary],
    page: u32,
    geom: &mut PageGeom,
    tr3_bytes: &mut usize,
    vis_hasher: &mut Sha256,
    has_raster_or_vector: &mut bool,
    init_state: GfxState,
    depth: u8,
) {
    if depth > 4 {
        return;
    }
    let Ok(content) = Content::decode(stream_bytes) else {
        return;
    };

    let mut stack: Vec<GfxState> = Vec::new();
    let mut state = init_state;
    let mut cur_pt: Option<(f32, f32)> = None;
    let mut subpath_start: Option<(f32, f32)> = None;
    let mut pending_lines: Vec<(f32, f32, f32, f32)> = Vec::new();
    let mut pending_rects: Vec<(f32, f32, f32, f32)> = Vec::new();
    let mut pending_segs: Vec<PathSeg> = Vec::new();

    for op in &content.operations {
        match op.operator.as_str() {
            "q" => {
                if stack.len() < 64 {
                    stack.push(state.clone());
                }
            }
            "Q" => {
                if let Some(prev) = stack.pop() {
                    state = prev;
                }
            }
            "cm" if op.operands.len() >= 6 => {
                let mut vals = [0.0f32; 6];
                let ok = (0..6).all(|k| {
                    obj_to_f32(doc, &op.operands[k])
                        .map(|v| vals[k] = v)
                        .is_some()
                });
                if ok {
                    state.ctm = mul_mat(vals, state.ctm);
                }
            }
            "w" if !op.operands.is_empty() => {
                if let Some(lw) = obj_to_f32(doc, &op.operands[0]) {
                    state.line_width = lw.max(0.0);
                }
            }
            "g" if !op.operands.is_empty() => {
                if let Some(g) = obj_to_f32(doc, &op.operands[0]) {
                    state.fill_color = [g, g, g, 1.0];
                }
            }
            "G" if !op.operands.is_empty() => {
                if let Some(g) = obj_to_f32(doc, &op.operands[0]) {
                    state.stroke_color = [g, g, g, 1.0];
                }
            }
            "rg" if op.operands.len() >= 3 => {
                if let (Some(r), Some(g), Some(b)) = (
                    obj_to_f32(doc, &op.operands[0]),
                    obj_to_f32(doc, &op.operands[1]),
                    obj_to_f32(doc, &op.operands[2]),
                ) {
                    state.fill_color = [r, g, b, 1.0];
                }
            }
            "RG" if op.operands.len() >= 3 => {
                if let (Some(r), Some(g), Some(b)) = (
                    obj_to_f32(doc, &op.operands[0]),
                    obj_to_f32(doc, &op.operands[1]),
                    obj_to_f32(doc, &op.operands[2]),
                ) {
                    state.stroke_color = [r, g, b, 1.0];
                }
            }
            "k" if op.operands.len() >= 4 => {
                if let (Some(c), Some(m), Some(y), Some(k)) = (
                    obj_to_f32(doc, &op.operands[0]),
                    obj_to_f32(doc, &op.operands[1]),
                    obj_to_f32(doc, &op.operands[2]),
                    obj_to_f32(doc, &op.operands[3]),
                ) {
                    state.fill_color = [c, m, y, k];
                }
            }
            "K" if op.operands.len() >= 4 => {
                if let (Some(c), Some(m), Some(y), Some(k)) = (
                    obj_to_f32(doc, &op.operands[0]),
                    obj_to_f32(doc, &op.operands[1]),
                    obj_to_f32(doc, &op.operands[2]),
                    obj_to_f32(doc, &op.operands[3]),
                ) {
                    state.stroke_color = [c, m, y, k];
                }
            }
            "Tr" if !op.operands.is_empty() => {
                if let Some(v) = obj_to_f32(doc, &op.operands[0]) {
                    state.tr_mode = v.round().clamp(0.0, 7.0) as u8;
                }
            }
            "Tj" | "TJ" | "'" | "\"" if state.tr_mode == 3 => {
                for operand in &op.operands {
                    *tr3_bytes += count_op_string_bytes(operand);
                }
            }
            "re" if op.operands.len() >= 4 => {
                if let (Some(x), Some(y), Some(w), Some(h)) = (
                    obj_to_f32(doc, &op.operands[0]),
                    obj_to_f32(doc, &op.operands[1]),
                    obj_to_f32(doc, &op.operands[2]),
                    obj_to_f32(doc, &op.operands[3]),
                ) {
                    let (p1x, p1y) = transform_pt(state.ctm, x, y);
                    let (p2x, p2y) = transform_pt(state.ctm, x + w, y + h);
                    let (d1x, d1y) = sheet_pt_to_display(geom, p1x, p1y);
                    let (d2x, d2y) = sheet_pt_to_display(geom, p2x, p2y);
                    let x0 = d1x.min(d2x);
                    let y0 = d1y.min(d2y);
                    let rw = (d1x - d2x).abs();
                    let rh = (d1y - d2y).abs();
                    pending_rects.push((x0, y0, rw, rh));
                    pending_segs.push(PathSeg::Rect(x0, y0, rw, rh));
                }
            }
            "m" if op.operands.len() >= 2 => {
                if let (Some(x), Some(y)) = (
                    obj_to_f32(doc, &op.operands[0]),
                    obj_to_f32(doc, &op.operands[1]),
                ) {
                    let pt = transform_pt(state.ctm, x, y);
                    cur_pt = Some(pt);
                    subpath_start = Some(pt);
                }
            }
            "l" if op.operands.len() >= 2 => {
                if let (Some(prev), Some(x), Some(y)) = (
                    cur_pt,
                    obj_to_f32(doc, &op.operands[0]),
                    obj_to_f32(doc, &op.operands[1]),
                ) {
                    let next = transform_pt(state.ctm, x, y);
                    let (d1x, d1y) = sheet_pt_to_display(geom, prev.0, prev.1);
                    let (d2x, d2y) = sheet_pt_to_display(geom, next.0, next.1);
                    if (d1x - d2x).abs() < 1.5 || (d1y - d2y).abs() < 1.5 {
                        pending_lines.push((d1x, d1y, d2x, d2y));
                    }
                    pending_segs.push(PathSeg::Line(d1x, d1y, d2x, d2y));
                    cur_pt = Some(next);
                }
            }
            "c" if op.operands.len() >= 6 => {
                if let (Some(x1), Some(y1), Some(x2), Some(y2), Some(x3), Some(y3)) = (
                    obj_to_f32(doc, &op.operands[0]),
                    obj_to_f32(doc, &op.operands[1]),
                    obj_to_f32(doc, &op.operands[2]),
                    obj_to_f32(doc, &op.operands[3]),
                    obj_to_f32(doc, &op.operands[4]),
                    obj_to_f32(doc, &op.operands[5]),
                ) {
                    let p1 = transform_pt(state.ctm, x1, y1);
                    let p2 = transform_pt(state.ctm, x2, y2);
                    let p3 = transform_pt(state.ctm, x3, y3);
                    let (d1x, d1y) = sheet_pt_to_display(geom, p1.0, p1.1);
                    let (d2x, d2y) = sheet_pt_to_display(geom, p2.0, p2.1);
                    let (d3x, d3y) = sheet_pt_to_display(geom, p3.0, p3.1);
                    pending_segs.push(PathSeg::Curve(d1x, d1y, d2x, d2y, d3x, d3y));
                    cur_pt = Some(p3);
                }
            }
            "v" | "y" if op.operands.len() >= 4 => {
                if let (Some(x1), Some(y1), Some(x2), Some(y2)) = (
                    obj_to_f32(doc, &op.operands[0]),
                    obj_to_f32(doc, &op.operands[1]),
                    obj_to_f32(doc, &op.operands[2]),
                    obj_to_f32(doc, &op.operands[3]),
                ) {
                    let p1 = transform_pt(state.ctm, x1, y1);
                    let p2 = transform_pt(state.ctm, x2, y2);
                    let (d1x, d1y) = sheet_pt_to_display(geom, p1.0, p1.1);
                    let (d2x, d2y) = sheet_pt_to_display(geom, p2.0, p2.1);
                    pending_segs.push(PathSeg::Curve(d1x, d1y, d2x, d2y, d2x, d2y));
                    cur_pt = Some(p2);
                }
            }
            "h" => {
                if let (Some(cur), Some(start)) = (cur_pt, subpath_start) {
                    let (d1x, d1y) = sheet_pt_to_display(geom, cur.0, cur.1);
                    let (d2x, d2y) = sheet_pt_to_display(geom, start.0, start.1);
                    if (d1x - d2x).abs() > 0.1 || (d1y - d2y).abs() > 0.1 {
                        pending_segs.push(PathSeg::Line(d1x, d1y, d2x, d2y));
                    }
                    cur_pt = Some(start);
                }
            }
            "S" | "s" | "f" | "F" | "f*" | "B" | "B*" | "b" | "b*" => {
                for (x, y, w, h) in pending_rects.drain(..) {
                    geom.rects.push(PdfRect {
                        x,
                        y,
                        width: w,
                        height: h,
                        page,
                    });
                }
                for (x1, y1, x2, y2) in pending_lines.drain(..) {
                    geom.lines.push(PdfLine {
                        x1,
                        y1,
                        x2,
                        y2,
                        page,
                    });
                }

                let is_stroked = matches!(op.operator.as_str(), "S" | "s" | "B" | "B*" | "b" | "b*");
                let eff_lw = state.line_width * ctm_scale(state.ctm);
                if !pending_segs.is_empty()
                    && !is_only_thin_horizontal_rules(&pending_segs, eff_lw, is_stroked)
                {
                    *has_raster_or_vector = true;
                    vis_hasher.update_tag(b"PATH");
                    vis_hasher.update_tag(op.operator.as_bytes());
                    vis_hasher.update_f32(eff_lw);
                    for v in state.fill_color {
                        vis_hasher.update_f32(v);
                    }
                    for v in state.stroke_color {
                        vis_hasher.update_f32(v);
                    }
                    for seg in &pending_segs {
                        match *seg {
                            PathSeg::Line(x1, y1, x2, y2) => {
                                vis_hasher.update(b"L");
                                vis_hasher.update_f32(x1);
                                vis_hasher.update_f32(y1);
                                vis_hasher.update_f32(x2);
                                vis_hasher.update_f32(y2);
                            }
                            PathSeg::Curve(x1, y1, x2, y2, x3, y3) => {
                                vis_hasher.update(b"C");
                                vis_hasher.update_f32(x1);
                                vis_hasher.update_f32(y1);
                                vis_hasher.update_f32(x2);
                                vis_hasher.update_f32(y2);
                                vis_hasher.update_f32(x3);
                                vis_hasher.update_f32(y3);
                            }
                            PathSeg::Rect(x, y, w, h) => {
                                vis_hasher.update(b"R");
                                vis_hasher.update_f32(x);
                                vis_hasher.update_f32(y);
                                vis_hasher.update_f32(w);
                                vis_hasher.update_f32(h);
                            }
                        }
                    }
                }
                pending_segs.clear();
                cur_pt = None;
                subpath_start = None;
            }
            "n" => {
                pending_rects.clear();
                pending_lines.clear();
                pending_segs.clear();
                cur_pt = None;
                subpath_start = None;
            }
            "sh" => {
                *has_raster_or_vector = true;
                vis_hasher.update_tag(b"SH");
                for v in state.ctm {
                    vis_hasher.update_f32(v);
                }
                if let Some(Ok(name_bytes)) = op.operands.first().map(|o| o.as_name()) {
                    vis_hasher.update_tag(name_bytes);
                    if let Some(target) =
                        lookup_resource_entry(doc, resources_chain, b"Shading", name_bytes)
                    {
                        hash_object_brief(vis_hasher, doc, target, 0);
                    }
                }
            }
            "BI" => {
                *has_raster_or_vector = true;
                vis_hasher.update_tag(b"BI");
                for v in state.ctm {
                    vis_hasher.update_f32(v);
                }
                for operand in &op.operands {
                    hash_object_brief(vis_hasher, doc, operand, 0);
                }
            }
            "Do" if !op.operands.is_empty() => {
                if let Ok(name_bytes) = op.operands[0].as_name() {
                    if let Some(target) =
                        lookup_resource_entry(doc, resources_chain, b"XObject", name_bytes)
                    {
                        if let Some(Object::Stream(st)) = resolve_obj(doc, target) {
                            let subtype = st
                                .dict
                                .get(b"Subtype")
                                .and_then(|o| o.as_name())
                                .ok();
                            if subtype == Some(b"Form") {
                                let form_matrix = st
                                    .dict
                                    .get(b"Matrix")
                                    .ok()
                                    .and_then(|o| resolve_obj(doc, o))
                                    .and_then(|o| o.as_array().ok())
                                    .and_then(|arr| {
                                        if arr.len() >= 6 {
                                            Some([
                                                obj_to_f32(doc, &arr[0])?,
                                                obj_to_f32(doc, &arr[1])?,
                                                obj_to_f32(doc, &arr[2])?,
                                                obj_to_f32(doc, &arr[3])?,
                                                obj_to_f32(doc, &arr[4])?,
                                                obj_to_f32(doc, &arr[5])?,
                                            ])
                                        } else {
                                            None
                                        }
                                    })
                                    .unwrap_or(MAT_ID);
                                let mut form_state = state.clone();
                                form_state.ctm = mul_mat(form_matrix, state.ctm);
                                if let Ok(bytes) = st.decompressed_content() {
                                    let form_dict = st
                                        .dict
                                        .get(b"Resources")
                                        .ok()
                                        .and_then(|o| resolve_obj(doc, o))
                                        .and_then(|o| o.as_dict().ok());
                                    if let Some(sub_dict) = form_dict {
                                        let mut form_chain =
                                            Vec::with_capacity(1 + resources_chain.len());
                                        form_chain.push(sub_dict);
                                        form_chain.extend_from_slice(resources_chain);
                                        scan_content_stream(
                                            doc,
                                            &bytes,
                                            &form_chain,
                                            page,
                                            geom,
                                            tr3_bytes,
                                            vis_hasher,
                                            has_raster_or_vector,
                                            form_state,
                                            depth + 1,
                                        );
                                    } else {
                                        scan_content_stream(
                                            doc,
                                            &bytes,
                                            resources_chain,
                                            page,
                                            geom,
                                            tr3_bytes,
                                            vis_hasher,
                                            has_raster_or_vector,
                                            form_state,
                                            depth + 1,
                                        );
                                    }
                                } else {
                                    *has_raster_or_vector = true;
                                    vis_hasher.update_tag(b"FORM_RAW");
                                    for v in form_state.ctm {
                                        vis_hasher.update_f32(v);
                                    }
                                    vis_hasher.update_tag(&st.content);
                                }
                            } else if subtype == Some(b"Image") {
                                *has_raster_or_vector = true;
                                hash_image_xobject(vis_hasher, doc, st, state.ctm);
                            }
                        }
                    }
                }
            }
            _ => {}
        }
    }
}

fn inspect_lopdf_features(bytes: &[u8], expected_pages: u32) -> LopdfScan {
    let mut scan = LopdfScan {
        page_geoms: HashMap::new(),
        struct_tables: Vec::new(),
        tr3_bytes_by_page: HashMap::new(),
        visual_fingerprints: Vec::new(),
    };
    let Ok(doc) = Document::load_mem(bytes) else {
        for p in 1..=expected_pages {
            scan.visual_fingerprints.push(PageFingerprint {
                page: p,
                digest: empty_page_visual_digest(),
                has_raster_or_vector: false,
            });
        }
        return scan;
    };

    let pages_map = doc.get_pages();
    if let Some(tree) = StructTree::from_doc(&doc) {
        scan.struct_tables = tree.extract_tables(&pages_map);
    }

    let mut fp_by_page: BTreeMap<u32, PageFingerprint> = BTreeMap::new();

    for (page_num, page_id) in pages_map {
        let media =
            get_inheritable_box(&doc, page_id, b"MediaBox").unwrap_or([0.0, 0.0, 612.0, 792.0]);
        let visible = get_inheritable_box(&doc, page_id, b"CropBox")
            .and_then(|crop| {
                let x0 = media[0].max(crop[0]);
                let y0 = media[1].max(crop[1]);
                let x1 = media[2].min(crop[2]);
                let y1 = media[3].min(crop[3]);
                (x1 > x0 && y1 > y0).then_some([x0, y0, x1, y1])
            })
            .unwrap_or(media);
        let sheet_w = visible[2] - visible[0];
        let sheet_h = visible[3] - visible[1];
        let rotate_deg = get_inheritable_rotate(&doc, page_id);
        let (display_w, display_h) = match rotate_deg {
            90 | 270 => (sheet_h, sheet_w),
            _ => (sheet_w, sheet_h),
        };
        let mut geom = PageGeom {
            display_w,
            display_h,
            sheet_x0: visible[0],
            sheet_y0: visible[1],
            sheet_w,
            sheet_h,
            rotate_deg,
            rects: Vec::new(),
            lines: Vec::new(),
        };

        let mut tr3_bytes = 0usize;
        let mut vis_hasher = Sha256::new();
        vis_hasher.update(b"redline-visual-fp-v1:");
        let mut has_raster_or_vector = false;

        let resources_chain = collect_page_resource_dicts(&doc, page_id);
        let content_bytes = doc.get_page_content(page_id);
        if !content_bytes.is_empty() {
            scan_content_stream(
                &doc,
                &content_bytes,
                &resources_chain,
                page_num,
                &mut geom,
                &mut tr3_bytes,
                &mut vis_hasher,
                &mut has_raster_or_vector,
                GfxState::default(),
                0,
            );
        }
        if tr3_bytes > 0 {
            scan.tr3_bytes_by_page.insert(page_num, tr3_bytes);
        }
        let digest = if has_raster_or_vector {
            vis_hasher.finalize_hex()
        } else {
            empty_page_visual_digest()
        };
        fp_by_page.insert(
            page_num,
            PageFingerprint {
                page: page_num,
                digest,
                has_raster_or_vector,
            },
        );
        scan.page_geoms.insert(page_num, geom);
    }

    for p in 1..=expected_pages {
        if let Some(fp) = fp_by_page.remove(&p) {
            scan.visual_fingerprints.push(fp);
        } else {
            scan.visual_fingerprints.push(PageFingerprint {
                page: p,
                digest: empty_page_visual_digest(),
                has_raster_or_vector: false,
            });
        }
    }
    scan
}

#[derive(Debug, Clone)]
struct VisualLine {
    y_top: f32,
    y_bottom: f32,
    x_left: f32,
    x_right: f32,
    avg_font_size: f32,
    all_bold: bool,
    all_italic: bool,
    has_superscript_start: bool,
    text: String,
    items: Vec<usize>,
}

fn bbox_top_left(item: &TextItem, page_h: f32) -> BoxRect {
    let top = (page_h - (item.y + item.height)).clamp(0.0, page_h);
    BoxRect {
        page: item.page,
        x: item.x,
        y: top,
        w: item.width.max(0.0),
        h: item.height.max(1.0),
    }
}

fn build_line_text(page_items: &[TextItem], idxs: &[usize]) -> String {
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

fn group_items_into_lines(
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
        let mut fs_sum = 0.0f32;
        let mut bold_chars = 0usize;
        let mut italic_chars = 0usize;
        let mut total_chars = 0usize;
        for &i in &idxs {
            let it = &page_items[i];
            let b = bbox_top_left(it, page_h);
            x_left = x_left.min(b.x);
            x_right = x_right.max(b.x + b.w);
            y_top = y_top.min(b.y);
            y_bottom = y_bottom.max(b.y + b.h);
            fs_sum += it.font_size.max(4.0);
            let ch_cnt = it.text.trim().chars().count();
            total_chars += ch_cnt;
            if it.is_bold {
                bold_chars += ch_cnt;
            }
            if it.is_italic {
                italic_chars += ch_cnt;
            }
        }
        let has_super = page_items[idxs[0]].is_script() && page_items[idxs[0]].baseline_shift > 0.0;
        lines.push(VisualLine {
            y_top,
            y_bottom,
            x_left,
            x_right,
            avg_font_size: fs_sum / idxs.len() as f32,
            all_bold: total_chars > 0 && bold_chars * 10 >= total_chars * 8,
            all_italic: total_chars > 0 && italic_chars * 10 >= total_chars * 8,
            has_superscript_start: has_super,
            text,
            items: idxs,
        });
    }
    lines.sort_by(|a, b| {
        a.y_top
            .total_cmp(&b.y_top)
            .then_with(|| a.x_left.total_cmp(&b.x_left))
    });
    lines
}

fn detect_column_gutter(page_items: &[TextItem], indices: &[usize], page_w: f32) -> Option<f32> {
    if indices.len() < 12 || page_w <= 100.0 {
        return None;
    }
    let min_x = page_w * 0.34;
    let max_x = page_w * 0.66;
    let step = 4.0f32;
    let mut best: Option<(f32, isize)> = None;

    let mut x = min_x;
    while x <= max_x {
        let mut left_ys: HashSet<i32> = HashSet::new();
        let mut right_ys: HashSet<i32> = HashSet::new();
        let mut crossing = 0usize;
        for &i in indices {
            let it = &page_items[i];
            if it.text.trim().is_empty() {
                continue;
            }
            let x0 = it.x;
            let x1 = it.x + it.width.max(0.0);
            let y_band = (it.line_y() / 6.0).round() as i32;
            if x1 <= x - 7.0 {
                left_ys.insert(y_band);
            } else if x0 >= x + 7.0 {
                right_ys.insert(y_band);
            } else {
                crossing += 1;
            }
        }
        let overlap_bands = left_ys.intersection(&right_ys).count();
        if overlap_bands >= 3 && left_ys.len() >= 4 && right_ys.len() >= 4 && crossing <= 2 {
            let score = (overlap_bands as isize) * 10 - (crossing as isize) * 20;
            if best.map(|(_, bs)| score > bs).unwrap_or(true) {
                best = Some((x, score));
            }
        }
        x += step;
    }
    best.map(|(x, _)| x)
}

fn looks_like_clause_or_list_start(text: &str) -> bool {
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

fn ends_hard_sentence(text: &str) -> bool {
    let t = text.trim_end();
    matches!(
        t.chars().last(),
        Some('.' | '!' | '?' | ':' | ';' | '”' | '"' | '’' | ')')
    )
}

fn ends_incomplete_clause(text: &str) -> bool {
    let t = text.trim_end();
    !matches!(t.chars().last(), Some('.' | '!' | '?' | ':' | ';'))
}

fn dehyphenate_or_space_join(prev: &str, next: &str) -> String {
    let pt = prev.trim_end();
    let nt = next.trim_start();
    if let Some(stem) = pt.strip_suffix('\u{00AD}') {
        return format!("{stem}{nt}");
    }
    if pt.ends_with('-') {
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
            return format!("{}{}", &pt[..pt.len() - 1], nt);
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

fn table_has_content(t: &Table) -> bool {
    t.kind == TableKind::Data
        && t.rows.len() >= 2
        && t.columns.len() >= 2
        && t.cells
            .iter()
            .flat_map(|r| r.iter())
            .filter(|c| !c.trim().is_empty())
            .count()
            >= 3
}

fn map_inspector_reason(reason: &str) -> Option<OcrReason> {
    match reason {
        r if r == OCR_REASON_SCANNED => Some(OcrReason::Scanned),
        r if r == OCR_REASON_INVISIBLE_TEXT_LAYER => Some(OcrReason::InvisibleTextLayer),
        r if r == OCR_REASON_NO_TEXT
            || r == OCR_REASON_VECTOR_TEXT
            || r == OCR_REASON_SUSPECTED_GARBLED_TEXT =>
        {
            Some(OcrReason::LowText)
        }
        _ => None,
    }
}

pub fn analyze_pdf(bytes: &[u8]) -> Result<PdfAnalysis, String> {
    let det_cfg = DetectionConfig {
        strategy: ScanStrategy::Full,
        ..DetectionConfig::default()
    };
    let proc = process_pdf_mem_with_options(
        bytes,
        PdfOptions::new()
            .mode(ProcessMode::Analyze)
            .detection(det_cfg),
    )
    .map_err(|e| format!("process_pdf_mem_with_options failed: {e}"))?;

    let (all_items, _rotations) = extract_text_with_positions_and_rotations_mem_with_options(
        bytes,
        None,
        PositionOptions::new()
            .frame(PositionFrame::Display)
            .bold_from_weight(true),
    )
    .map_err(|e| format!("extract_text_with_positions failed: {e}"))?;

    let lopdf_scan = inspect_lopdf_features(bytes, proc.page_count);

    let mut ocr_map: BTreeMap<u32, BTreeSet<OcrReason>> = BTreeMap::new();
    for p in &proc.pages_needing_ocr {
        ocr_map.entry(*p).or_default();
    }
    for r in &proc.ocr_reasons_by_page {
        let entry = ocr_map.entry(r.page).or_default();
        for reason_str in &r.reasons {
            if let Some(mapped) = map_inspector_reason(reason_str) {
                entry.insert(mapped);
            }
        }
    }

    let mut has_tr3_pages = false;
    for (&page, &tr3_bytes) in &lopdf_scan.tr3_bytes_by_page {
        if tr3_bytes > 30 {
            has_tr3_pages = true;
            ocr_map
                .entry(page)
                .or_default()
                .insert(OcrReason::InvisibleTextLayer);
        }
    }
    for reasons in ocr_map.values() {
        if reasons.contains(&OcrReason::InvisibleTextLayer) {
            has_tr3_pages = true;
        }
    }

    let pages_needing_ocr: Vec<OcrPageNeed> = ocr_map
        .into_iter()
        .map(|(page, reasons)| {
            let list: Vec<OcrReason> = if reasons.is_empty() {
                vec![OcrReason::Scanned]
            } else {
                reasons.into_iter().collect()
            };
            OcrPageNeed {
                page,
                reasons: list,
            }
        })
        .collect();

    let ocr_page_set: HashSet<u32> = pages_needing_ocr.iter().map(|n| n.page).collect();

    let mut page_sizes: Vec<(f32, f32)> = Vec::with_capacity(proc.page_count as usize);
    for p in 1..=proc.page_count {
        let geom = lopdf_scan.page_geoms.get(&p);
        page_sizes.push(geom.map(|g| (g.display_w, g.display_h)).unwrap_or((612.0, 792.0)));
    }

    // Group visible Text items (explicitly excluding render_mode == 3) by 1-indexed page.
    let mut items_by_page: BTreeMap<u32, Vec<TextItem>> = BTreeMap::new();
    for item in all_items {
        if !matches!(item.item_type, ItemType::Text)
            || item.render_mode == Some(3)
            || item.text.trim().is_empty()
        {
            continue;
        }
        items_by_page.entry(item.page).or_default().push(item);
    }

    let mut font_sizes: Vec<f32> = items_by_page
        .iter()
        .filter(|(p, _)| !ocr_page_set.contains(p))
        .flat_map(|(_, list)| list.iter().map(|i| i.font_size))
        .filter(|fs| *fs > 4.0 && *fs < 72.0)
        .collect();
    font_sizes.sort_by(|a, b| a.total_cmp(b));
    let body_font_size = if font_sizes.is_empty() {
        11.0
    } else {
        font_sizes[font_sizes.len() / 2]
    };

    // Strip running headers/footers geometrically across digital pages when page_count >= 2.
    let mut stripped_item_keys: HashSet<(u32, usize)> = HashSet::new();
    let mut stripped_margins: u32 = 0;
    let active_pages_count = (1..=proc.page_count)
        .filter(|p| !ocr_page_set.contains(p) && items_by_page.get(p).is_some())
        .count();

    if proc.page_count >= 2 && active_pages_count >= 2 {
        struct Candidate {
            page: u32,
            edge: &'static str,
            norm: String,
            items: Vec<usize>,
        }
        let mut candidates: Vec<Candidate> = Vec::new();
        let mut sig_pages: HashMap<(&'static str, String), HashSet<u32>> = HashMap::new();

        for p in 1..=proc.page_count {
            if ocr_page_set.contains(&p) {
                continue;
            }
            let Some(pitems) = items_by_page.get(&p) else {
                continue;
            };
            let (_, page_h) = page_sizes
                .get((p - 1) as usize)
                .copied()
                .unwrap_or((612.0, 792.0));
            let all_idx: Vec<usize> = (0..pitems.len()).collect();
            for line in group_items_into_lines(pitems, &all_idx, page_h) {
                let edge = if line.y_top <= page_h * 0.12 {
                    Some("top")
                } else if line.y_bottom >= page_h * 0.88 {
                    Some("bottom")
                } else {
                    None
                };
                if let Some(edge) = edge {
                    let norm = normalize_margin_signature(&line.text);
                    if norm.is_empty() {
                        continue;
                    }
                    sig_pages.entry((edge, norm.clone())).or_default().insert(p);
                    candidates.push(Candidate {
                        page: p,
                        edge,
                        norm,
                        items: line.items,
                    });
                }
            }
        }

        for cand in candidates {
            let count = sig_pages
                .get(&(cand.edge, cand.norm.clone()))
                .map(|s| s.len())
                .unwrap_or(0);
            let repeats = count >= 2 && count * 10 >= active_pages_count * 4;
            if repeats || is_standalone_page_number(&cand.norm) {
                for idx in cand.items {
                    stripped_item_keys.insert((cand.page, idx));
                }
                stripped_margins += 1;
            }
        }
    }

    #[derive(Debug)]
    enum PageElement {
        Para {
            is_footnote: bool,
            is_heading: bool,
            text: String,
            y_top: f32,
            avg_font_size: f32,
            bold: bool,
            italic: bool,
            bbox: Option<BoxRect>,
        },
        Table {
            rows: Vec<Vec<(String, Option<BoxRect>)>>,
            y_top: f32,
        },
    }

    let mut table_page_set: BTreeSet<u32> = BTreeSet::new();
    let mut multi_column_set: BTreeSet<u32> = proc.layout.pages_with_columns.iter().copied().collect();
    let mut page_elements: BTreeMap<u32, Vec<PageElement>> = BTreeMap::new();

    for p in 1..=proc.page_count {
        if ocr_page_set.contains(&p) {
            continue;
        }
        let Some(pitems) = items_by_page.get(&p) else {
            continue;
        };
        let (page_w, page_h) = page_sizes
            .get((p - 1) as usize)
            .copied()
            .unwrap_or((612.0, 792.0));

        let active_indices: Vec<usize> = (0..pitems.len())
            .filter(|i| !stripped_item_keys.contains(&(p, *i)))
            .collect();
        let active_items: Vec<TextItem> =
            active_indices.iter().map(|&i| pitems[i].clone()).collect();

        let mut consumed_active: HashSet<usize> = HashSet::new();
        let mut tables_on_page: Vec<(f32, Table)> = Vec::new();

        // 1. Structure tree tables
        if !lopdf_scan.struct_tables.is_empty() {
            for t in detect_tables_from_struct_tree(&active_items, &lopdf_scan.struct_tables, p) {
                if table_has_content(&t) && t.item_indices.iter().all(|i| !consumed_active.contains(i)) {
                    for &i in &t.item_indices {
                        consumed_active.insert(i);
                    }
                    let y_top = t
                        .item_indices
                        .iter()
                        .filter_map(|&i| active_items.get(i))
                        .map(|it| bbox_top_left(it, page_h).y)
                        .fold(page_h, f32::min);
                    tables_on_page.push((y_top, t));
                }
            }
        }

        // 2. Rect-backed tables & 3. Line-backed tables from lopdf primitives
        if let Some(geom) = lopdf_scan.page_geoms.get(&p) {
            if !geom.rects.is_empty() {
                let (rtables, _) = detect_tables_from_rects(&active_items, &geom.rects, p);
                for t in rtables {
                    if table_has_content(&t) && t.item_indices.iter().all(|i| !consumed_active.contains(i)) {
                        for &i in &t.item_indices {
                            consumed_active.insert(i);
                        }
                        let y_top = t
                            .item_indices
                            .iter()
                            .filter_map(|&i| active_items.get(i))
                            .map(|it| bbox_top_left(it, page_h).y)
                            .fold(page_h, f32::min);
                        tables_on_page.push((y_top, t));
                    }
                }
            }

            if !geom.lines.is_empty() {
                let rem_map: Vec<usize> = (0..active_items.len())
                    .filter(|i| !consumed_active.contains(i))
                    .collect();
                let rem_items: Vec<TextItem> =
                    rem_map.iter().map(|&i| active_items[i].clone()).collect();
                for mut t in detect_tables_from_lines(&rem_items, &geom.lines, p) {
                    if table_has_content(&t) {
                        t.item_indices = t.item_indices.into_iter().map(|ri| rem_map[ri]).collect();
                        if t.item_indices.iter().all(|i| !consumed_active.contains(i)) {
                            for &i in &t.item_indices {
                                consumed_active.insert(i);
                            }
                            let y_top = t
                                .item_indices
                                .iter()
                                .filter_map(|&i| active_items.get(i))
                                .map(|it| bbox_top_left(it, page_h).y)
                                .fold(page_h, f32::min);
                            tables_on_page.push((y_top, t));
                        }
                    }
                }
            }
        }

        // 4. Heuristic tables
        {
            let rem_map: Vec<usize> = (0..active_items.len())
                .filter(|i| !consumed_active.contains(i))
                .collect();
            if rem_map.len() >= 6 {
                let rem_items: Vec<TextItem> =
                    rem_map.iter().map(|&i| active_items[i].clone()).collect();
                for mut t in detect_tables(&rem_items, body_font_size, false) {
                    if table_has_content(&t) {
                        t.item_indices = t.item_indices.into_iter().map(|ri| rem_map[ri]).collect();
                        if t.item_indices.iter().all(|i| !consumed_active.contains(i)) {
                            for &i in &t.item_indices {
                                consumed_active.insert(i);
                            }
                            let y_top = t
                                .item_indices
                                .iter()
                                .filter_map(|&i| active_items.get(i))
                                .map(|it| bbox_top_left(it, page_h).y)
                                .fold(page_h, f32::min);
                            tables_on_page.push((y_top, t));
                        }
                    }
                }
            }
        }

        if !tables_on_page.is_empty() {
            table_page_set.insert(p);
        }

        let rem_indices: Vec<usize> = (0..active_items.len())
            .filter(|i| !consumed_active.contains(i))
            .collect();

        let is_multi_col = detect_column_gutter(&active_items, &rem_indices, page_w);
        let streams: Vec<Vec<usize>> = if let Some(gutter_x) = is_multi_col {
            multi_column_set.insert(p);
            let mut left = Vec::new();
            let mut right = Vec::new();
            for &i in &rem_indices {
                let it = &active_items[i];
                if it.x + it.width * 0.5 <= gutter_x {
                    left.push(i);
                } else {
                    right.push(i);
                }
            }
            vec![left, right]
        } else {
            vec![rem_indices]
        };

        let page_els = page_elements.entry(p).or_default();
        for (tbl_y, t) in tables_on_page {
            let table_box = t
                .item_indices
                .iter()
                .filter_map(|&i| active_items.get(i))
                .map(|it| bbox_top_left(it, page_h))
                .reduce(|a, b| {
                    let x0 = a.x.min(b.x);
                    let y0 = a.y.min(b.y);
                    let x1 = (a.x + a.w).max(b.x + b.w);
                    let y1 = (a.y + a.h).max(b.y + b.h);
                    BoxRect {
                        page: p,
                        x: x0,
                        y: y0,
                        w: x1 - x0,
                        h: y1 - y0,
                    }
                });
            let mut rows = Vec::with_capacity(t.cells.len());
            for row in t.cells {
                let ir_row = row
                    .into_iter()
                    .map(|c| (normalize_token_text(&c), table_box))
                    .collect();
                rows.push(ir_row);
            }
            page_els.push(PageElement::Table { rows, y_top: tbl_y });
        }

        for stream in streams {
            let lines = group_items_into_lines(&active_items, &stream, page_h);
            if lines.is_empty() {
                continue;
            }
            let stream_max_r = lines.iter().map(|l| l.x_right).fold(0.0f32, f32::max);
            let stream_min_l = lines.iter().map(|l| l.x_left).fold(page_w, f32::min);

            let mut cur: Option<(VisualLine, bool, bool)> = None;
            for line in lines {
                let is_heading = (line.avg_font_size >= body_font_size + 1.5 && line.text.len() < 140)
                    || (line.all_bold
                        && line.text.len() < 90
                        && !line.text.trim_end().ends_with('.'));
                let is_footnote = (line.avg_font_size <= body_font_size * 0.88
                    && line.y_top >= page_h * 0.55)
                    || (line.has_superscript_start
                        && line.avg_font_size <= body_font_size - 0.6
                        && line.y_top >= page_h * 0.55);

                let should_merge = if let Some((ref prev_line, prev_foot, prev_head)) = cur {
                    let vertical_gap = line.y_top - prev_line.y_bottom;
                    let line_close = vertical_gap <= prev_line.avg_font_size * 1.45;
                    let same_footnote = prev_foot == is_footnote;
                    let not_new_clause = !looks_like_clause_or_list_start(&line.text);
                    let prev_fills =
                        prev_line.x_right >= (stream_max_r - 75.0).max(stream_min_l + 150.0);
                    line_close
                        && !prev_head
                        && !is_heading
                        && same_footnote
                        && not_new_clause
                        && (prev_fills || ends_incomplete_clause(&prev_line.text))
                } else {
                    false
                };

                if should_merge {
                    if let Some((ref mut prev_line, _, _)) = cur {
                        prev_line.text = dehyphenate_or_space_join(&prev_line.text, &line.text);
                        prev_line.y_bottom = prev_line.y_bottom.max(line.y_bottom);
                        prev_line.x_left = prev_line.x_left.min(line.x_left);
                        prev_line.x_right = prev_line.x_right.max(line.x_right);
                        prev_line.items.extend(line.items);
                    }
                } else {
                    if let Some((finished, f_foot, f_head)) = cur.take() {
                        let bbox = union_item_boxes(&active_items, &finished.items, page_h);
                        page_els.push(PageElement::Para {
                            is_footnote: f_foot,
                            is_heading: f_head,
                            text: finished.text,
                            y_top: finished.y_top,
                            avg_font_size: finished.avg_font_size,
                            bold: finished.all_bold,
                            italic: finished.all_italic,
                            bbox,
                        });
                    }
                    cur = Some((line, is_footnote, is_heading));
                }
            }
            if let Some((finished, f_foot, f_head)) = cur.take() {
                let bbox = union_item_boxes(&active_items, &finished.items, page_h);
                page_els.push(PageElement::Para {
                    is_footnote: f_foot,
                    is_heading: f_head,
                    text: finished.text,
                    y_top: finished.y_top,
                    avg_font_size: finished.avg_font_size,
                    bold: finished.all_bold,
                    italic: finished.all_italic,
                    bbox,
                });
            }
        }

        if !multi_column_set.contains(&p) {
            page_els.sort_by(|a, b| {
                let ya = match a {
                    PageElement::Para { y_top, .. } => *y_top,
                    PageElement::Table { y_top, .. } => *y_top,
                };
                let yb = match b {
                    PageElement::Para { y_top, .. } => *y_top,
                    PageElement::Table { y_top, .. } => *y_top,
                };
                ya.total_cmp(&yb)
            });
        }
    }

    let mut body_blocks: Vec<IrBlock> = Vec::new();
    let mut footnote_blocks: Vec<IrBlock> = Vec::new();
    let mut last_body_para_end_page: Option<u32> = None;

    for (p, els) in page_elements {
        for el in els {
            match el {
                PageElement::Para {
                    is_footnote,
                    is_heading,
                    text,
                    y_top: _,
                    avg_font_size,
                    bold,
                    italic,
                    bbox,
                } => {
                    if is_footnote {
                        let id = footnote_blocks.len() as u32;
                        let tokens = make_tokens_for_text(
                            &text,
                            p,
                            bbox.as_ref(),
                            avg_font_size,
                            bold,
                            italic,
                            TokenSource::NativePdf,
                            1.0,
                        );
                        footnote_blocks.push(IrBlock {
                            id,
                            kind: BlockKind::Paragraph,
                            level: None,
                            cells: None,
                            tokens,
                            page: p,
                        });
                        continue;
                    }

                    // Cross-page body paragraph continuation
                    let mut joined_prev = false;
                    if !is_heading && !looks_like_clause_or_list_start(&text) {
                        if let Some(prev_block) = body_blocks.last_mut() {
                            if prev_block.kind == BlockKind::Paragraph
                                && last_body_para_end_page == Some(p.saturating_sub(1))
                            {
                                let prev_text: String = prev_block
                                    .tokens
                                    .iter()
                                    .map(|t| t.raw.as_str())
                                    .collect::<Vec<_>>()
                                    .join(" ");
                                if !ends_hard_sentence(&prev_text) {
                                    let extra = make_tokens_for_text(
                                        &text,
                                        p,
                                        bbox.as_ref(),
                                        avg_font_size,
                                        bold,
                                        italic,
                                        TokenSource::NativePdf,
                                        1.0,
                                    );
                                    prev_block.tokens.extend(extra);
                                    last_body_para_end_page = Some(p);
                                    joined_prev = true;
                                }
                            }
                        }
                    }

                    if !joined_prev {
                        let id = body_blocks.len() as u32;
                        let tokens = make_tokens_for_text(
                            &text,
                            p,
                            bbox.as_ref(),
                            avg_font_size,
                            bold,
                            italic,
                            TokenSource::NativePdf,
                            1.0,
                        );
                        let (kind, level) = if is_heading {
                            (BlockKind::Heading, Some(1))
                        } else {
                            (BlockKind::Paragraph, None)
                        };
                        body_blocks.push(IrBlock {
                            id,
                            kind,
                            level,
                            cells: None,
                            tokens,
                            page: p,
                        });
                        last_body_para_end_page = Some(p);
                    }
                }
                PageElement::Table { rows, y_top: _ } => {
                    for row in rows {
                        let id = body_blocks.len() as u32;
                        let mut cells: Vec<Vec<IrToken>> = Vec::with_capacity(row.len());
                        let mut row_tokens: Vec<IrToken> = Vec::new();
                        for (cell_text, cell_box) in row {
                            let ctoks = make_tokens_for_text(
                                &cell_text,
                                p,
                                cell_box.as_ref(),
                                body_font_size,
                                false,
                                false,
                                TokenSource::NativePdf,
                                1.0,
                            );
                            row_tokens.extend(ctoks.clone());
                            cells.push(ctoks);
                        }
                        body_blocks.push(IrBlock {
                            id,
                            kind: BlockKind::TableRow,
                            level: None,
                            cells: Some(cells),
                            tokens: row_tokens,
                            page: p,
                        });
                    }
                    last_body_para_end_page = None;
                }
            }
        }
    }

    let raw_tokens: u32 = body_blocks
        .iter()
        .chain(footnote_blocks.iter())
        .map(|b| b.tokens.len() as u32)
        .sum();

    Ok(PdfAnalysis {
        doc: CanonicalDoc {
            source_kind: DocKind::Pdf,
            page_count: proc.page_count,
            body_blocks,
            footnote_blocks,
            stripped_margins,
            raw_tokens,
        },
        pages_needing_ocr,
        visual_fingerprints: lopdf_scan.visual_fingerprints,
        has_tr3_pages,
        table_pages: table_page_set.into_iter().collect(),
        multi_column_pages: multi_column_set.into_iter().collect(),
    })
}

fn union_item_boxes(page_items: &[TextItem], idxs: &[usize], page_h: f32) -> Option<BoxRect> {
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

#[cfg(test)]
mod tests {
    use super::{detect_column_gutter, Sha256};
    use pdf_inspector::types::ItemType;
    use pdf_inspector::TextItem;

    fn make_item(text: &str, x: f32, y: f32, width: f32) -> TextItem {
        TextItem {
            text: text.to_string(),
            x,
            y,
            width,
            height: 10.0,
            rotation: 0.0,
            advance_known: true,
            font: "Helvetica".to_string(),
            font_tag: "F1".to_string(),
            legacy_symbol_rewrite: false,
            font_size: 10.0,
            page: 1,
            is_bold: false,
            is_italic: false,
            font_weight: None,
            bold_source: None,
            fixed_pitch: None,
            fill_color: None,
            stroke_color: None,
            render_mode: Some(0),
            is_underline: false,
            is_strikeout: false,
            layout_strikeout: false,
            item_type: ItemType::Text,
            mcid: None,
            baseline_shift: 0.0,
        }
    }

    #[test]
    fn sha256_matches_nist_vectors() {
        let h_empty = Sha256::new().finalize_hex();
        assert_eq!(
            h_empty,
            "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855"
        );
        let mut h_abc = Sha256::new();
        h_abc.update(b"abc");
        assert_eq!(
            h_abc.finalize_hex(),
            "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
        );
    }

    #[test]
    fn detect_column_gutter_handles_overlap_3_crossing_2_without_underflow() {
        // 4 left bands (700, 680, 660, 640), 4 right bands (700, 680, 660, 600) => overlap_bands = 3.
        // Plus 2 centered items spanning [200..410] so every x in [208..404] has crossing = 2.
        let items = vec![
            make_item("L1", 72.0, 700.0, 120.0),
            make_item("L2", 72.0, 680.0, 120.0),
            make_item("L3", 72.0, 660.0, 120.0),
            make_item("L4", 72.0, 640.0, 120.0),
            make_item("R1", 415.0, 700.0, 120.0),
            make_item("R2", 415.0, 680.0, 120.0),
            make_item("R3", 415.0, 660.0, 120.0),
            make_item("R4", 415.0, 600.0, 120.0),
            make_item("C1", 200.0, 740.0, 210.0),
            make_item("C2", 200.0, 720.0, 210.0),
            make_item("L5", 72.0, 580.0, 100.0),
            make_item("R5", 415.0, 560.0, 100.0),
        ];
        let idx: Vec<usize> = (0..items.len()).collect();
        let gutter = detect_column_gutter(&items, &idx, 612.0);
        assert!(gutter.is_some(), "expected gutter even with negative signed score 3*10 - 2*20 = -10");

        // Second check: clean crossing=0 candidate around x=280 (score 30) must outscore
        // crossing=2 candidate around x=328 (score -10, not wrapped usize::MAX-9).
        let items_compare = vec![
            make_item("L1", 72.0, 700.0, 120.0),
            make_item("L2", 72.0, 680.0, 120.0),
            make_item("L3", 72.0, 660.0, 120.0),
            make_item("L4", 72.0, 640.0, 120.0),
            make_item("R1", 350.0, 700.0, 120.0),
            make_item("R2", 350.0, 680.0, 120.0),
            make_item("R3", 350.0, 660.0, 120.0),
            make_item("R4", 350.0, 600.0, 120.0),
            make_item("C1", 322.0, 740.0, 16.0),
            make_item("C2", 322.0, 720.0, 16.0),
            make_item("L5", 72.0, 580.0, 100.0),
            make_item("R5", 350.0, 560.0, 100.0),
        ];
        let idx2: Vec<usize> = (0..items_compare.len()).collect();
        let best_gutter = detect_column_gutter(&items_compare, &idx2, 612.0).expect("gutter");
        assert!(
            best_gutter < 315.0,
            "clean crossing=0 gutter (<315) must beat crossing=2 (~328), got {best_gutter}"
        );
    }
}
