use crate::ir::{
    is_standalone_page_number, make_tokens_for_text_with_font, normalize_margin_signature,
    normalize_pdf_font_family, normalize_token_text, BlockKind, BoxRect, CanonicalDoc, DocKind,
    DocTypography, IrBlock, IrToken, OcrPageNeed, OcrReason, PageFingerprint, PdfAnalysis,
    TextAlign, TokenSource,
};
use crate::layout_reconstruct::{
    bbox_top_left, dehyphenate_or_space_join, ends_hard_sentence, ends_incomplete_clause,
    extract_borderless_two_col_definition_rows, extract_lower_third_footnote_rules,
    group_items_into_lines, is_footnote_line, line_to_span_from_items,
    looks_like_clause_or_list_start, looks_like_definition_start,
    starts_with_footnote_digit_marker, tokenize_line_spans, LineSpan, VisualLine,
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
        let mut right_min_x_by_band: HashMap<i32, f32> = HashMap::new();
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
                right_min_x_by_band
                    .entry(y_band)
                    .and_modify(|m| *m = m.min(x0))
                    .or_insert(x0);
            } else {
                crossing += 1;
            }
        }
        let overlap_bands: Vec<i32> = left_ys.intersection(&right_ys).copied().collect();
        let overlap_count = overlap_bands.len();
        let max_side_bands = left_ys.len().max(right_ys.len());
        if overlap_count >= 3
            && left_ys.len() >= 4
            && right_ys.len() >= 4
            && crossing <= 2
            && overlap_count * 10 >= max_side_bands * 3
        {
            let right_starts: Vec<f32> = overlap_bands
                .iter()
                .filter_map(|b| right_min_x_by_band.get(b).copied())
                .collect();
            let aligned_right = right_starts
                .iter()
                .map(|&anchor| {
                    right_starts
                        .iter()
                        .filter(|&&rx| (rx - anchor).abs() <= 14.0)
                        .count()
                })
                .max()
                .unwrap_or(0);
            if aligned_right >= 3 && aligned_right * 10 >= overlap_count * 7 {
                let score = (overlap_count as isize) * 10 - (crossing as isize) * 20;
                if best.map(|(_, bs)| score > bs).unwrap_or(true) {
                    best = Some((x, score));
                }
            }
        }
        x += step;
    }
    best.map(|(x, _)| x)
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

    let mut table_page_set: BTreeSet<u32> = BTreeSet::new();
    let mut multi_column_set: BTreeSet<u32> = BTreeSet::new();

    // Compute document-wide typography (page size, font family, margins, line height) from non-margin digital content.
    let doc_typography = {
        let mut size_counts: HashMap<(i32, i32), usize> = HashMap::new();
        for p in 1..=proc.page_count {
            if ocr_page_set.contains(&p) || items_by_page.get(&p).is_none() {
                continue;
            }
            if let Some(&(w, h)) = page_sizes.get((p - 1) as usize) {
                *size_counts
                    .entry((w.round() as i32, h.round() as i32))
                    .or_insert(0) += 1;
            }
        }
        let (page_width_pt, page_height_pt) = size_counts
            .into_iter()
            .max_by_key(|&(_, cnt)| cnt)
            .map(|((w, h), _)| ((w as f32).max(200.0), (h as f32).max(200.0)))
            .unwrap_or_else(|| page_sizes.first().copied().unwrap_or((612.0, 792.0)));

        let mut fam_weights: HashMap<String, usize> = HashMap::new();
        let mut body_fs_samples: Vec<f32> = Vec::new();
        let mut left_margin_samples: Vec<f32> = Vec::new();
        let mut right_margin_samples: Vec<f32> = Vec::new();
        let mut top_margin_samples: Vec<f32> = Vec::new();
        let mut bottom_margin_samples: Vec<f32> = Vec::new();
        let mut line_step_samples: Vec<f32> = Vec::new();

        for p in 1..=proc.page_count {
            if ocr_page_set.contains(&p) {
                continue;
            }
            let Some(pitems) = items_by_page.get(&p) else {
                continue;
            };
            let (pw, ph) = page_sizes
                .get((p - 1) as usize)
                .copied()
                .unwrap_or((page_width_pt, page_height_pt));
            let active_idx: Vec<usize> = (0..pitems.len())
                .filter(|i| !stripped_item_keys.contains(&(p, *i)))
                .collect();
            for &i in &active_idx {
                let it = &pitems[i];
                let chs = it.text.trim().chars().count();
                if chs == 0 {
                    continue;
                }
                if it.font_size >= 6.0 && it.font_size <= 36.0 {
                    let norm_fam = normalize_pdf_font_family(&it.font);
                    *fam_weights.entry(norm_fam).or_insert(0) += chs;
                    body_fs_samples.push(it.font_size);
                }
            }
            let plines = group_items_into_lines(pitems, &active_idx, ph);
            if let Some(first) = plines.first() {
                if first.y_top >= 18.0 && first.y_top <= 144.0 {
                    top_margin_samples.push(first.y_top);
                }
            }
            if let Some(last) = plines.last() {
                if last.y_bottom >= ph * 0.72 {
                    let bm = (ph - last.y_bottom).max(0.0);
                    if bm <= 144.0 {
                        bottom_margin_samples.push(bm);
                    }
                }
            }
            for l in &plines {
                let lw = l.x_right - l.x_left;
                if lw >= pw * 0.25 && l.x_left <= pw * 0.28 {
                    left_margin_samples.push(l.x_left);
                }
                if lw >= pw * 0.35 && l.x_right >= pw * 0.68 {
                    right_margin_samples.push((pw - l.x_right).max(0.0));
                }
            }
            for win in plines.windows(2) {
                let gap = win[1].y_top - win[0].y_bottom;
                let step = win[1].y_top - win[0].y_top;
                if gap >= -2.0 && gap <= body_font_size * 0.65 && step >= 6.0 && step <= 32.0 {
                    line_step_samples.push(step);
                }
            }
        }

        let pct = |vals: &mut Vec<f32>, p_frac: f32, fallback: f32| -> f32 {
            if vals.is_empty() {
                return fallback;
            }
            vals.sort_by(|a, b| a.total_cmp(b));
            let idx = ((vals.len() - 1) as f32 * p_frac).round() as usize;
            vals[idx.min(vals.len() - 1)]
        };

        let body_font_family = fam_weights
            .into_iter()
            .max_by_key(|&(_, w)| w)
            .map(|(f, _)| f)
            .unwrap_or_else(|| "Times New Roman".to_string());
        let body_font_size_pt = if !body_fs_samples.is_empty() {
            let raw = pct(&mut body_fs_samples, 0.5, body_font_size);
            ((raw * 2.0).round() / 2.0).clamp(7.0, 28.0)
        } else {
            body_font_size.clamp(7.0, 28.0)
        };
        let margin_left_pt = pct(&mut left_margin_samples, 0.10, 72.0).clamp(36.0, 120.0);
        let margin_right_pt = pct(&mut right_margin_samples, 0.10, 72.0).clamp(36.0, 120.0);
        let margin_top_pt = pct(&mut top_margin_samples, 0.50, 72.0).clamp(36.0, 108.0);
        let margin_bottom_pt = pct(&mut bottom_margin_samples, 0.50, 72.0).clamp(36.0, 108.0);
        let body_line_height_pt = if !line_step_samples.is_empty() {
            pct(&mut line_step_samples, 0.50, body_font_size_pt * 1.3)
                .clamp(body_font_size_pt * 1.12, body_font_size_pt * 1.85)
        } else {
            (body_font_size_pt * 1.32).clamp(9.0, 36.0)
        };

        DocTypography {
            page_width_pt,
            page_height_pt,
            margin_left_pt,
            margin_right_pt,
            margin_top_pt,
            margin_bottom_pt,
            body_font_family,
            body_font_size_pt,
            body_line_height_pt,
        }
    };

    #[derive(Debug)]
    enum TableCellSource {
        Text { text: String, bbox: Option<BoxRect> },
        Spans(Vec<LineSpan>),
    }

    #[derive(Debug)]
    enum PageElement {
        Para {
            is_footnote: bool,
            is_heading: bool,
            heading_level: Option<u8>,
            text: String,
            y_top: f32,
            y_bottom: f32,
            spans: Vec<LineSpan>,
            align: TextAlign,
            indent_left_pt: f32,
            first_line_indent_pt: f32,
            space_before_pt: f32,
            space_after_pt: f32,
            line_height_pt: f32,
            font_size_pt: Option<f32>,
        },
        Table {
            rows: Vec<Vec<TableCellSource>>,
            y_top: f32,
            y_bottom: f32,
        },
    }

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
        let mut tables_on_page: Vec<(f32, f32, Table)> = Vec::new();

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
                    let y_bottom = t
                        .item_indices
                        .iter()
                        .filter_map(|&i| active_items.get(i))
                        .map(|it| {
                            let b = bbox_top_left(it, page_h);
                            b.y + b.h
                        })
                        .fold(y_top, f32::max);
                    tables_on_page.push((y_top, y_bottom, t));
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
                        let y_bottom = t
                            .item_indices
                            .iter()
                            .filter_map(|&i| active_items.get(i))
                            .map(|it| {
                                let b = bbox_top_left(it, page_h);
                                b.y + b.h
                            })
                            .fold(y_top, f32::max);
                        tables_on_page.push((y_top, y_bottom, t));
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
                            let y_bottom = t
                                .item_indices
                                .iter()
                                .filter_map(|&i| active_items.get(i))
                                .map(|it| {
                                    let b = bbox_top_left(it, page_h);
                                    b.y + b.h
                                })
                                .fold(y_top, f32::max);
                            tables_on_page.push((y_top, y_bottom, t));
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
                for mut t in detect_tables(&rem_items, doc_typography.body_font_size_pt, false) {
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
                            let y_bottom = t
                                .item_indices
                                .iter()
                                .filter_map(|&i| active_items.get(i))
                                .map(|it| {
                                    let b = bbox_top_left(it, page_h);
                                    b.y + b.h
                                })
                                .fold(y_top, f32::max);
                            tables_on_page.push((y_top, y_bottom, t));
                        }
                    }
                }
            }
        }

        // 5. Borderless two-column definitions detector BEFORE detect_column_gutter
        let pre_def_rem: Vec<usize> = (0..active_items.len())
            .filter(|i| !consumed_active.contains(i))
            .collect();
        let borderless_defs =
            extract_borderless_two_col_definition_rows(&active_items, &pre_def_rem, page_w, page_h);
        for btbl in &borderless_defs {
            for &i in &btbl.consumed_indices {
                consumed_active.insert(i);
            }
        }

        if !tables_on_page.is_empty() || !borderless_defs.is_empty() {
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
        for (tbl_y, tbl_yb, t) in tables_on_page {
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
                    .map(|c| TableCellSource::Text {
                        text: normalize_token_text(&c),
                        bbox: table_box,
                    })
                    .collect();
                rows.push(ir_row);
            }
            page_els.push(PageElement::Table {
                rows,
                y_top: tbl_y,
                y_bottom: tbl_yb,
            });
        }
        for btbl in borderless_defs {
            let mut yb = btbl.y_top;
            for r in &btbl.rows {
                for s in r.left_lines.iter().chain(r.right_lines.iter()) {
                    yb = yb.max(s.bbox.y + s.bbox.h);
                }
            }
            let rows = btbl
                .rows
                .into_iter()
                .map(|r| {
                    vec![
                        TableCellSource::Spans(r.left_lines),
                        TableCellSource::Spans(r.right_lines),
                    ]
                })
                .collect();
            page_els.push(PageElement::Table {
                rows,
                y_top: btbl.y_top,
                y_bottom: yb,
            });
        }

        let geom_ref = lopdf_scan.page_geoms.get(&p);
        let geom_lines: &[PdfLine] = geom_ref.map(|g| g.lines.as_slice()).unwrap_or(&[]);
        let geom_rects: &[PdfRect] = geom_ref.map(|g| g.rects.as_slice()).unwrap_or(&[]);
        let body_fs = doc_typography.body_font_size_pt;

        for (stream_idx, stream) in streams.into_iter().enumerate() {
            let lines = group_items_into_lines(&active_items, &stream, page_h);
            if lines.is_empty() {
                continue;
            }
            let stream_max_r = lines.iter().map(|l| l.x_right).fold(0.0f32, f32::max);
            let stream_min_l = lines.iter().map(|l| l.x_left).fold(page_w, f32::min);
            let foot_rules = extract_lower_third_footnote_rules(
                geom_lines,
                geom_rects,
                page_w,
                page_h,
                stream_min_l,
                stream_max_r,
                is_multi_col.is_some(),
            );

            let ref_left = if stream_idx == 0 {
                doc_typography.margin_left_pt
            } else {
                stream_min_l
            };
            let ref_right_edge = if is_multi_col.is_some() && stream_idx == 0 {
                stream_max_r
            } else {
                page_w - doc_typography.margin_right_pt
            };
            let ref_avail_w = (ref_right_edge - ref_left).max(120.0);
            let ref_center = (ref_left + ref_right_edge) * 0.5;
            let fill_threshold = (ref_right_edge - 75.0)
                .min(stream_max_r - 75.0)
                .max(stream_min_l + 150.0);

            // Dynamic median intra-paragraph vertical gap on this stream
            let mut tight_gaps: Vec<f32> = Vec::new();
            let mut wider_gaps: Vec<f32> = Vec::new();
            for win in lines.windows(2) {
                let gap = win[1].y_top - win[0].y_bottom;
                if gap >= -2.0 && gap <= body_fs * 0.65 {
                    tight_gaps.push(gap.max(0.0));
                } else if gap > body_fs * 0.65
                    && gap <= body_fs * 1.35
                    && win[0].x_right >= fill_threshold
                {
                    wider_gaps.push(gap);
                }
            }
            let chosen_gaps = if !tight_gaps.is_empty() {
                &mut tight_gaps
            } else {
                &mut wider_gaps
            };
            let median_intra_gap = if chosen_gaps.is_empty() {
                (body_fs * 0.25).clamp(1.5, 5.0)
            } else {
                chosen_gaps.sort_by(|a, b| a.total_cmp(b));
                chosen_gaps[chosen_gaps.len() / 2]
            };
            let para_break_gap = median_intra_gap + (body_fs * 0.35).max(3.0);

            let is_line_centered = |l: &VisualLine| -> bool {
                let w = l.x_right - l.x_left;
                let mid = (l.x_left + l.x_right) * 0.5;
                w < ref_avail_w * 0.85
                    && l.x_left > ref_left + 16.0
                    && ((mid - ref_center).abs() <= 14.0 || (mid - page_w * 0.5).abs() <= 14.0)
            };

            struct CurPara {
                last_line: VisualLine,
                y_top: f32,
                y_bottom: f32,
                text: String,
                is_footnote: bool,
                is_heading: bool,
                heading_level: Option<u8>,
                is_centered: bool,
                first_line_fs: f32,
                line_xs: Vec<(f32, f32)>,
                line_steps: Vec<f32>,
                spans: Vec<LineSpan>,
            }

            let finalize_cur = |finished: CurPara| -> PageElement {
                let centered = finished.line_xs.iter().all(|&(xl, xr)| {
                    let w = xr - xl;
                    let mid = (xl + xr) * 0.5;
                    w < ref_avail_w * 0.85
                        && xl > ref_left + 16.0
                        && ((mid - ref_center).abs() <= 14.0
                            || (mid - page_w * 0.5).abs() <= 14.0)
                });
                let right_aligned = !centered
                    && finished.line_xs.iter().all(|&(xl, xr)| {
                        (xr - xl) < ref_avail_w * 0.72
                            && xl > ref_left + 40.0
                            && (ref_right_edge - xr).abs() <= 8.0
                    });
                let max_line_w = finished
                    .line_xs
                    .iter()
                    .map(|&(xl, xr)| xr - xl)
                    .fold(0.0f32, f32::max);
                let justified = !centered
                    && !right_aligned
                    && finished.line_xs.len() >= 2
                    && max_line_w > ref_avail_w * 0.65
                    && finished.line_xs[..finished.line_xs.len() - 1]
                        .iter()
                        .all(|&(_, xr)| xr >= ref_right_edge - 8.0);

                let align = if centered {
                    TextAlign::Center
                } else if right_aligned {
                    TextAlign::Right
                } else if justified {
                    TextAlign::Justify
                } else {
                    TextAlign::Left
                };

                let (indent_left_pt, first_line_indent_pt) =
                    if centered || right_aligned || finished.line_xs.is_empty() {
                        (0.0, 0.0)
                    } else if finished.line_xs.len() == 1 {
                        (
                            ((finished.line_xs[0].0 - ref_left).max(0.0)).min(page_w * 0.65),
                            0.0,
                        )
                    } else {
                        let cont_x = finished.line_xs[1..]
                            .iter()
                            .map(|&(xl, _)| xl)
                            .fold(f32::MAX, f32::min);
                        let il = ((cont_x - ref_left).max(0.0)).min(page_w * 0.65);
                        let diff = finished.line_xs[0].0 - cont_x;
                        let fl = if diff.abs() < 4.0 {
                            0.0
                        } else {
                            diff.clamp(-72.0, 72.0)
                        };
                        (il, fl)
                    };

                let fs_pt = ((finished.first_line_fs * 2.0).round() / 2.0).clamp(6.0, 48.0);
                let mut steps = finished.line_steps;
                let line_height_pt = if !steps.is_empty() {
                    steps.sort_by(|a, b| a.total_cmp(b));
                    steps[steps.len() / 2].clamp(fs_pt * 1.12, fs_pt * 1.85)
                } else {
                    let ratio = (doc_typography.body_line_height_pt / body_fs).clamp(1.12, 1.85);
                    (fs_pt * ratio).clamp(fs_pt * 1.12, fs_pt * 1.85)
                };

                PageElement::Para {
                    is_footnote: finished.is_footnote,
                    is_heading: finished.is_heading,
                    heading_level: finished.heading_level,
                    text: finished.text,
                    y_top: finished.y_top,
                    y_bottom: finished.y_bottom,
                    spans: finished.spans,
                    align,
                    indent_left_pt,
                    first_line_indent_pt,
                    space_before_pt: 0.0,
                    space_after_pt: (line_height_pt * 0.55).clamp(4.0, 12.0),
                    line_height_pt,
                    font_size_pt: Some(fs_pt),
                }
            };

            let mut cur: Option<CurPara> = None;
            let mut in_footnote_zone = false;
            let mut prev_foot_bottom = 0.0f32;
            let mut prev_foot_fs = body_fs;

            for line in lines {
                let is_footnote = is_footnote_line(
                    line.y_top,
                    line.avg_font_size,
                    line.has_superscript_start,
                    &line.text,
                    body_fs,
                    page_h,
                    &foot_rules,
                    in_footnote_zone,
                    prev_foot_bottom,
                    prev_foot_fs,
                );
                if is_footnote {
                    in_footnote_zone = true;
                    prev_foot_bottom = line.y_bottom;
                    prev_foot_fs = line.avg_font_size;
                } else {
                    in_footnote_zone = false;
                }

                let trimmed_end = line.text.trim_end();
                let ends_sentence_punct = matches!(
                    trimmed_end.chars().last(),
                    Some('.' | ';' | ',')
                );
                let cur_centered = is_line_centered(&line);
                let (is_heading, heading_level) = if is_footnote {
                    (false, None)
                } else if line.avg_font_size >= body_fs + 1.5 && line.text.len() < 160 {
                    let lvl = if line.avg_font_size >= body_fs + 3.0 {
                        1
                    } else {
                        2
                    };
                    (true, Some(lvl))
                } else if line.all_bold && line.text.len() < 90 && !ends_sentence_punct {
                    (true, Some(3))
                } else {
                    (false, None)
                };

                let should_merge = if let Some(ref prev) = cur {
                    let vertical_gap = line.y_top - prev.last_line.y_bottom;
                    let line_close = vertical_gap <= para_break_gap;
                    let same_footnote = prev.is_footnote == is_footnote;
                    let new_foot_marker =
                        is_footnote && starts_with_footnote_digit_marker(&line.text);
                    let not_new_clause = !looks_like_clause_or_list_start(&line.text)
                        && !looks_like_definition_start(&line.text)
                        && !new_foot_marker;
                    let prev_fills = prev.last_line.x_right >= fill_threshold;
                    let outdented = line.x_left < prev.last_line.x_left - 18.0;
                    line_close
                        && !prev.is_heading
                        && !is_heading
                        && !prev.is_centered
                        && !cur_centered
                        && same_footnote
                        && not_new_clause
                        && !outdented
                        && (prev_fills || ends_incomplete_clause(&prev.last_line.text))
                } else {
                    false
                };

                let span = line_to_span_from_items(&line, &active_items, page_h);

                if should_merge {
                    if let Some(ref mut prev) = cur {
                        let step = line.y_top - prev.last_line.y_top;
                        if step > 4.0 && step < 48.0 {
                            prev.line_steps.push(step);
                        }
                        prev.spans.push(span);
                        prev.text = dehyphenate_or_space_join(&prev.text, &line.text);
                        prev.y_bottom = prev.y_bottom.max(line.y_bottom);
                        prev.line_xs.push((line.x_left, line.x_right));
                        prev.last_line = line;
                    }
                } else {
                    if let Some(finished) = cur.take() {
                        page_els.push(finalize_cur(finished));
                    }
                    let y_top = line.y_top;
                    let y_bottom = line.y_bottom;
                    let text = line.text.clone();
                    let first_line_fs = line.avg_font_size;
                    let lx = (line.x_left, line.x_right);
                    cur = Some(CurPara {
                        last_line: line,
                        y_top,
                        y_bottom,
                        text,
                        is_footnote,
                        is_heading,
                        heading_level,
                        is_centered: cur_centered,
                        first_line_fs,
                        line_xs: vec![lx],
                        line_steps: Vec::new(),
                        spans: vec![span],
                    });
                }
            }
            if let Some(finished) = cur.take() {
                page_els.push(finalize_cur(finished));
            }
        }

        if is_multi_col.is_none() {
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

            // Measure inter-paragraph spacing on single-column page cleanly into space_after_pt
            for idx in 0..page_els.len().saturating_sub(1) {
                let (cur_yb, cur_fn, cur_lh) = match &page_els[idx] {
                    PageElement::Para {
                        y_bottom,
                        is_footnote,
                        line_height_pt,
                        ..
                    } => (*y_bottom, *is_footnote, *line_height_pt),
                    PageElement::Table { y_bottom, .. } => {
                        (*y_bottom, false, doc_typography.body_line_height_pt)
                    }
                };
                let (nxt_yt, nxt_fn) = match &page_els[idx + 1] {
                    PageElement::Para {
                        y_top, is_footnote, ..
                    } => (*y_top, *is_footnote),
                    PageElement::Table { y_top, .. } => (*y_top, false),
                };
                if cur_fn == nxt_fn && nxt_yt >= cur_yb {
                    let gap = (nxt_yt - cur_yb).clamp(2.0, 24.0);
                    if let PageElement::Para { space_after_pt, .. } = &mut page_els[idx] {
                        *space_after_pt = gap.max((cur_lh * 0.25).min(6.0));
                    }
                }
            }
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
                    heading_level,
                    text,
                    y_top: _,
                    y_bottom: _,
                    spans,
                    align,
                    indent_left_pt,
                    first_line_indent_pt,
                    space_before_pt,
                    space_after_pt,
                    line_height_pt,
                    font_size_pt,
                } => {
                    if is_footnote {
                        let id = footnote_blocks.len() as u32;
                        let tokens = tokenize_line_spans(&spans, p, TokenSource::NativePdf);
                        footnote_blocks.push(IrBlock {
                            id,
                            kind: BlockKind::Paragraph,
                            level: None,
                            cells: None,
                            tokens,
                            page: p,
                            align,
                            indent_left_pt,
                            first_line_indent_pt,
                            space_before_pt,
                            space_after_pt,
                            line_height_pt,
                            font_size_pt,
                        });
                        continue;
                    }

                    // Cross-page body paragraph continuation
                    let mut joined_prev = false;
                    if !is_heading
                        && !looks_like_clause_or_list_start(&text)
                        && !looks_like_definition_start(&text)
                    {
                        if let Some(prev_block) = body_blocks.last_mut() {
                            if prev_block.kind == BlockKind::Paragraph
                                && prev_block.align == align
                                && (prev_block.indent_left_pt - indent_left_pt).abs() <= 40.0
                                && last_body_para_end_page == Some(p.saturating_sub(1))
                            {
                                let prev_text: String = prev_block
                                    .tokens
                                    .iter()
                                    .map(|t| t.raw.as_str())
                                    .collect::<Vec<_>>()
                                    .join(" ");
                                if !ends_hard_sentence(&prev_text) {
                                    let extra =
                                        tokenize_line_spans(&spans, p, TokenSource::NativePdf);
                                    prev_block.tokens.extend(extra);
                                    prev_block.space_after_pt = space_after_pt;
                                    last_body_para_end_page = Some(p);
                                    joined_prev = true;
                                }
                            }
                        }
                    }

                    if !joined_prev {
                        let id = body_blocks.len() as u32;
                        let tokens = tokenize_line_spans(&spans, p, TokenSource::NativePdf);
                        let (kind, level) = if is_heading {
                            (BlockKind::Heading, heading_level.or(Some(3)))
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
                            align,
                            indent_left_pt,
                            first_line_indent_pt,
                            space_before_pt,
                            space_after_pt,
                            line_height_pt,
                            font_size_pt,
                        });
                        last_body_para_end_page = Some(p);
                    }
                }
                PageElement::Table {
                    rows,
                    y_top: _,
                    y_bottom: _,
                } => {
                    for row in rows {
                        let id = body_blocks.len() as u32;
                        let mut cells: Vec<Vec<IrToken>> = Vec::with_capacity(row.len());
                        let mut row_tokens: Vec<IrToken> = Vec::new();
                        for cell_src in row {
                            let ctoks = match cell_src {
                                TableCellSource::Text { text, bbox } => {
                                    make_tokens_for_text_with_font(
                                        &text,
                                        p,
                                        bbox.as_ref(),
                                        doc_typography.body_font_size_pt,
                                        false,
                                        false,
                                        Some(&doc_typography.body_font_family),
                                        TokenSource::NativePdf,
                                        1.0,
                                    )
                                }
                                TableCellSource::Spans(cell_spans) => {
                                    tokenize_line_spans(&cell_spans, p, TokenSource::NativePdf)
                                }
                            };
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
                            align: TextAlign::Left,
                            indent_left_pt: 0.0,
                            first_line_indent_pt: 0.0,
                            space_before_pt: 0.0,
                            space_after_pt: 6.0,
                            line_height_pt: doc_typography.body_line_height_pt,
                            font_size_pt: Some(doc_typography.body_font_size_pt),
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
            typography: Some(doc_typography),
        },
        pages_needing_ocr,
        visual_fingerprints: lopdf_scan.visual_fingerprints,
        has_tr3_pages,
        table_pages: table_page_set.into_iter().collect(),
        multi_column_pages: multi_column_set.into_iter().collect(),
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
