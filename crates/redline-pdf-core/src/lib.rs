pub mod ir;
pub mod pdf_extract;

use crate::ir::{
    CanonicalDoc, DiffCounts, OcrPageInput, PdfAnalysis, PdfCompareOutput,
};
use wasm_bindgen::prelude::*;

#[wasm_bindgen(start)]
pub fn init_panic_hook() {
    #[cfg(target_arch = "wasm32")]
    console_error_panic_hook::set_once();
}

pub fn analyze_pdf_bytes(bytes: &[u8]) -> Result<PdfAnalysis, String> {
    pdf_extract::analyze_pdf(bytes)
}

pub fn compare_docs_json(
    orig_json: &str,
    mod_json: &str,
    orig_ocr_json: Option<&str>,
    mod_ocr_json: Option<&str>,
) -> Result<PdfCompareOutput, String> {
    let orig: CanonicalDoc =
        serde_json::from_str(orig_json).map_err(|e| format!("invalid orig_json: {e}"))?;
    let modified: CanonicalDoc =
        serde_json::from_str(mod_json).map_err(|e| format!("invalid mod_json: {e}"))?;

    if let Some(s) = orig_ocr_json {
        if !s.trim().is_empty() {
            let _pages: Vec<OcrPageInput> =
                serde_json::from_str(s).map_err(|e| format!("invalid orig_ocr_json: {e}"))?;
        }
    }
    if let Some(s) = mod_ocr_json {
        if !s.trim().is_empty() {
            let _pages: Vec<OcrPageInput> =
                serde_json::from_str(s).map_err(|e| format!("invalid mod_ocr_json: {e}"))?;
        }
    }

    Ok(PdfCompareOutput {
        orig_tokens: orig.raw_tokens,
        mod_tokens: modified.raw_tokens,
        body_hunks: Vec::new(),
        footnote_hunks: Vec::new(),
        counts: DiffCounts::default(),
        page_map: Vec::new(),
        body_blocks: Vec::new(),
        footnote_blocks: Vec::new(),
    })
}

#[wasm_bindgen]
pub fn analyze_pdf(bytes: &[u8]) -> Result<String, JsValue> {
    let analysis = analyze_pdf_bytes(bytes).map_err(|e| JsValue::from_str(&e))?;
    serde_json::to_string(&analysis).map_err(|e| JsValue::from_str(&e.to_string()))
}

#[wasm_bindgen]
pub fn compare_docs(
    orig_json: &str,
    mod_json: &str,
    orig_ocr_json: Option<String>,
    mod_ocr_json: Option<String>,
) -> Result<String, JsValue> {
    let result = compare_docs_json(
        orig_json,
        mod_json,
        orig_ocr_json.as_deref(),
        mod_ocr_json.as_deref(),
    )
    .map_err(|e| JsValue::from_str(&e))?;
    serde_json::to_string(&result).map_err(|e| JsValue::from_str(&e.to_string()))
}
