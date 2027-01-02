pub mod accept;
pub mod diff;
pub mod numbering;
pub mod package;
pub mod render_html;
pub mod styles;
pub mod xml_tree;

use crate::accept::{accept_tracked_changes_bytes, has_tracked_changes_bytes};
use crate::package::DocxPackage;
use serde::Deserialize;
use wasm_bindgen::prelude::*;

#[wasm_bindgen(start)]
pub fn init_panic_hook() {
    #[cfg(target_arch = "wasm32")]
    console_error_panic_hook::set_once();
}

#[derive(Debug, Default, Deserialize)]
pub struct CompareOptions {
    #[serde(default)]
    pub date: Option<String>,
}

pub fn roundtrip_docx_bytes(bytes: &[u8]) -> Result<Vec<u8>, String> {
    let mut pkg = DocxPackage::from_bytes(bytes)?;
    pkg.normalize_all_xml_space()?;
    pkg.to_bytes()
}

pub fn compare_docx_bytes(
    original: &[u8],
    modified: &[u8],
    options: Option<&CompareOptions>,
) -> Result<Vec<u8>, String> {
    diff::compare_docx(original, modified, options)
}

pub fn render_docx_to_html_bytes(docx: &[u8]) -> Result<String, String> {
    render_html::render_docx_to_html_bytes(docx)
}

#[wasm_bindgen]
pub fn roundtrip_docx(docx: &[u8]) -> Result<Vec<u8>, JsValue> {
    roundtrip_docx_bytes(docx).map_err(|e| JsValue::from_str(&e))
}

#[wasm_bindgen]
pub fn has_tracked_changes(docx: &[u8]) -> Result<bool, JsValue> {
    has_tracked_changes_bytes(docx).map_err(|e| JsValue::from_str(&e))
}

#[wasm_bindgen]
pub fn accept_tracked_changes(docx: &[u8]) -> Result<Vec<u8>, JsValue> {
    accept_tracked_changes_bytes(docx).map_err(|e| JsValue::from_str(&e))
}

#[wasm_bindgen]
pub fn compare_docx(
    original: &[u8],
    modified: &[u8],
    options_json: Option<String>,
) -> Result<Vec<u8>, JsValue> {
    let opts: Option<CompareOptions> = match options_json.as_deref() {
        Some(s) if !s.trim().is_empty() => {
            Some(serde_json::from_str(s).map_err(|e| JsValue::from_str(&format!("invalid options_json: {e}")))?)
        }
        _ => None,
    };
    compare_docx_bytes(original, modified, opts.as_ref()).map_err(|e| JsValue::from_str(&e))
}

#[wasm_bindgen]
pub fn render_docx_to_html(docx: &[u8]) -> Result<String, JsValue> {
    render_docx_to_html_bytes(docx).map_err(|e| JsValue::from_str(&e))
}
