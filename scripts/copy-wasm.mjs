// Copies the docxodus WebAssembly runtime into public/wasm/_framework/,
// copies ONLY the single-binary SIMD threaded ONNX Runtime Web WASM runtime
// (ort-wasm-simd-threaded.wasm + .mjs) into public/ocr-wasm/, AND stages the
// tracked Rust PDF core WASM binary (src/producer/pdf-wasm/) into public/pdf-wasm/.
// All three directories under public/ are git-ignored and reproducible on build.
//
// IMPORTANT: Forbidden variants (.jsep.wasm ~29 MB, .asyncify.wasm ~28 MB) are
// NEVER copied because Cloudflare Workers caps every static asset below 25 MiB.
import { cpSync, existsSync, mkdirSync, rmSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const source = join(root, 'node_modules', 'docxodus', 'dist', 'wasm', '_framework');
const target = join(root, 'public', 'wasm', '_framework');

if (!existsSync(source)) {
  console.error(`copy-wasm: ${source} not found. Run "npm install" first.`);
  process.exit(1);
}
rmSync(target, { recursive: true, force: true });
mkdirSync(target, { recursive: true });
// Skip the pre-compressed .br/.gz twins: the web host compresses on the fly.
cpSync(source, target, { recursive: true, filter: (path) => !/\.(br|gz)$/.test(path) });
console.log('copy-wasm: engine runtime copied to public/wasm/_framework');

const ortDist = join(root, 'node_modules', 'onnxruntime-web', 'dist');
const ocrTarget = join(root, 'public', 'ocr-wasm');
const ortAllowedFiles = ['ort-wasm-simd-threaded.wasm', 'ort-wasm-simd-threaded.mjs'];

for (const name of ortAllowedFiles) {
  const srcFile = join(ortDist, name);
  if (!existsSync(srcFile)) {
    console.error(`copy-wasm: ${srcFile} not found. Run "npm install onnxruntime-web" first.`);
    process.exit(1);
  }
}

rmSync(ocrTarget, { recursive: true, force: true });
mkdirSync(ocrTarget, { recursive: true });
for (const name of ortAllowedFiles) {
  cpSync(join(ortDist, name), join(ocrTarget, name));
}
console.log('copy-wasm: ORT SIMD WASM runtime copied to public/ocr-wasm (excluding >25 MiB jsep/asyncify variants)');

const pdfWasmSource = join(root, 'src', 'producer', 'pdf-wasm', 'pdf_compare_wasm_bg.wasm');
const pdfWasmTarget = join(root, 'public', 'pdf-wasm');
if (!existsSync(pdfWasmSource)) {
  console.error(`copy-wasm: ${pdfWasmSource} not found. Run "npm run build:pdf-wasm" first.`);
  process.exit(1);
}
rmSync(pdfWasmTarget, { recursive: true, force: true });
mkdirSync(pdfWasmTarget, { recursive: true });
cpSync(pdfWasmSource, join(pdfWasmTarget, 'pdf_compare_wasm_bg.wasm'));
console.log('copy-wasm: Rust PDF core WASM copied to public/pdf-wasm');

const docxWasmSource = join(root, 'src', 'producer', 'docx-wasm', 'docx_compare_wasm_bg.wasm');
const docxWasmTarget = join(root, 'public', 'docx-wasm');
if (!existsSync(docxWasmSource)) {
  console.error(`copy-wasm: ${docxWasmSource} not found. Run "npm run build:docx-wasm" first.`);
  process.exit(1);
}
rmSync(docxWasmTarget, { recursive: true, force: true });
mkdirSync(docxWasmTarget, { recursive: true });
cpSync(docxWasmSource, join(docxWasmTarget, 'docx_compare_wasm_bg.wasm'));
console.log('copy-wasm: Rust Word core WASM copied to public/docx-wasm');

