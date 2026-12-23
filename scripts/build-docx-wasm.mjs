import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const MAX_ASSET_BYTES = 26_214_400; // Strictly < 25 MiB (Cloudflare Workers static asset cap)

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const crateManifest = join(root, 'crates', 'redline-docx-core', 'Cargo.toml');
const wasmTargetPath = join(
  root,
  'crates',
  'redline-docx-core',
  'target',
  'wasm32-unknown-unknown',
  'release',
  'redline_docx_core.wasm',
);
const jsOutDir = join(root, 'src', 'producer', 'docx-wasm');
const wasmPublicDir = join(root, 'public', 'docx-wasm');

execFileSync(
  'cargo',
  ['build', '--locked', '--target', 'wasm32-unknown-unknown', '--release', '--manifest-path', crateManifest],
  { cwd: root, stdio: 'inherit' },
);

const localBindgen = join(homedir(), '.local', 'bin', 'wasm-bindgen');
const bindgenCmd = existsSync(localBindgen) ? localBindgen : 'wasm-bindgen';

const tempDir = mkdtempSync(join(tmpdir(), 'redline-docx-wasm-'));
try {
  execFileSync(
    bindgenCmd,
    [
      '--target',
      'web',
      '--out-name',
      'docx_compare_wasm',
      '--omit-default-module-path',
      '--out-dir',
      tempDir,
      wasmTargetPath,
    ],
    { cwd: root, stdio: 'inherit' },
  );

  const builtWasm = join(tempDir, 'docx_compare_wasm_bg.wasm');
  const builtJs = join(tempDir, 'docx_compare_wasm.js');
  const builtDts = join(tempDir, 'docx_compare_wasm.d.ts');

  const wasmSize = statSync(builtWasm).size;
  if (wasmSize >= MAX_ASSET_BYTES) {
    throw new Error(
      `docx_compare_wasm_bg.wasm is ${wasmSize} bytes (>= ${MAX_ASSET_BYTES} bytes / 25 MiB limit)`,
    );
  }

  let jsSource = readFileSync(builtJs, 'utf8');
  // Defense-in-depth (and independence.test.ts): strip any new URL(..., import.meta.url) fallback.
  jsSource = jsSource.replace(
    /module_or_path\s*=\s*new\s+URL\s*\([^)]*import\.meta\.url[^)]*\)\s*;?/g,
    "throw new Error('Pass wasm module_or_path explicitly');",
  );
  if (!jsSource.includes("Pass wasm module_or_path explicitly")) {
    jsSource = jsSource.replace(
      /(async function __wbg_init_once\(module_or_path\)[\s\S]*?)(const imports = __wbg_get_imports\(\);)/,
      "$1if (typeof module_or_path === 'undefined') throw new Error('Pass wasm module_or_path explicitly');\n    $2",
    );
  }
  if (/new\s+URL\s*\([^)]*import\.meta\.url/.test(jsSource) || jsSource.includes('import.meta.url')) {
    throw new Error('docx_compare_wasm.js still contains import.meta.url');
  }

  jsSource = jsSource
    .replaceAll(' + 4 * 0, true)', ', true)')
    .replaceAll(' + 4 * 0, ptr1, true)', ', ptr1, true)')
    .replace('let wasmModule, wasmInstance, wasm;', 'let wasm;')
    .replace('function __wbg_finalize_init(instance, module)', 'function __wbg_finalize_init(instance, _module)')
    .replace('    wasmInstance = instance;\n', '')
    .replace('    wasmModule = module;\n', '');

  mkdirSync(jsOutDir, { recursive: true });
  mkdirSync(wasmPublicDir, { recursive: true });

  writeFileSync(join(jsOutDir, 'docx_compare_wasm.js'), jsSource, 'utf8');
  copyFileSync(builtDts, join(jsOutDir, 'docx_compare_wasm.d.ts'));
  copyFileSync(builtWasm, join(jsOutDir, 'docx_compare_wasm_bg.wasm'));
  copyFileSync(builtWasm, join(wasmPublicDir, 'docx_compare_wasm_bg.wasm'));

  console.log(
    `build-docx-wasm: wrote src/producer/docx-wasm/ (${wasmSize} B, ${(wasmSize / (1024 * 1024)).toFixed(2)} MiB) and staged public/docx-wasm/`,
  );
} finally {
  rmSync(tempDir, { recursive: true, force: true });
}
