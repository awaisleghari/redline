// Postbuild guard enforcing Cloudflare Workers' strict 25 MiB per-asset limit
// (26,214,400 bytes) and verifying forbidden >25 MiB ORT WASM variants never ship.
import { existsSync, readdirSync, statSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const MAX_ASSET_BYTES = 26_214_400; // 25 MiB

const FORBIDDEN_WASM_PATTERN = /\.(jsep|asyncify)\.wasm$/i;

function walkFiles(dir, out = []) {
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) walkFiles(full, out);
    else if (entry.isFile()) out.push(full);
  }
  return out;
}

export function checkAssetSizes(distDir, maxBytes = MAX_ASSET_BYTES) {
  if (!existsSync(distDir)) {
    throw new Error(`check-asset-sizes: build directory does not exist: ${distDir}`);
  }
  const files = walkFiles(distDir);
  if (files.length === 0) {
    throw new Error(`check-asset-sizes: no build files found inside ${distDir}`);
  }
  const errors = [];
  for (const file of files) {
    const rel = relative(distDir, file);
    if (FORBIDDEN_WASM_PATTERN.test(rel)) {
      errors.push(`forbidden >25 MiB ORT WASM variant in dist/: ${rel}`);
    }
    const { size } = statSync(file);
    if (size >= maxBytes) {
      errors.push(`${rel} is ${size} bytes (exceeds strict < ${maxBytes} B / 25 MiB cap)`);
    }
  }
  if (errors.length > 0) {
    throw new Error(`check-asset-sizes failed:\n- ${errors.join('\n- ')}`);
  }
  return files.length;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const root = join(dirname(fileURLToPath(import.meta.url)), '..');
  const targetDir = process.argv[2] ? resolve(process.argv[2]) : join(root, 'dist');
  try {
    const count = checkAssetSizes(targetDir);
    console.log(`check-asset-sizes: verified ${count} built files under 25 MiB (${MAX_ASSET_BYTES} B) in ${targetDir}`);
  } catch (err) {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  }
}
