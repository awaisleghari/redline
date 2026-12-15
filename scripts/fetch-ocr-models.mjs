// Stages the pinned Apache-2.0 PP-OCRv6 Small ONNX weights into public/ocr-models/v1/
// using a strict 3-tier lookup with mandatory SHA-256 verification:
//   Tier 1: Existing file in destDir (public/ocr-models/v1/)
//   Tier 2: REDLINE_OCR_MODELS_DIR -> cacheDir (.cache/ocr-models/) -> repo local dev corpus
//   Tier 3: Direct HTTPS fetch from pinned GreatV/oar-ocr v0.7.0 GitHub Release URLs
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');

export const OCR_MODEL_MANIFEST = [
  {
    name: 'pp-ocrv6_small_det.onnx',
    size: 9_880_512,
    sha256: 'd73e0058b7a8086bbd57f3d10b8bcd4ff95363f67e06e2762b5e814fe9c9410e',
    url: 'https://github.com/GreatV/oar-ocr/releases/download/v0.7.0/pp-ocrv6_small_det.onnx',
  },
  {
    name: 'pp-ocrv6_small_rec.onnx',
    size: 21_159_378,
    sha256: '5435fd747c9e0efe15a96d0b378d5bd157e9492ed8fd80edf08f30d02fa24634',
    url: 'https://github.com/GreatV/oar-ocr/releases/download/v0.7.0/pp-ocrv6_small_rec.onnx',
  },
  {
    name: 'ppocrv6_dict.txt',
    size: 74_947,
    sha256: 'b5f2bfe2bdd9448429e3e82b51c789775d9b42f2403d082b00662eb77e401c5d',
    url: 'https://github.com/GreatV/oar-ocr/releases/download/v0.7.0/ppocrv6_dict.txt',
  },
];

function sha256File(filePath) {
  return createHash('sha256').update(readFileSync(filePath)).digest('hex');
}

function sha256Bytes(bytes) {
  return createHash('sha256').update(bytes).digest('hex');
}

function writeAtomic(targetPath, dataOrSourcePath, isFilePath) {
  mkdirSync(dirname(targetPath), { recursive: true });
  const tmpPath = `${targetPath}.tmp-${process.pid}-${Date.now()}`;
  try {
    if (isFilePath) {
      copyFileSync(dataOrSourcePath, tmpPath);
    } else {
      writeFileSync(tmpPath, dataOrSourcePath);
    }
    renameSync(tmpPath, targetPath);
  } catch (err) {
    rmSync(tmpPath, { force: true });
    throw err;
  }
}

export async function stageOcrModels(options = {}) {
  const manifest = options.manifest ?? OCR_MODEL_MANIFEST;
  const destDir = options.destDir ?? join(root, 'public', 'ocr-models', 'v1');
  const cacheDir = options.cacheDir ?? join(root, '.cache', 'ocr-models');
  const sourceDir = 'sourceDir' in options ? options.sourceDir : process.env.REDLINE_OCR_MODELS_DIR;
  const allowMissing = options.allowMissing ?? false;
  const useDefaultRepoSource = options.useDefaultRepoSource ?? true;
  const fetchImpl = options.fetchImpl ?? globalThis.fetch;

  const staged = [];
  const missing = [];
  const fallbackRepoDir = join(root, 'tests', 'fixtures', 'private', 'phase1-spike', 'models');

  for (const item of manifest) {
    const destPath = join(destDir, item.name);
    const cachePath = join(cacheDir, item.name);

    // Tier 1: Already in destDir
    if (existsSync(destPath)) {
      const actual = sha256File(destPath);
      if (actual === item.sha256) {
        staged.push({ name: item.name, source: 'destDir' });
        continue;
      }
      // Untrusted/stale dest file: verify against replacement before overwriting, remove corrupt file first.
      rmSync(destPath, { force: true });
    }

    // Tier 2: Explicit sourceDir (or REDLINE_OCR_MODELS_DIR) -> cacheDir -> optional local dev corpus
    const localCandidates = [];
    if (sourceDir) localCandidates.push({ label: 'sourceDir', path: join(sourceDir, item.name), strict: true });
    localCandidates.push({ label: 'cacheDir', path: cachePath, strict: false });
    if (useDefaultRepoSource) localCandidates.push({ label: 'repoPrivateModels', path: join(fallbackRepoDir, item.name), strict: false });

    let resolvedFromLocal = false;
    for (const candidate of localCandidates) {
      if (!existsSync(candidate.path)) continue;
      const actual = sha256File(candidate.path);
      if (actual !== item.sha256) {
        if (candidate.strict) {
          throw new Error(
            `fetch-ocr-models: SHA-256 checksum mismatch for ${item.name} in ${candidate.path} (expected ${item.sha256}, got ${actual})`,
          );
        }
        // Corrupt cache entry: discard and continue fallback chain
        rmSync(candidate.path, { force: true });
        continue;
      }
      if (candidate.path !== cachePath) writeAtomic(cachePath, candidate.path, true);
      writeAtomic(destPath, cachePath, true);
      staged.push({ name: item.name, source: candidate.label });
      resolvedFromLocal = true;
      break;
    }
    if (resolvedFromLocal) continue;

    // Tier 3: Network download with mandatory SHA-256 verification before touching cacheDir/destDir
    try {
      if (typeof fetchImpl !== 'function') throw new Error('global fetch is unavailable');
      const response = await fetchImpl(item.url);
      if (!response.ok) {
        throw new Error(`HTTP ${response.status} ${response.statusText} fetching ${item.url}`);
      }
      const bytes = new Uint8Array(await response.arrayBuffer());
      const actual = sha256Bytes(bytes);
      if (actual !== item.sha256) {
        throw new Error(
          `fetch-ocr-models: SHA-256 checksum mismatch for downloaded ${item.name} (expected ${item.sha256}, got ${actual})`,
        );
      }
      writeAtomic(cachePath, bytes, false);
      writeAtomic(destPath, cachePath, true);
      staged.push({ name: item.name, source: 'network' });
    } catch (err) {
      // Never swallow explicit SHA-256 checksum mismatches even under --allow-missing
      if (err instanceof Error && /checksum|sha-?256|mismatch/i.test(err.message)) {
        throw err;
      }
      if (!allowMissing) {
        const reason = err instanceof Error ? err.message : String(err);
        throw new Error(`fetch-ocr-models: could not stage ${item.name}: ${reason}`);
      }
      missing.push(item.name);
    }
  }

  return { staged, missing, destDir, cacheDir };
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const allowMissing = process.argv.includes('--allow-missing');
  stageOcrModels({ allowMissing })
    .then(({ staged, missing, destDir }) => {
      for (const entry of staged) {
        console.log(`fetch-ocr-models: ${entry.name} staged in ${destDir} (${entry.source})`);
      }
      if (missing.length > 0) {
        console.warn(`fetch-ocr-models: skipped missing models (--allow-missing): ${missing.join(', ')}`);
      }
    })
    .catch((err) => {
      console.error(err instanceof Error ? err.message : String(err));
      process.exit(1);
    });
}
