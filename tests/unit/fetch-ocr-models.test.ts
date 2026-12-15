import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, truncateSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { MAX_ASSET_BYTES, checkAssetSizes } from '../../scripts/check-asset-sizes.mjs';
import { stageOcrModels } from '../../scripts/fetch-ocr-models.mjs';

function sha256Hex(bytes: Buffer | Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex');
}

describe('OCR model staging & asset size guard', () => {
  const dirsToClean: string[] = [];

  const makeTempDir = (): string => {
    const dir = mkdtempSync(join(tmpdir(), 'redline-ocr-stage-'));
    dirsToClean.push(dir);
    return dir;
  };

  afterEach(() => {
    while (dirsToClean.length > 0) {
      rmSync(dirsToClean.pop()!, { recursive: true, force: true });
    }
  });

  it('stages verified model files from sourceDir into destDir and cacheDir', async () => {
    const work = makeTempDir();
    const sourceDir = join(work, 'source');
    const cacheDir = join(work, 'cache');
    const destDir = join(work, 'dest');
    mkdirSync(sourceDir, { recursive: true });

    const detBytes = Buffer.from('mock-det-onnx-model-v6-small');
    const dictBytes = Buffer.from('a\nb\nc\n');
    writeFileSync(join(sourceDir, 'det.onnx'), detBytes);
    writeFileSync(join(sourceDir, 'dict.txt'), dictBytes);

    const manifest = [
      { name: 'det.onnx', size: detBytes.length, sha256: sha256Hex(detBytes), url: 'https://example.invalid/det.onnx' },
      { name: 'dict.txt', size: dictBytes.length, sha256: sha256Hex(dictBytes), url: 'https://example.invalid/dict.txt' },
    ];

    const result = await stageOcrModels({
      manifest,
      sourceDir,
      cacheDir,
      destDir,
      useDefaultRepoSource: false,
      fetchImpl: async () => {
        throw new Error('network fetch should not run when local source matches');
      },
    });

    expect(result.missing).toEqual([]);
    expect(readFileSync(join(destDir, 'det.onnx'))).toEqual(detBytes);
    expect(readFileSync(join(destDir, 'dict.txt'))).toEqual(dictBytes);
    expect(readFileSync(join(cacheDir, 'det.onnx'))).toEqual(detBytes);
  });

  it('fails loudly when SHA-256 hash does not match and leaves destDir clean', async () => {
    const work = makeTempDir();
    const sourceDir = join(work, 'source');
    const cacheDir = join(work, 'cache');
    const destDir = join(work, 'dest');
    mkdirSync(sourceDir, { recursive: true });

    const goodBytes = Buffer.from('expected-good-weights');
    const badBytes = Buffer.from('corrupted-bad-weights');
    writeFileSync(join(sourceDir, 'det.onnx'), badBytes);

    const manifest = [
      { name: 'det.onnx', size: goodBytes.length, sha256: sha256Hex(goodBytes), url: 'https://example.invalid/det.onnx' },
    ];

    await expect(
      stageOcrModels({
        manifest,
        sourceDir,
        cacheDir,
        destDir,
        allowMissing: true, // corruption must ALWAYS fail even with allowMissing
        useDefaultRepoSource: false,
        fetchImpl: async () => {
          throw new Error('offline');
        },
      }),
    ).rejects.toThrow(/sha-?256|checksum|mismatch/i);

    expect(existsSync(join(destDir, 'det.onnx'))).toBe(false);
    expect(existsSync(join(cacheDir, 'det.onnx'))).toBe(false);
  });

  it('respects allowMissing when offline and no local source exists', async () => {
    const work = makeTempDir();
    const cacheDir = join(work, 'cache');
    const destDir = join(work, 'dest');

    const manifest = [
      { name: 'det.onnx', size: 12, sha256: sha256Hex(Buffer.from('placeholder')), url: 'https://example.invalid/det.onnx' },
    ];

    const soft = await stageOcrModels({
      manifest,
      sourceDir: undefined,
      cacheDir,
      destDir,
      allowMissing: true,
      useDefaultRepoSource: false,
      fetchImpl: async () => {
        throw new Error('network offline');
      },
    });
    expect(soft.missing).toEqual(['det.onnx']);

    await expect(
      stageOcrModels({
        manifest,
        sourceDir: undefined,
        cacheDir,
        destDir,
        allowMissing: false,
        useDefaultRepoSource: false,
        fetchImpl: async () => {
          throw new Error('network offline');
        },
      }),
    ).rejects.toThrow(/network offline|det\.onnx/i);
  });

  it('checkAssetSizes passes under 25 MiB and rejects files >= 26,214,400 bytes', () => {
    const dist = makeTempDir();
    mkdirSync(join(dist, 'ocr-wasm'), { recursive: true });
    writeFileSync(join(dist, 'ocr-wasm', 'ort-wasm-simd-threaded.wasm'), Buffer.alloc(1024));
    writeFileSync(join(dist, 'ocr-wasm', 'ort-wasm-simd-threaded.mjs'), 'export {};\n');

    expect(checkAssetSizes(dist)).toBeGreaterThanOrEqual(2);

    const oversized = join(dist, 'huge-model.onnx');
    writeFileSync(oversized, '');
    truncateSync(oversized, MAX_ASSET_BYTES); // 26,214,400 B exactly (must fail >= 25 MiB)

    expect(() => checkAssetSizes(dist)).toThrow(/25\s*MiB|26214400|huge-model\.onnx/i);
  });

  it('checkAssetSizes forbids .jsep.wasm and .asyncify.wasm regardless of size', () => {
    const distJsep = makeTempDir();
    mkdirSync(join(distJsep, 'ocr-wasm'), { recursive: true });
    writeFileSync(join(distJsep, 'ocr-wasm', 'ort-wasm-simd-threaded.jsep.wasm'), Buffer.alloc(10));
    expect(() => checkAssetSizes(distJsep)).toThrow(/jsep/i);

    const distAsyncify = makeTempDir();
    mkdirSync(join(distAsyncify, 'ocr-wasm'), { recursive: true });
    writeFileSync(join(distAsyncify, 'ocr-wasm', 'ort-wasm-simd-threaded.asyncify.wasm'), Buffer.alloc(10));
    expect(() => checkAssetSizes(distAsyncify)).toThrow(/asyncify/i);
  });
});
