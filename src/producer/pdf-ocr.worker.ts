/**
 * Lazy client-side PP-OCRv6 Small Web Worker (ONNX Runtime Web SIMD, WASM provider).
 * Downloads `/ocr-models/v1/*` only when a scanned/low-text/tr3 page triggers OCR,
 * verifies SHA-256 before writing to Cache API (`redline-ocr-models-v1`), and
 * returns PDF-point line boxes in `OcrPageInput` format.
 */
import type * as OrtWasmNamespace from 'onnxruntime-web/wasm';
import type { OcrLineInput, OcrPageInput } from './pdf-protocol';
import {
  DET_MAX_SIDE,
  MAX_REC_WIDTH,
  OCR_CACHE_NAME,
  OCR_MODELS,
  type PinnedOcrModelSpec,
  buildDetInput,
  buildRecBatchInput,
  decodeCtcRow,
  deskewRgba,
  estimateSkewAngleDeg,
  extractDbBoxes,
  parseVocabDict,
  rgbaToLuma,
  unrotateBoxToPage,
} from './pdf-ocr-preprocess';

export interface OcrWorkerPageRequest {
  type: 'ocr-page';
  id: number;
  page: number;
  width: number;
  height: number;
  pdfWidthPt: number;
  pdfHeightPt: number;
  rgbaBuffer: ArrayBuffer;
}

export type OcrWorkerMessage =
  | { type: 'download-progress'; id: number; loadedBytes: number; totalBytes: number }
  | { type: 'ocr-page-done'; id: number; result: OcrPageInput; downloadedBytes: number; cacheHit: boolean; skewAngleDeg: number; elapsedMs: number }
  | { type: 'failed'; id: number; message: string };

type OrtModule = typeof OrtWasmNamespace;

let ortModule: OrtModule | null = null;
let detSession: OrtWasmNamespace.InferenceSession | null = null;
let recSession: OrtWasmNamespace.InferenceSession | null = null;
let vocab: string[] | null = null;
let initPromise: Promise<void> | null = null;

async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const cleanBuf = bytes.buffer instanceof ArrayBuffer
    ? bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
    : new Uint8Array(bytes).buffer;
  const digest = await crypto.subtle.digest('SHA-256', cleanBuf);
  const view = new Uint8Array(digest);
  let hex = '';
  for (let i = 0; i < view.length; i++) {
    hex += view[i]!.toString(16).padStart(2, '0');
  }
  return hex;
}

const TOTAL_MODEL_BYTES = OCR_MODELS.reduce((sum, m) => sum + m.size, 0);

async function fetchModelWithCache(
  spec: PinnedOcrModelSpec,
  cache: Cache | null,
  onChunk: (deltaBytes: number) => void,
): Promise<{ bytes: Uint8Array; cacheHit: boolean; downloadedBytes: number }> {
  if (cache) {
    const cached = await cache.match(spec.url);
    if (cached) {
      const cachedBytes = new Uint8Array(await cached.arrayBuffer());
      const digest = await sha256Hex(cachedBytes);
      if (digest === spec.sha256) {
        return { bytes: cachedBytes, cacheHit: true, downloadedBytes: 0 };
      }
      await cache.delete(spec.url);
    }
  }

  const resp = await fetch(spec.url);
  if (!resp.ok) {
    throw new Error(`Failed to load OCR model ${spec.name}: HTTP ${resp.status}`);
  }

  let bytes: Uint8Array;
  if (resp.body) {
    const reader = resp.body.getReader();
    const chunks: Uint8Array[] = [];
    let total = 0;
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      if (value && value.byteLength > 0) {
        chunks.push(value);
        total += value.byteLength;
        onChunk(value.byteLength);
      }
    }
    bytes = new Uint8Array(total);
    let offset = 0;
    for (const chunk of chunks) {
      bytes.set(chunk, offset);
      offset += chunk.byteLength;
    }
  } else {
    const buf = await resp.arrayBuffer();
    bytes = new Uint8Array(buf);
    onChunk(bytes.byteLength);
  }

  const digest = await sha256Hex(bytes);
  if (digest !== spec.sha256) {
    throw new Error(`OCR model SHA-256 checksum mismatch for ${spec.name}`);
  }

  if (cache) {
    const bodyCopy = new Uint8Array(bytes).buffer;
    await cache.put(
      spec.url,
      new Response(bodyCopy, {
        status: 200,
        headers: { 'Content-Type': spec.contentType },
      }),
    );
  }

  return { bytes, cacheHit: false, downloadedBytes: bytes.byteLength };
}

async function ensureInitialized(requestId: number): Promise<{ downloadedBytes: number; cacheHit: boolean }> {
  if (detSession && recSession && vocab) {
    return { downloadedBytes: 0, cacheHit: true };
  }

  if (!initPromise) {
    initPromise = (async () => {
      if (!ortModule) {
        ortModule = await import('onnxruntime-web/wasm');
        ortModule.env.wasm.wasmPaths = '/ocr-wasm/';
        ortModule.env.wasm.numThreads = 1;
        ortModule.env.wasm.simd = true;
        ortModule.env.wasm.proxy = false;
      }

      const cache = typeof caches !== 'undefined' ? await caches.open(OCR_CACHE_NAME) : null;
      let loadedBytes = 0;
      let lastReportedBytes = 0;

      const onChunk = (delta: number): void => {
        loadedBytes += delta;
        if (loadedBytes - lastReportedBytes >= 131_072 || loadedBytes >= TOTAL_MODEL_BYTES) {
          lastReportedBytes = loadedBytes;
          postWorker({
            type: 'download-progress',
            id: requestId,
            loadedBytes,
            totalBytes: TOTAL_MODEL_BYTES,
          });
        }
      };

      const detSpec = OCR_MODELS[0]!;
      const recSpec = OCR_MODELS[1]!;
      const dictSpec = OCR_MODELS[2]!;

      const [detRes, recRes, dictRes] = await Promise.all([
        fetchModelWithCache(detSpec, cache, onChunk),
        fetchModelWithCache(recSpec, cache, onChunk),
        fetchModelWithCache(dictSpec, cache, onChunk),
      ]);

      const totalDownloaded = detRes.downloadedBytes + recRes.downloadedBytes + dictRes.downloadedBytes;
      if (totalDownloaded > 0 && lastReportedBytes < loadedBytes) {
        postWorker({
          type: 'download-progress',
          id: requestId,
          loadedBytes: totalDownloaded,
          totalBytes: TOTAL_MODEL_BYTES,
        });
      }

      const parsedVocab = parseVocabDict(new TextDecoder('utf-8').decode(dictRes.bytes));
      const [detSess, recSess] = await Promise.all([
        ortModule.InferenceSession.create(detRes.bytes, { executionProviders: ['wasm'] }),
        ortModule.InferenceSession.create(recRes.bytes, { executionProviders: ['wasm'] }),
      ]);

      const expectedClasses = recSess.outputMetadata?.[0];
      const shapeClasses =
        expectedClasses && 'shape' in expectedClasses && Array.isArray(expectedClasses.shape)
          ? expectedClasses.shape[2]
          : undefined;
      if (typeof shapeClasses === 'number' && shapeClasses !== parsedVocab.length) {
        throw new Error(`OCR vocabulary length mismatch: vocab=${parsedVocab.length}, model=${shapeClasses}`);
      }

      detSession = detSess;
      recSession = recSess;
      vocab = parsedVocab;

      // Return init metrics via temporary property cleared after first call:
      lastInitStats = {
        downloadedBytes: totalDownloaded,
        cacheHit: detRes.cacheHit && recRes.cacheHit && dictRes.cacheHit,
      };
    })();
  }

  try {
    await initPromise;
  } catch (err) {
    initPromise = null;
    throw err;
  }

  const stats = lastInitStats ?? { downloadedBytes: 0, cacheHit: true };
  lastInitStats = { downloadedBytes: 0, cacheHit: true };
  return stats;
}

let lastInitStats: { downloadedBytes: number; cacheHit: boolean } | null = null;

function postWorker(msg: OcrWorkerMessage): void {
  self.postMessage(msg);
}

async function runOcrPage(req: OcrWorkerPageRequest): Promise<void> {
  const tStart = performance.now();
  const initStats = await ensureInitialized(req.id);
  const ort = ortModule!;
  const detSess = detSession!;
  const recSess = recSession!;
  const dict = vocab!;

  const rawRgba = new Uint8ClampedArray(req.rgbaBuffer);
  const luma = rgbaToLuma(rawRgba, req.width, req.height);
  const estimatedSkew = estimateSkewAngleDeg(luma, req.width, req.height);
  const { rgba: workingRgba, appliedAngleDeg } = deskewRgba(rawRgba, req.width, req.height, estimatedSkew);

  const detInput = buildDetInput(workingRgba, req.width, req.height, DET_MAX_SIDE);
  const detTensor = new ort.Tensor('float32', detInput.data, detInput.dims);
  const detInputName = detSess.inputNames[0]!;
  const detOutName = detSess.outputNames[0]!;
  const detOutMap = await detSess.run({ [detInputName]: detTensor });
  const probTensor = detOutMap[detOutName]!;
  const probData = probTensor.data as Float32Array;

  const boxes = extractDbBoxes(
    probData,
    detInput.dstW,
    detInput.dstH,
    detInput.scaleX,
    detInput.scaleY,
    req.width,
    req.height,
  );

  const recognized: { text: string; confidence: number }[] = new Array(boxes.length);
  if (boxes.length > 0) {
    const indexed = boxes.map((box, idx) => {
      const cw = Math.max(1, Math.ceil(box.x1) - Math.floor(box.x0));
      const ch = Math.max(1, Math.ceil(box.y1) - Math.floor(box.y0));
      const rw = Math.min(MAX_REC_WIDTH, Math.max(8, Math.round((cw * 48) / ch)));
      return { idx, box, rw };
    });
    indexed.sort((a, b) => a.rw - b.rw);

    const recInputName = recSess.inputNames[0]!;
    const recOutName = recSess.outputNames[0]!;
    const batchSize = 16;

    for (let start = 0; start < indexed.length; start += batchSize) {
      const slice = indexed.slice(start, start + batchSize);
      const batchInput = buildRecBatchInput(
        workingRgba,
        req.width,
        slice.map((s) => s.box),
        MAX_REC_WIDTH,
      );
      const recTensor = new ort.Tensor('float32', batchInput.data, batchInput.dims);
      const recOutMap = await recSess.run({ [recInputName]: recTensor });
      const recOutTensor = recOutMap[recOutName]!;
      const [, steps, numClasses] = recOutTensor.dims as [number, number, number];
      const recData = recOutTensor.data as Float32Array;
      const stride = steps * numClasses;

      for (let bi = 0; bi < slice.length; bi++) {
        const row = recData.subarray(bi * stride, (bi + 1) * stride);
        recognized[slice[bi]!.idx] = decodeCtcRow(row, steps, numClasses, dict);
      }
    }
  }

  const scalePtX = req.pdfWidthPt / Math.max(1, req.width);
  const scalePtY = req.pdfHeightPt / Math.max(1, req.height);
  const lines: OcrLineInput[] = [];

  for (let i = 0; i < boxes.length; i++) {
    const rec = recognized[i];
    if (!rec || !rec.text) continue;
    const origBox = unrotateBoxToPage(boxes[i]!, req.width, req.height, appliedAngleDeg);
    lines.push({
      text: rec.text,
      x: origBox.x0 * scalePtX,
      y: origBox.y0 * scalePtY,
      w: Math.max(1, (origBox.x1 - origBox.x0) * scalePtX),
      h: Math.max(1, (origBox.y1 - origBox.y0) * scalePtY),
      confidence: rec.confidence,
    });
  }

  const result: OcrPageInput = {
    page: req.page,
    width_pt: req.pdfWidthPt,
    height_pt: req.pdfHeightPt,
    lines,
  };

  postWorker({
    type: 'ocr-page-done',
    id: req.id,
    result,
    downloadedBytes: initStats.downloadedBytes,
    cacheHit: initStats.cacheHit,
    skewAngleDeg: appliedAngleDeg,
    elapsedMs: performance.now() - tStart,
  });
}

self.onmessage = (event: MessageEvent<OcrWorkerPageRequest>): void => {
  const req = event.data;
  if (!req || req.type !== 'ocr-page') return;
  runOcrPage(req).catch((err) => {
    postWorker({
      type: 'failed',
      id: req.id,
      message: err instanceof Error ? err.message : String(err),
    });
  });
};
