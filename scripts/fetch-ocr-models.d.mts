export interface OcrModelManifestEntry {
  name: string;
  size: number;
  sha256: string;
  url: string;
}

export interface StageOcrModelsOptions {
  manifest?: OcrModelManifestEntry[];
  destDir?: string;
  cacheDir?: string;
  sourceDir?: string;
  allowMissing?: boolean;
  useDefaultRepoSource?: boolean;
  fetchImpl?: (url: string) => Promise<{ ok: boolean; status: number; statusText?: string; arrayBuffer: () => Promise<ArrayBuffer> }>;
}

export interface StageOcrModelsResult {
  staged: { name: string; source: string }[];
  missing: string[];
  destDir: string;
  cacheDir: string;
}

export const OCR_MODEL_MANIFEST: OcrModelManifestEntry[];
export function stageOcrModels(options?: StageOcrModelsOptions): Promise<StageOcrModelsResult>;
