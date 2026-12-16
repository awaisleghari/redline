/**
 * Shared protocol types between the page, the dedicated PDF compare Web Worker,
 * the DOCX-to-IR extractor, and the Rust WASM comparison core (`crates/redline-pdf-core/src/ir.rs`).
 */

export type DocKind = 'Pdf' | 'Docx';

export type TokenSource = 'NativePdf' | 'Ocr' | 'Docx';

export type OcrReason = 'scanned' | 'low_text' | 'invisible_text_layer';

export type BlockKind = 'Heading' | 'Paragraph' | 'TableRow';

export type TextAlign = 'left' | 'center' | 'right' | 'justify';

export interface StyledRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  font_size?: number | null;
  font_family?: string | null;
}

export interface DocTypography {
  page_width_pt: number;
  page_height_pt: number;
  margin_left_pt: number;
  margin_right_pt: number;
  margin_top_pt: number;
  margin_bottom_pt: number;
  body_font_family: string;
  body_font_size_pt: number;
  body_line_height_pt: number;
}

export interface IrToken {
  raw: string;
  norm: string;
  page: number;
  x: number;
  y: number;
  w: number;
  h: number;
  font_size: number;
  bold: boolean;
  italic: boolean;
  caps: boolean;
  source: TokenSource;
  confidence: number;
  font_family?: string | null;
}

export interface IrBlock {
  id: number;
  kind: BlockKind;
  level?: number | null;
  cells?: IrToken[][] | null;
  tokens: IrToken[];
  page: number;
  align?: TextAlign;
  indent_left_pt?: number;
  first_line_indent_pt?: number;
  space_before_pt?: number;
  space_after_pt?: number;
  line_height_pt?: number;
  font_size_pt?: number | null;
}

export interface CanonicalDoc {
  source_kind: DocKind;
  page_count: number;
  body_blocks: IrBlock[];
  footnote_blocks: IrBlock[];
  stripped_margins: number;
  raw_tokens: number;
  typography?: DocTypography | null;
}

export interface OcrPageNeed {
  page: number;
  reasons: OcrReason[];
}

export interface PageFingerprint {
  page: number;
  digest: string;
  has_raster_or_vector: boolean;
}

export interface PdfAnalysis {
  doc: CanonicalDoc;
  pages_needing_ocr: OcrPageNeed[];
  visual_fingerprints: PageFingerprint[];
  has_tr3_pages: boolean;
  table_pages: number[];
  multi_column_pages: number[];
}

export interface OcrLineInput {
  text: string;
  x: number;
  y: number;
  w: number;
  h: number;
  confidence: number;
}

export interface OcrPageInput {
  page: number;
  width_pt: number;
  height_pt: number;
  lines: OcrLineInput[];
}

export interface PageBox {
  page: number;
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface DiffCounts {
  insertions: number;
  deletions: number;
  moves: number;
}

export interface DiffHunk {
  op: 'equal' | 'insert' | 'delete' | 'move_from' | 'move_to';
  stream: 'body' | 'footnote';
  move_id?: number | null;
  text: string;
  normalized: string;
  token_count: number;
  orig_boxes: PageBox[];
  mod_boxes: PageBox[];
  runs?: StyledRun[];
}

export interface PageMatch {
  orig_page?: number | null;
  mod_page?: number | null;
  kind: 'matched' | 'inserted_page' | 'deleted_page';
}

export interface RenderedRedlineBlock {
  id: number;
  kind: BlockKind;
  level?: number | null;
  stream: 'body' | 'footnote';
  hunks: DiffHunk[];
  cells?: DiffHunk[][] | null;
  align?: TextAlign;
  indent_left_pt?: number;
  first_line_indent_pt?: number;
  space_before_pt?: number;
  space_after_pt?: number;
  line_height_pt?: number;
  font_size_pt?: number | null;
}

export interface PdfCompareOutput {
  orig_tokens: number;
  mod_tokens: number;
  body_hunks: DiffHunk[];
  footnote_hunks: DiffHunk[];
  counts: DiffCounts;
  page_map: PageMatch[];
  body_blocks: RenderedRedlineBlock[];
  footnote_blocks: RenderedRedlineBlock[];
  typography?: DocTypography | null;
}

/** Forward type for PR C/D visual pixel-diff overlays and Annotated Original PDF boxes. */
export interface VisualDiffBox {
  orig_page?: number;
  mod_page?: number;
  bbox: { x: number; y: number; w: number; h: number };
  changed_pixel_count: number;
}

export interface CompareIrInput {
  orig: CanonicalDoc;
  modified: CanonicalDoc;
  origOcr?: OcrPageInput[];
  modOcr?: OcrPageInput[];
}

export interface AnalyzePdfRequest {
  type: 'analyze-pdf';
  id: number;
  pdf: ArrayBuffer;
}

export interface ExtractDocxIrRequest {
  type: 'extract-docx-ir';
  id: number;
  docx: ArrayBuffer;
}

export interface CompareIrRequest {
  type: 'compare-ir';
  id: number;
  orig: CanonicalDoc;
  modified: CanonicalDoc;
  origOcr?: OcrPageInput[];
  modOcr?: OcrPageInput[];
}

export type PdfProducerRequest = AnalyzePdfRequest | ExtractDocxIrRequest | CompareIrRequest;

export type PdfProducerResponse =
  | { type: 'pdf-analyzed'; id: number; analysis: PdfAnalysis }
  | { type: 'docx-ir-extracted'; id: number; doc: CanonicalDoc }
  | { type: 'ir-compared'; id: number; output: PdfCompareOutput }
  | { type: 'failed'; id: number; message: string };
