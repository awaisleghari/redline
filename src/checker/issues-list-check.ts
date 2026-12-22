/**
 * Independent Checker gate for Issues List exports (.docx and .csv).
 *
 * Re-reads the verified static redline DOCX and the exported Issues List
 * artifacts from raw bytes with zero imports from `src/producer/` or
 * `src/app/`. Fails closed on any missing input, malformed archive/CSV,
 * leftover tracked changes, invented tokens/symbols, identical non-change
 * rows, formula-injection payloads, hidden runs, extra/nested/missing tables,
 * or row-count mismatch between DOCX and CSV.
 */
import { NS } from '../common/namespaces';
import { DELETED_LEGEND, INSERTED_LEGEND, leftoverTrackedChanges } from './detail-checks';
import { DELETED_COLOUR, INSERTED_COLOUR, STANDARD_COLOURS, staticKindOf, Styles, type ChangeColours, type StaticKind } from './formatting';
import { DocxPackage, PackageError } from './package';
import { CHECK_TITLES, CHECKS_FOR, type CheckFailure, type CheckId, type CheckReport, type CheckResult } from './report';
import { MARK, readStories, type StoryReading } from './stories';
import { structureProblems } from './structure';
import { attribute, child, is, type XmlElement } from './xml';

const W = NS.w;

const DOCX_HEADERS = [
  'Item #',
  'Clause & Page',
  'Summary of Change (Redlined)',
  'Category Tags',
  'Client / Counsel Response',
] as const;

const CSV_HEADERS = [
  'Item #',
  'Clause',
  'Page',
  'Original',
  'Modified',
  'Category Tags',
  'Status / Client Notes',
] as const;

const EMPTY_STATE_NOTICE = 'No changes matched this Issues List filter.';
const EMPTY_SCOPE_RE = /^Scope: .*\(0 (?:items?|of )/;
const FORMULA_CELL_START_RE = /^(?:[\s\u00A0]*[=+\-@]|[\t\r])/;
const FORMULA_LINE_START_RE = /(?:\r?\n)[\s\u00A0]*[=+\-@]/;
const FORMULA_UNESCAPE_START_RE = /^'((?:[\s\u00A0]*[=+\-@]|[\t\r]))/;
const FORMULA_UNESCAPE_LINE_RE = /(\r?\n)'([\s\u00A0]*[=+\-@])/g;

export interface IssuesListCheckInput {
  /** Verified static redline Word file bytes. */
  staticRedlineDocx: Uint8Array;
  originalName: string;
  modifiedName: string;
  /** Optional exported Issues List Word file bytes. */
  issuesListDocx?: Uint8Array;
  /** Optional exported Issues List CSV file bytes. */
  issuesListCsv?: Uint8Array;
}

const pass = (id: CheckId, note?: string): CheckResult => ({ id, title: CHECK_TITLES[id], passed: true, note });
const fail = (id: CheckId, failure: CheckFailure): CheckResult => ({ id, title: CHECK_TITLES[id], passed: false, failure });

function describeError(error: unknown): string {
  if (error instanceof PackageError) return error.message;
  return error instanceof Error ? error.message : String(error);
}

/**
 * Inspect only the first 30 body paragraphs of the static redline XML to detect
 * alternative insertion/deletion colours without running a third `readStories`.
 */
function coloursFromLegendXml(pkg: DocxPackage): ChangeColours {
  try {
    const doc = pkg.xml('word/document.xml');
    const body = child(doc, W, 'body');
    if (!body) return STANDARD_COLOURS;
    const lines: string[] = [];
    for (const node of body.children) {
      if (is(node, W, 'p')) {
        lines.push(collectParagraphText(node));
        if (lines.length >= 30) break;
      }
    }
    return {
      inserted: lines.includes(INSERTED_LEGEND.alternative) ? INSERTED_COLOUR.alternative : INSERTED_COLOUR.standard,
      deleted: lines.includes(DELETED_LEGEND.alternative) ? DELETED_COLOUR.alternative : DELETED_COLOUR.standard,
    };
  } catch {
    return STANDARD_COLOURS;
  }
}

function normalizeText(text: string): string {
  return text
    .normalize('NFKC')
    .replace(/\u00AD|\u200B|\u200C|\u200D|\uFEFF/g, '')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u2010\u2011\u2013\u2014\u2212]/g, '-')
    .replace(/\u00a0/g, ' ')
    .toLowerCase();
}

/**
 * The figures and words of a text. Figures joined by a hyphen ("10-15", "10 - 15", "2026-12-01") are one figure, so the
 * second of them is never taken for a negative one, and two figures from different places never for a range.
 */
function tokenize(text: string): string[] {
  const matches = normalizeText(text).match(/(?:[\p{Sc}+-])?\p{N}+(?:[.,]\p{N}+)*[%‰]?(?:[ \t]*-[ \t]*\p{N}+(?:[.,]\p{N}+)*[%‰]?)*|[<>≤≥≠=]+|[\p{Sc}%‰]|[\p{L}\p{N}]+/gu);
  return (matches ?? []).map((token) => token.replace(/[ \t]/g, ''));
}

const FIELD = new RegExp(`${MARK.fieldBegin}[^⟦]*${MARK.fieldResult}([^⟦]*)${MARK.fieldEnd}`, 'g');
/** A field of which one end stands in another paragraph (a table of contents): its code, up to the words it shows. */
const FIELD_CODE = new RegExp(`${MARK.fieldBegin}[^⟦]*(?:${MARK.fieldResult}|$)`, 'g');

/**
 * The words as they are printed: the code of a field (a cross-reference, a page number) is dropped and the words it
 * shows are joined to those beside it, so "clauses 1-6" is read as such although Word keeps the 6 in a field, and no
 * word of a field's code can pass for a word of the document.
 */
function asPrinted(text: string): string {
  let out = text;
  for (let before = ''; before !== out; ) {
    before = out;
    out = out.replace(FIELD, '$1');
  }
  // The mark of a note hangs on its word; a symbol, a picture or a break stands between two.
  return out.replace(FIELD_CODE, '').replaceAll(MARK.fieldEnd, '').replaceAll(MARK.footnote, '').replaceAll(MARK.endnote, '').replace(/⟦[^⟧]*⟧/g, ' ');
}

/** In the redline of a PDF a changed figure stands a space away from its sign: "$ 50,000", "5 %". */
const signsClosed = (text: string): string =>
  text.replace(/(\p{Sc})\s+(?=\p{N})/gu, '$1').replace(/(\p{N})\s+(?=[%‰])/gu, '$1');

function collectTokens(reading: StoryReading, includeOldNumber: boolean): Set<string> {
  const tokens = new Set<string>();
  const add = (text: string): void => {
    for (const token of tokenize(text)) tokens.add(token);
  };
  for (const story of reading.stories) {
    for (const para of story.details) {
      if (para.cover) continue;
      if (para.number) add(para.number);
      if (includeOldNumber && para.oldNumber) add(para.oldNumber);
      const printed = asPrinted(para.text);
      add(printed);
      add(signsClosed(printed));
    }
  }
  return tokens;
}

function collectParagraphText(el: XmlElement): string {
  let out = '';
  const walk = (node: XmlElement): void => {
    if (is(node, W, 't') || is(node, W, 'delText')) {
      out += node.text;
      return;
    }
    if (is(node, W, 'br') || is(node, W, 'cr')) {
      out += '\n';
      return;
    }
    if (is(node, W, 'tab')) {
      out += '\t';
      return;
    }
    for (const c of node.children) walk(c);
  };
  walk(el);
  return out;
}

function collectElementText(el: XmlElement): string {
  const parts: string[] = [];
  const walk = (node: XmlElement): void => {
    if (is(node, W, 'p')) {
      parts.push(collectParagraphText(node));
      return;
    }
    for (const c of node.children) walk(c);
  };
  walk(el);
  return parts.join('\n');
}

function resolveRunKind(rPr: XmlElement | undefined, pStyle: string | undefined, styles: Styles): { kind?: StaticKind; hidden: boolean } {
  const look = styles.effectiveLook(rPr, pStyle);
  const direct = staticKindOf(rPr, STANDARD_COLOURS);
  if (direct) return { kind: direct, hidden: look.hidden };
  if (look.color === DELETED_COLOUR.standard && look.strike) return { kind: 'deleted', hidden: look.hidden };
  if (look.color === INSERTED_COLOUR.standard && look.doubleUnderline) return { kind: 'inserted', hidden: look.hidden };
  return { kind: undefined, hidden: look.hidden };
}

interface ParsedDocxRow {
  rowNumber: number;
  origSide: string;
  modSide: string;
}

function extractSummaryCellSides(cell: XmlElement, styles: Styles): { origSide: string; modSide: string; error?: string } {
  const origParts: string[] = [];
  const modParts: string[] = [];
  let paraCount = 0;

  const walkRuns = (container: XmlElement, pStyle: string | undefined): string | undefined => {
    for (const c of container.children) {
      if (is(c, W, 'tbl')) {
        return 'Nested tables are not allowed inside Issues List cells.';
      }
      if (is(c, W, 'r')) {
        const rPr = child(c, W, 'rPr');
        const { kind, hidden } = resolveRunKind(rPr, pStyle, styles);
        const text = collectParagraphText(c);
        if (!text) continue;
        if (hidden) {
          return 'Hidden text (w:vanish) is not allowed inside Issues List cells.';
        }
        if (kind === 'deleted' || kind === 'movedFrom') {
          origParts.push(text);
        } else if (kind === 'inserted' || kind === 'movedTo') {
          modParts.push(text);
        } else {
          origParts.push(text);
          modParts.push(text);
        }
        continue;
      }
      if (is(c, W, 'pPr') || is(c, W, 'rPr')) continue;
      const err = walkRuns(c, pStyle);
      if (err) return err;
    }
    return undefined;
  };

  const walkParagraphs = (container: XmlElement): string | undefined => {
    for (const node of container.children) {
      if (is(node, W, 'tbl')) {
        return 'Nested tables are not allowed inside Issues List cells.';
      }
      if (is(node, W, 'p')) {
        if (paraCount > 0) {
          origParts.push('\n');
          modParts.push('\n');
        }
        paraCount++;
        const pPr = child(node, W, 'pPr');
        const pStyleEl = pPr && child(pPr, W, 'pStyle');
        const pStyle = pStyleEl ? attribute(pStyleEl, W, 'val') : undefined;
        const err = walkRuns(node, pStyle);
        if (err) return err;
        continue;
      }
      if (is(node, W, 'tcPr')) continue;
      const err = walkParagraphs(node);
      if (err) return err;
    }
    return undefined;
  };

  const error = walkParagraphs(cell);
  return { origSide: origParts.join(''), modSide: modParts.join(''), error };
}

function hasNestedTable(el: XmlElement): boolean {
  for (const c of el.children) {
    if (is(c, W, 'tbl') || hasNestedTable(c)) return true;
  }
  return false;
}

interface ParsedDocx {
  coverLines: string[];
  bodyLines: string[];
  tableCount: number;
  tablePresent: boolean;
  headerCells: string[];
  rows: ParsedDocxRow[];
  malformedRow?: string;
}

function parseIssuesListDocx(pkg: DocxPackage): ParsedDocx {
  const doc = pkg.xml('word/document.xml');
  const body = child(doc, W, 'body');
  if (!body) throw new Error('The Issues List Word file has no document body.');

  const styles = new Styles(pkg, 'word/document.xml');
  const tables = body.children.filter((c) => is(c, W, 'tbl'));
  const coverLines: string[] = [];
  const bodyLines: string[] = [];
  let seenTable = false;

  for (const c of body.children) {
    if (is(c, W, 'tbl')) {
      seenTable = true;
      continue;
    }
    if (is(c, W, 'p')) {
      const line = collectParagraphText(c);
      bodyLines.push(line);
      if (!seenTable) coverLines.push(line);
    }
  }

  if (tables.length === 0) {
    return { coverLines, bodyLines, tableCount: 0, tablePresent: false, headerCells: [], rows: [] };
  }
  if (tables.length > 1) {
    return {
      coverLines,
      bodyLines,
      tableCount: tables.length,
      tablePresent: true,
      headerCells: [],
      rows: [],
      malformedRow: `Unexpected extra table(s) in Issues List body (found ${tables.length}, expected 1).`,
    };
  }

  const tbl = tables[0]!;
  const trs = tbl.children.filter((c) => is(c, W, 'tr'));
  if (trs.length === 0) {
    return { coverLines, bodyLines, tableCount: 1, tablePresent: true, headerCells: [], rows: [] };
  }

  const headerTcs = trs[0]!.children.filter((c) => is(c, W, 'tc'));
  const headerCells = headerTcs.map((tc) => collectElementText(tc).trim());

  const rows: ParsedDocxRow[] = [];
  for (let i = 1; i < trs.length; i++) {
    const tcs = trs[i]!.children.filter((c) => is(c, W, 'tc'));
    if (tcs.length !== DOCX_HEADERS.length) {
      return {
        coverLines,
        bodyLines,
        tableCount: 1,
        tablePresent: true,
        headerCells,
        rows,
        malformedRow: `Row ${i} has ${tcs.length} columns instead of ${DOCX_HEADERS.length}.`,
      };
    }
    for (let col = 0; col < tcs.length; col++) {
      if (hasNestedTable(tcs[col]!)) {
        return {
          coverLines,
          bodyLines,
          tableCount: 1,
          tablePresent: true,
          headerCells,
          rows,
          malformedRow: `Row ${i}, column ${col + 1} contains a disallowed nested table.`,
        };
      }
    }
    if (collectElementText(tcs[4]!).trim() !== '') {
      return {
        coverLines,
        bodyLines,
        tableCount: 1,
        tablePresent: true,
        headerCells,
        rows,
        malformedRow: `Row ${i} column 5 ("Client / Counsel Response") must be empty in generated exports.`,
      };
    }
    const { origSide, modSide, error } = extractSummaryCellSides(tcs[2]!, styles);
    if (error) {
      return {
        coverLines,
        bodyLines,
        tableCount: 1,
        tablePresent: true,
        headerCells,
        rows,
        malformedRow: `Row ${i}: ${error}`,
      };
    }
    rows.push({ rowNumber: i, origSide, modSide });
  }

  return { coverLines, bodyLines, tableCount: 1, tablePresent: true, headerCells, rows };
}

/** Strict RFC-4180 CSV parser (handles quoted cells, escaped quotes, embedded CR/LF). */
function parseCsvRfc4180(raw: string): string[][] {
  const text = raw.startsWith('\uFEFF') ? raw.slice(1) : raw;
  if (text.length === 0) return [];

  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let inQuotes = false;
  let justClosedQuote = false;
  let i = 0;

  while (i < text.length) {
    const ch = text[i]!;
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          cell += '"';
          i += 2;
        } else {
          inQuotes = false;
          justClosedQuote = true;
          i++;
        }
      } else {
        cell += ch;
        i++;
      }
      continue;
    }

    if (justClosedQuote && ch !== ',' && ch !== '\r' && ch !== '\n') {
      throw new Error('Unexpected character after closing quote in CSV field.');
    }

    if (ch === '"') {
      if (cell.length > 0) throw new Error('Unexpected quote inside unquoted CSV field.');
      inQuotes = true;
      justClosedQuote = false;
      i++;
    } else if (ch === ',') {
      row.push(cell);
      cell = '';
      justClosedQuote = false;
      i++;
    } else if (ch === '\r') {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = '';
      justClosedQuote = false;
      i += text[i + 1] === '\n' ? 2 : 1;
    } else if (ch === '\n') {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = '';
      justClosedQuote = false;
      i++;
    } else {
      cell += ch;
      i++;
    }
  }

  if (inQuotes) throw new Error('Unterminated quoted field in CSV.');
  if (cell.length > 0 || row.length > 0) {
    row.push(cell);
    rows.push(row);
  }
  return rows;
}

function hasUnneutralizedFormula(value: string): boolean {
  return FORMULA_CELL_START_RE.test(value) || FORMULA_LINE_START_RE.test(value);
}

function unescapeFormulaPrefix(value: string): string {
  return value.replace(FORMULA_UNESCAPE_START_RE, '$1').replace(FORMULA_UNESCAPE_LINE_RE, '$1$2');
}

function findMissingToken(text: string, allowed: Set<string>): string | undefined {
  for (const token of tokenize(text)) {
    if (!allowed.has(token)) return token;
  }
  return undefined;
}

/**
 * Independently verify an Issues List DOCX and/or CSV export against the
 * verified static redline DOCX.
 */
export async function checkIssuesList(input: IssuesListCheckInput): Promise<CheckReport> {
  const failAll = (message: string): CheckReport => ({
    output: 'issues-list',
    passed: false,
    checks: CHECKS_FOR['issues-list'].map((id) => fail(id, { message })),
  });

  if (!input.issuesListDocx && !input.issuesListCsv) {
    return failAll('No Issues List file (.docx or .csv) was provided to verify.');
  }

  let redlinePkg: DocxPackage;
  try {
    redlinePkg = await DocxPackage.open(input.staticRedlineDocx);
  } catch (error) {
    return failAll(`The verified static redline could not be opened (${describeError(error)}).`);
  }

  let originalTokens: Set<string>;
  let modifiedTokens: Set<string>;
  try {
    const colours = coloursFromLegendXml(redlinePkg);
    const rejected = readStories(redlinePkg, 'rejected', 'static', colours);
    const accepted = readStories(redlinePkg, 'accepted', 'static', colours);
    originalTokens = collectTokens(rejected, true);
    modifiedTokens = collectTokens(accepted, false);
  } catch (error) {
    return failAll(`The verified static redline text could not be read (${describeError(error)}).`);
  }

  let docxPkg: DocxPackage | undefined;
  let parsedDocx: ParsedDocx | undefined;
  let csvRows: string[][] | undefined;

  const structureCheck = (): CheckResult => {
    try {
      if (input.issuesListDocx) {
        if (!docxPkg) throw new Error('Issues List DOCX could not be opened.');
        const problems = structureProblems(docxPkg);
        if (problems.length > 0) {
          return fail('issues-list-structure', {
            message: problems[0]! + (problems.length > 1 ? ` (and ${problems.length - 1} more)` : ''),
          });
        }
        const tracked = leftoverTrackedChanges(docxPkg);
        if (tracked.length > 0) {
          return fail('issues-list-structure', {
            message: tracked[0]! + (tracked.length > 1 ? ` (and ${tracked.length - 1} more)` : ''),
          });
        }
        if (!input.originalName.trim() || !input.modifiedName.trim()) {
          return fail('issues-list-structure', {
            message: 'Both original and modified document names must be provided to verify the Issues List header.',
          });
        }
        parsedDocx = parseIssuesListDocx(docxPkg);
        const expectedOriginal = `Original: ${input.originalName}`;
        const expectedModified = `Modified: ${input.modifiedName}`;
        if (!parsedDocx.coverLines.includes(expectedOriginal)) {
          return fail('issues-list-structure', {
            message: 'The Issues List cover header does not name the original document.',
            expected: expectedOriginal,
          });
        }
        if (!parsedDocx.coverLines.includes(expectedModified)) {
          return fail('issues-list-structure', {
            message: 'The Issues List cover header does not name the modified document.',
            expected: expectedModified,
          });
        }
        if (parsedDocx.malformedRow) {
          return fail('issues-list-structure', { message: parsedDocx.malformedRow });
        }
        if (parsedDocx.tablePresent) {
          if (
            parsedDocx.headerCells.length !== DOCX_HEADERS.length ||
            DOCX_HEADERS.some((h, idx) => parsedDocx!.headerCells[idx] !== h)
          ) {
            return fail('issues-list-structure', {
              message: 'The Issues List Word table does not have the required 5-column header row.',
              expected: DOCX_HEADERS.join(' | '),
              found: parsedDocx.headerCells.join(' | '),
            });
          }
          if (parsedDocx.rows.length === 0) {
            return fail('issues-list-structure', {
              message: 'The Issues List Word table contains a header row with zero data rows.',
            });
          }
        } else {
          const hasEmptyNotice = parsedDocx.bodyLines.includes(EMPTY_STATE_NOTICE);
          const hasZeroScope = parsedDocx.coverLines.some((line) => EMPTY_SCOPE_RE.test(line));
          if (!hasEmptyNotice || !hasZeroScope) {
            return fail('issues-list-structure', {
              message: 'The Issues List Word file is missing its table without a valid zero-item empty state.',
            });
          }
        }
      }

      if (input.issuesListCsv) {
        const decoder = new TextDecoder('utf-8', { fatal: true });
        const text = decoder.decode(input.issuesListCsv);
        csvRows = parseCsvRfc4180(text);
        if (csvRows.length === 0) {
          return fail('issues-list-structure', { message: 'The Issues List CSV file is empty.' });
        }
        const header = csvRows[0]!;
        if (header.length !== CSV_HEADERS.length || CSV_HEADERS.some((h, idx) => header[idx] !== h)) {
          return fail('issues-list-structure', {
            message: 'The Issues List CSV header row does not match the required 7 columns.',
            expected: CSV_HEADERS.join(','),
            found: header.join(','),
          });
        }
        for (let r = 1; r < csvRows.length; r++) {
          const cols = csvRows[r]!;
          if (cols.length !== CSV_HEADERS.length) {
            return fail('issues-list-structure', {
              message: `CSV row ${r} has ${cols.length} columns instead of ${CSV_HEADERS.length}.`,
            });
          }
          for (let c = 1; c < CSV_HEADERS.length; c++) {
            if (hasUnneutralizedFormula(cols[c]!)) {
              return fail('issues-list-structure', {
                message: `CSV row ${r}, column ${c + 1} contains an un-neutralized spreadsheet formula prefix.`,
              });
            }
          }
          if (cols[6]!.trim() !== '') {
            return fail('issues-list-structure', {
              message: `CSV row ${r} column 7 ("Status / Client Notes") must be empty in generated exports.`,
            });
          }
        }
      }

      const checked: string[] = [];
      if (input.issuesListDocx) checked.push('DOCX');
      if (input.issuesListCsv) checked.push('CSV');
      return pass('issues-list-structure', `Verified structure and columns for ${checked.join(' and ')}.`);
    } catch (error) {
      return fail('issues-list-structure', { message: describeError(error) });
    }
  };

  if (input.issuesListDocx) {
    try {
      docxPkg = await DocxPackage.open(input.issuesListDocx);
    } catch (error) {
      return failAll(`The Issues List Word file could not be opened (${describeError(error)}).`);
    }
  }

  const structure = structureCheck();

  const fidelityCheck = (): CheckResult => {
    try {
      if (!structure.passed) {
        return fail('issues-list-fidelity', {
          message: 'Fidelity could not be confirmed because the structural check failed.',
        });
      }

      let docxCount: number | undefined;
      let csvCount: number | undefined;

      if (parsedDocx) {
        docxCount = parsedDocx.rows.length;
        for (const row of parsedDocx.rows) {
          if (row.origSide.trim() === row.modSide.trim()) {
            return fail('issues-list-fidelity', {
              message: 'A row in the Issues List Word table shows no difference between original and modified text.',
              where: `DOCX row ${row.rowNumber}`,
            });
          }
          const badOrig = findMissingToken(row.origSide, originalTokens);
          if (badOrig) {
            return fail('issues-list-fidelity', {
              message: 'Original text in the Issues List Word table does not appear in the original side of the verified redline.',
              where: `DOCX row ${row.rowNumber}`,
              found: badOrig,
            });
          }
          const badMod = findMissingToken(row.modSide, modifiedTokens);
          if (badMod) {
            return fail('issues-list-fidelity', {
              message: 'Modified text in the Issues List Word table does not appear in the modified side of the verified redline.',
              where: `DOCX row ${row.rowNumber}`,
              found: badMod,
            });
          }
        }
      }

      if (csvRows) {
        csvCount = csvRows.length - 1;
        for (let r = 1; r < csvRows.length; r++) {
          const cols = csvRows[r]!;
          const origSide = unescapeFormulaPrefix(cols[3]!);
          const modSide = unescapeFormulaPrefix(cols[4]!);
          if (origSide.trim() === modSide.trim()) {
            return fail('issues-list-fidelity', {
              message: 'A row in the Issues List CSV shows no difference between original and modified text.',
              where: `CSV row ${r}`,
            });
          }
          const badOrig = findMissingToken(origSide, originalTokens);
          if (badOrig) {
            return fail('issues-list-fidelity', {
              message: 'Original text in the Issues List CSV does not appear in the original side of the verified redline.',
              where: `CSV row ${r}`,
              found: badOrig,
            });
          }
          const badMod = findMissingToken(modSide, modifiedTokens);
          if (badMod) {
            return fail('issues-list-fidelity', {
              message: 'Modified text in the Issues List CSV does not appear in the modified side of the verified redline.',
              where: `CSV row ${r}`,
              found: badMod,
            });
          }
        }
      }

      if (docxCount !== undefined && csvCount !== undefined && docxCount !== csvCount) {
        return fail('issues-list-fidelity', {
          message: 'The DOCX and CSV Issues List exports do not contain the same number of rows.',
          expected: `${docxCount} row(s) matching DOCX`,
          found: `${csvCount} row(s) in CSV`,
        });
      }

      const rowCount = docxCount ?? csvCount ?? 0;
      return pass(
        'issues-list-fidelity',
        `Verified ${rowCount} issue row(s) against both sides of the static redline.`,
      );
    } catch (error) {
      return fail('issues-list-fidelity', { message: describeError(error) });
    }
  };

  const fidelity = fidelityCheck();
  const checks = [structure, fidelity];
  return {
    output: 'issues-list',
    passed: checks.length === CHECKS_FOR['issues-list'].length && checks.every((c) => c.passed),
    checks,
  };
}
