/**
 * Independent Checker gate for Issues List exports (.docx and .csv).
 *
 * Re-reads the verified static redline DOCX and the exported Issues List
 * artifacts from raw bytes with zero imports from `src/producer/` or
 * `src/app/`. Fails closed on any missing input, malformed archive/CSV,
 * leftover tracked changes, invented tokens, identical non-change rows, or
 * row-count mismatch between DOCX and CSV.
 */
import { NS } from '../common/namespaces';
import { DELETED_LEGEND, INSERTED_LEGEND, leftoverTrackedChanges } from './detail-checks';
import { DELETED_COLOUR, INSERTED_COLOUR, STANDARD_COLOURS, staticKindOf, Styles, type ChangeColours, type StaticKind } from './formatting';
import { DocxPackage, PackageError } from './package';
import { CHECK_TITLES, CHECKS_FOR, type CheckFailure, type CheckId, type CheckReport, type CheckResult } from './report';
import { readStories, type StoryReading } from './stories';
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

const FORMULA_UNESCAPE_RE = /^'([=+\-@\t\r])/;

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

function coloursFromLegend(reading: StoryReading): ChangeColours {
  const legendHas = (line: string): boolean =>
    reading.stories.some((story) => story.key === 'body' && story.paragraphs.slice(0, 30).includes(line));
  return {
    inserted: legendHas(INSERTED_LEGEND.alternative) ? INSERTED_COLOUR.alternative : INSERTED_COLOUR.standard,
    deleted: legendHas(DELETED_LEGEND.alternative) ? DELETED_COLOUR.alternative : DELETED_COLOUR.standard,
  };
}

function normalizeText(text: string): string {
  return text
    .normalize('NFKC')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u2010\u2011\u2013\u2014\u2212]/g, '-')
    .replace(/\u00a0/g, ' ')
    .toLowerCase();
}

function tokenize(text: string): string[] {
  const matches = normalizeText(text).match(/\p{N}+(?:[.,]\p{N}+)*|[\p{L}\p{N}]+/gu);
  return matches ?? [];
}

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
      add(para.text);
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

function resolveRunKind(rPr: XmlElement | undefined, pStyle: string | undefined, styles: Styles): StaticKind | undefined {
  const direct = staticKindOf(rPr, STANDARD_COLOURS);
  if (direct) return direct;
  const look = styles.effectiveLook(rPr, pStyle);
  if (look.color === DELETED_COLOUR.standard && look.strike) return 'deleted';
  if (look.color === INSERTED_COLOUR.standard && look.doubleUnderline) return 'inserted';
  return undefined;
}

interface ParsedDocxRow {
  rowNumber: number;
  origSide: string;
  modSide: string;
}

function extractSummaryCellSides(cell: XmlElement, styles: Styles): { origSide: string; modSide: string } {
  const origParts: string[] = [];
  const modParts: string[] = [];

  const paras = cell.children.filter((c) => is(c, W, 'p'));
  paras.forEach((p, pIdx) => {
    if (pIdx > 0) {
      origParts.push('\n');
      modParts.push('\n');
    }
    const pPr = child(p, W, 'pPr');
    const pStyleEl = pPr && child(pPr, W, 'pStyle');
    const pStyle = pStyleEl ? attribute(pStyleEl, W, 'val') : undefined;

    for (const c of p.children) {
      if (!is(c, W, 'r')) continue;
      const rPr = child(c, W, 'rPr');
      const kind = resolveRunKind(rPr, pStyle, styles);
      const text = collectParagraphText(c);
      if (!text) continue;
      if (kind === 'deleted' || kind === 'movedFrom') {
        origParts.push(text);
      } else if (kind === 'inserted' || kind === 'movedTo') {
        modParts.push(text);
      } else {
        origParts.push(text);
        modParts.push(text);
      }
    }
  });

  return { origSide: origParts.join(''), modSide: modParts.join('') };
}

interface ParsedDocx {
  bodyText: string;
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
  const bodyText = collectElementText(body);
  const tbl = child(body, W, 'tbl');
  if (!tbl) {
    return { bodyText, tablePresent: false, headerCells: [], rows: [] };
  }

  const trs = tbl.children.filter((c) => is(c, W, 'tr'));
  if (trs.length === 0) {
    return { bodyText, tablePresent: true, headerCells: [], rows: [] };
  }

  const headerTcs = trs[0]!.children.filter((c) => is(c, W, 'tc'));
  const headerCells = headerTcs.map((tc) => collectElementText(tc).trim());

  const rows: ParsedDocxRow[] = [];
  for (let i = 1; i < trs.length; i++) {
    const tcs = trs[i]!.children.filter((c) => is(c, W, 'tc'));
    if (tcs.length !== DOCX_HEADERS.length) {
      return {
        bodyText,
        tablePresent: true,
        headerCells,
        rows,
        malformedRow: `Row ${i} has ${tcs.length} columns instead of ${DOCX_HEADERS.length}.`,
      };
    }
    const { origSide, modSide } = extractSummaryCellSides(tcs[2]!, styles);
    rows.push({ rowNumber: i, origSide, modSide });
  }

  return { bodyText, tablePresent: true, headerCells, rows };
}

/** Strict RFC-4180 CSV parser (handles quoted cells, escaped quotes, embedded CR/LF). */
function parseCsvRfc4180(raw: string): string[][] {
  const text = raw.startsWith('\uFEFF') ? raw.slice(1) : raw;
  if (text.length === 0) return [];

  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let inQuotes = false;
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
          i++;
        }
      } else {
        cell += ch;
        i++;
      }
      continue;
    }

    if (ch === '"') {
      if (cell.length > 0) throw new Error('Unexpected quote inside unquoted CSV field.');
      inQuotes = true;
      i++;
    } else if (ch === ',') {
      row.push(cell);
      cell = '';
      i++;
    } else if (ch === '\r') {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = '';
      i += text[i + 1] === '\n' ? 2 : 1;
    } else if (ch === '\n') {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = '';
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

function unescapeFormulaPrefix(value: string): string {
  return value.replace(FORMULA_UNESCAPE_RE, '$1');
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
    const standard = readStories(redlinePkg, 'all', 'static');
    const colours = coloursFromLegend(standard);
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
        parsedDocx = parseIssuesListDocx(docxPkg);
        if (input.originalName && !parsedDocx.bodyText.includes(input.originalName)) {
          return fail('issues-list-structure', {
            message: 'The Issues List header does not name the original document.',
            expected: input.originalName,
          });
        }
        if (input.modifiedName && !parsedDocx.bodyText.includes(input.modifiedName)) {
          return fail('issues-list-structure', {
            message: 'The Issues List header does not name the modified document.',
            expected: input.modifiedName,
          });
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
          if (parsedDocx.malformedRow) {
            return fail('issues-list-structure', { message: parsedDocx.malformedRow });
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
          if (csvRows[r]!.length !== CSV_HEADERS.length) {
            return fail('issues-list-structure', {
              message: `CSV row ${r} has ${csvRows[r]!.length} columns instead of ${CSV_HEADERS.length}.`,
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
