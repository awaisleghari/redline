/**
 * Clause-level Issues List builder for Pillar 1 PR 2.
 *
 * Groups consecutive changed blocks inside the same clause into one clean
 * logical review row, tags each row using PR 1's deterministic
 * `LegalInsightsReport`, and supports `'all'` vs `'material'` filtering
 * (skipping punctuation, whitespace, and capitalization-only edits).
 */
import { annotateClauseLabels, projectBlockText } from './context';
import { withOriginalNumbers } from './original-numbers';
import type { FigureCategory, IntelSpan, LegalInsightsDoc, LegalInsightsReport } from './types';

export type IssuesListFilter = 'all' | 'material';

export type IssuesListTag =
  | 'Dollar Figure'
  | 'Percentage / bps'
  | 'Deadline / Time'
  | 'Date'
  | 'Ratio / Multiplier'
  | 'Defined Term'
  | 'Defined-Term Ripple'
  | 'Broken Cross-Ref'
  | 'Shifted Cross-Ref'
  | 'Substantive Edit'
  | 'Punctuation / Spacing';

export interface IssuesListRow {
  itemNumber: number;
  clauseLabel: string;
  page: number;
  /** End page when a grouped clause spans multiple pages. */
  endPage: number;
  originalText: string;
  modifiedText: string;
  /** Ordered redlined spans for styled `.docx` rendering. */
  spans: IntelSpan[];
  tags: IssuesListTag[];
  /** True when the row contains only punctuation, whitespace, or capitalization edits. */
  isMinor: boolean;
}

export interface IssuesListOptions {
  filter?: IssuesListFilter;
  meta?: LegalInsightsDoc['meta'];
}

export interface IssuesListSummary {
  filter: IssuesListFilter;
  rows: IssuesListRow[];
  totalRows: number;
  materialRows: number;
  skippedMinorRows: number;
  meta?: LegalInsightsDoc['meta'];
}

const FIGURE_TAG: Record<FigureCategory, IssuesListTag> = {
  currency: 'Dollar Figure',
  percentage: 'Percentage / bps',
  duration: 'Deadline / Time',
  date: 'Date',
  threshold: 'Ratio / Multiplier',
};

const TAG_ORDER: readonly IssuesListTag[] = [
  'Dollar Figure',
  'Percentage / bps',
  'Deadline / Time',
  'Date',
  'Ratio / Multiplier',
  'Defined Term',
  'Defined-Term Ripple',
  'Broken Cross-Ref',
  'Shifted Cross-Ref',
  'Substantive Edit',
  'Punctuation / Spacing',
];

function stripPunctAndSpaces(text: string): string {
  return text.replace(/[^\p{L}\p{N}\p{Sc}\p{Sm}%‰§°-]+/gu, '').toLowerCase();
}

/** The numbers of a text as they are written: "1.5" and "15" are two numbers, not one with a full stop more. */
const numbersIn = (text: string): string => (text.match(/\p{N}+(?:[.,:/]\p{N}+)*/gu) ?? []).join(' ');

function isMinorOnlyChange(originalText: string, modifiedText: string): boolean {
  return numbersIn(originalText) === numbersIn(modifiedText) && stripPunctAndSpaces(originalText) === stripPunctAndSpaces(modifiedText);
}

function joinWithBreak(existing: string, next: string): string {
  if (!existing) return next;
  if (!next) return existing;
  return `${existing}\n${next}`;
}

/**
 * Group changed blocks by clause and enrich them with deterministic category
 * tags from `LegalInsightsReport`.
 */
export function buildIssuesList(
  doc: LegalInsightsDoc,
  report: LegalInsightsReport,
  opts: IssuesListOptions = {},
): IssuesListSummary {
  const filter: IssuesListFilter = opts.filter ?? 'all';
  const annotated = annotateClauseLabels(withOriginalNumbers(doc.blocks));

  // Build quick lookup sets keyed by blockIndex for PR 1 findings.
  const tagsByBlock = new Map<number, Set<IssuesListTag>>();
  const addTag = (blockIndex: number, tag: IssuesListTag): void => {
    if (blockIndex < 0) return;
    let set = tagsByBlock.get(blockIndex);
    if (!set) {
      set = new Set<IssuesListTag>();
      tagsByBlock.set(blockIndex, set);
    }
    set.add(tag);
  };

  for (const fig of report.figures) {
    addTag(fig.jump.blockIndex, FIGURE_TAG[fig.category]);
  }
  for (const term of report.definedTerms) {
    addTag(term.definitionJump.blockIndex, 'Defined Term');
    for (const usage of term.usages) {
      addTag(usage.jump.blockIndex, 'Defined-Term Ripple');
    }
  }
  for (const xref of report.crossRefs) {
    addTag(
      xref.jump.blockIndex,
      xref.reasonKind === 'shifted' ? 'Shifted Cross-Ref' : 'Broken Cross-Ref',
    );
  }

  interface RawGroup {
    clauseLabel: string;
    page: number;
    endPage: number;
    originalText: string;
    modifiedText: string;
    spans: IntelSpan[];
    tags: Set<IssuesListTag>;
    hasSubstantiveTextChange: boolean;
  }

  const groups: RawGroup[] = [];

  for (const labelled of annotated) {
    // A number that Word counts itself is no text of the document, so it is not quoted: the clause column names the clause.
    const block = { ...labelled, spans: labelled.spans.filter((span) => !span.isAutoNumber && !span.isOldNumber) };
    const proj = projectBlockText(block);
    if (!proj.hasChange) continue;

    const origTrim = proj.originalText.trim();
    const modTrim = proj.modifiedText.trim();
    if (!origTrim && !modTrim) continue;
    if (origTrim === modTrim) continue;

    const clauseLabel = block.clauseLabel ?? 'Preamble';
    const blockTags = tagsByBlock.get(block.index);
    const blockMinor = isMinorOnlyChange(origTrim, modTrim);

    const prev = groups[groups.length - 1];
    // Words that only moved within a clause are cut in one row and added in another: in a single row they would look unchanged.
    const shouldMerge =
      !!prev &&
      prev.clauseLabel === clauseLabel &&
      joinWithBreak(prev.originalText, origTrim) !== joinWithBreak(prev.modifiedText, modTrim);

    if (shouldMerge) {
      prev.endPage = Math.max(prev.endPage, block.page);
      prev.originalText = joinWithBreak(prev.originalText, origTrim);
      prev.modifiedText = joinWithBreak(prev.modifiedText, modTrim);
      if (prev.spans.length > 0 && block.spans.length > 0) {
        prev.spans.push({ op: 'equal', text: '\n', page: block.page });
      }
      for (const s of block.spans) prev.spans.push({ ...s });
      if (blockTags) {
        for (const t of blockTags) prev.tags.add(t);
      }
      if (!blockMinor) prev.hasSubstantiveTextChange = true;
    } else {
      const tags = new Set<IssuesListTag>(blockTags ?? []);
      groups.push({
        clauseLabel,
        page: block.page,
        endPage: block.page,
        originalText: origTrim,
        modifiedText: modTrim,
        spans: block.spans.map((s) => ({ ...s })),
        tags,
        hasSubstantiveTextChange: !blockMinor,
      });
    }
  }

  const allRows: IssuesListRow[] = groups.map((g, idx) => {
    const hasSpecificMaterialTag =
      g.tags.has('Dollar Figure') ||
      g.tags.has('Percentage / bps') ||
      g.tags.has('Deadline / Time') ||
      g.tags.has('Date') ||
      g.tags.has('Ratio / Multiplier') ||
      g.tags.has('Defined Term') ||
      g.tags.has('Broken Cross-Ref') ||
      g.tags.has('Shifted Cross-Ref');

    const isMinor = !g.hasSubstantiveTextChange && !hasSpecificMaterialTag;
    if (isMinor) {
      g.tags.clear();
      g.tags.add('Punctuation / Spacing');
    } else if (g.tags.size === 0 || (!hasSpecificMaterialTag && g.tags.size === 1 && g.tags.has('Defined-Term Ripple'))) {
      g.tags.add('Substantive Edit');
    }

    const sortedTags = TAG_ORDER.filter((t) => g.tags.has(t));
    return {
      itemNumber: idx + 1,
      clauseLabel: g.clauseLabel,
      page: g.page,
      endPage: g.endPage,
      originalText: g.originalText,
      modifiedText: g.modifiedText,
      spans: g.spans,
      tags: sortedTags,
      isMinor,
    };
  });

  const materialRows = allRows.filter((r) => !r.isMinor).length;
  const filteredRows =
    filter === 'material'
      ? allRows
          .filter((r) => !r.isMinor)
          .map((row, idx) => ({ ...row, itemNumber: idx + 1 }))
      : allRows;

  return {
    filter,
    rows: filteredRows,
    totalRows: allRows.length,
    materialRows,
    skippedMinorRows: filter === 'material' ? allRows.length - filteredRows.length : 0,
    meta: opts.meta ?? doc.meta,
  };
}
