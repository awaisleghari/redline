/**
 * Fail-closed orchestration helper for exporting an Issues List (.docx / .csv).
 *
 * Designed so the UI layer (Claude's workspace rework) can wire the Export menu
 * without ever bypassing the independent Checker gate: files are released only
 * when the Checker returns `output === 'issues-list'`, `passed === true`, and
 * both required checks pass.
 */
import type { CheckReport, IssuesListCheckInput } from '../checker';
import type { IssuesListSummary } from '../producer/legal-intel';

export type IssuesListFormat = 'docx' | 'csv' | 'both';

export interface RunIssuesListExportInput {
  staticRedlineDocx: Uint8Array;
  originalName: string;
  modifiedName: string;
  format: IssuesListFormat;
  summary: IssuesListSummary;
}

export interface RunIssuesListExportDeps {
  buildDocx: (summary: IssuesListSummary) => Promise<Uint8Array>;
  buildCsv: (summary: IssuesListSummary) => Uint8Array;
  checkIssuesList: (input: IssuesListCheckInput) => Promise<CheckReport>;
}

export interface RunIssuesListExportResult {
  report: CheckReport;
  docx?: Uint8Array;
  csv?: Uint8Array;
}

const REQUIRED_CHECKS = ['issues-list-structure', 'issues-list-fidelity'] as const;

function hasAllRequiredPasses(report: CheckReport): boolean {
  if (report.output !== 'issues-list' || !report.passed) return false;
  if (report.checks.length !== REQUIRED_CHECKS.length || !report.checks.every((c) => c.passed)) return false;
  return REQUIRED_CHECKS.every((id) => report.checks.some((c) => c.id === id && c.passed));
}

export async function runIssuesListExport(
  input: RunIssuesListExportInput,
  deps: RunIssuesListExportDeps,
): Promise<RunIssuesListExportResult> {
  const docx = input.format === 'docx' || input.format === 'both' ? await deps.buildDocx(input.summary) : undefined;
  const csv = input.format === 'csv' || input.format === 'both' ? deps.buildCsv(input.summary) : undefined;

  const report = await deps.checkIssuesList({
    staticRedlineDocx: input.staticRedlineDocx,
    originalName: input.originalName,
    modifiedName: input.modifiedName,
    issuesListDocx: docx,
    issuesListCsv: csv,
  });

  if (!hasAllRequiredPasses(report)) {
    return { report };
  }

  return { report, docx, csv };
}
