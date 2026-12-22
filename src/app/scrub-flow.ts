/**
 * Fail-closed orchestration helper for scrubbing metadata from a `.docx`.
 *
 * Releases scrubbed `.docx` bytes ONLY when the independent Checker returns
 * `output === 'scrubbed-docx'`, `passed === true`, `checks.length === 3`, and
 * all 3 required checks pass.
 */
import type { CheckReport, ScrubDocxCheckInput } from '../checker';
import type { ScrubDocxOptions, ScrubDocxReport, ScrubDocxResult } from '../producer/scrub-docx';

export interface RunScrubDocxInput {
  originalDocx: Uint8Array;
  removeHiddenText?: boolean;
}

export interface RunScrubDocxDeps {
  scrubDocx: (docx: Uint8Array, options?: ScrubDocxOptions) => Promise<ScrubDocxResult>;
  checkScrubbedDocx: (input: ScrubDocxCheckInput) => Promise<CheckReport>;
}

export interface RunScrubDocxResult {
  docx?: Uint8Array;
  scrubReport: ScrubDocxReport;
  checkReport: CheckReport;
}

const REQUIRED_CHECKS = ['scrub-content-intact', 'scrub-metadata-clean', 'scrub-structure'] as const;

function hasAllRequiredPasses(report: CheckReport): boolean {
  if (report.output !== 'scrubbed-docx' || !report.passed) return false;
  if (report.checks.length !== REQUIRED_CHECKS.length || !report.checks.every((c) => c.passed)) return false;
  return REQUIRED_CHECKS.every((id) => report.checks.some((c) => c.id === id && c.passed));
}

export async function runScrubDocx(
  input: RunScrubDocxInput,
  deps: RunScrubDocxDeps,
): Promise<RunScrubDocxResult> {
  const scrubbed = await deps.scrubDocx(input.originalDocx, { removeHiddenText: input.removeHiddenText });
  const checkReport = await deps.checkScrubbedDocx({
    originalDocx: input.originalDocx,
    scrubbedDocx: scrubbed.docx,
    removeHiddenText: input.removeHiddenText,
  });

  if (!hasAllRequiredPasses(checkReport)) {
    return { scrubReport: scrubbed.report, checkReport };
  }

  return {
    docx: scrubbed.docx,
    scrubReport: scrubbed.report,
    checkReport,
  };
}
