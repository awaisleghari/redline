/**
 * Schema validation of every generated output (check 7 in PLAN.md), using
 * Microsoft's Open XML SDK validator through the small .NET tool in
 * scripts/validate-docx/. Needs the .NET 10 SDK (`dotnet`).
 *
 * Writes, for every generated pair and for the 100-page contract, the two
 * uploads, the tracked-changes output and the static redline to a temporary folder, validates them
 * all, and fails if any OUTPUT is invalid. Uploads are validated too, so that
 * a problem inherited from an upload can be told apart from one the engine
 * introduced; an invalid upload is reported but is not our failure.
 *
 * Usage: npm run test:schema
 */
import { spawnSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { compareDocuments, initialize } from 'docxodus/core';
import { unzip, zip } from '../src/common/zip';
import { buildStaticRedlineDocx } from '../src/producer/local-exporters';
import {
  analyzeLegalInsights,
  buildIssuesList,
  buildIssuesListDocx,
  fromPdfCompareOutput,
} from '../src/producer/legal-intel';
import { makeStaticRedline } from '../src/producer/make-static-redline';
import { scrubDocx } from '../src/producer/scrub-docx';
import type { PdfCompareOutput } from '../src/producer/pdf-protocol';
import { REVISION_AUTHOR } from '../src/producer/protocol';
import { buildDirtyDocx } from '../tests/fixtures/dirty-docx';
import { buildLargeContract } from '../tests/fixtures/large';
import { ALL_PAIR_SPECS, CHECK_ONLY_PAIRS, buildPair, pairById } from '../tests/fixtures/pairs';

function samplePhase1Diff(): PdfCompareOutput {
  return {
    orig_tokens: 6,
    mod_tokens: 7,
    body_hunks: [],
    footnote_hunks: [],
    counts: { insertions: 2, deletions: 1, moves: 1 },
    page_map: [{ orig_page: 1, mod_page: 1, kind: 'matched' }],
    typography: {
      page_width_pt: 612,
      page_height_pt: 792,
      margin_left_pt: 72,
      margin_right_pt: 72,
      margin_top_pt: 72,
      margin_bottom_pt: 72,
      body_font_family: 'Arial',
      body_font_size_pt: 12,
      body_line_height_pt: 15,
    },
    body_blocks: [
      {
        id: 1,
        kind: 'Heading',
        level: 1,
        stream: 'body',
        align: 'center',
        font_size_pt: 14,
        hunks: [
          {
            op: 'equal',
            stream: 'body',
            move_id: null,
            text: '1. SCOPE',
            normalized: '1 scope',
            token_count: 2,
            orig_boxes: [],
            mod_boxes: [],
            runs: [{ text: '1. SCOPE', bold: true, italic: false, font_size: 14, font_family: 'Arial' }],
          },
        ],
      },
      {
        id: 2,
        kind: 'Paragraph',
        level: null,
        stream: 'body',
        align: 'justify',
        indent_left_pt: 36,
        first_line_indent_pt: -18,
        space_before_pt: 4,
        space_after_pt: 10,
        line_height_pt: 15,
        font_size_pt: 12,
        hunks: [
          {
            op: 'delete',
            stream: 'body',
            move_id: null,
            text: 'thirty',
            normalized: 'thirty',
            token_count: 1,
            orig_boxes: [],
            mod_boxes: [],
            runs: [{ text: 'thirty', bold: false, italic: true, font_size: 12, font_family: 'Arial' }],
          },
          {
            op: 'insert',
            stream: 'body',
            move_id: null,
            text: 'forty five',
            normalized: 'forty five',
            token_count: 2,
            orig_boxes: [],
            mod_boxes: [],
            runs: [{ text: 'forty five', bold: true, italic: false, font_size: 12, font_family: 'Arial' }],
          },
          {
            op: 'move_from',
            stream: 'body',
            move_id: 1,
            text: 'Confidentiality clause moved away.',
            normalized: 'confidentiality clause moved away',
            token_count: 3,
            orig_boxes: [],
            mod_boxes: [],
          },
          {
            op: 'move_to',
            stream: 'body',
            move_id: 1,
            text: 'Confidentiality clause moved away.',
            normalized: 'confidentiality clause moved away',
            token_count: 3,
            orig_boxes: [],
            mod_boxes: [],
          },
        ],
      },
      {
        id: 3,
        kind: 'TableRow',
        level: null,
        stream: 'body',
        hunks: [],
        cells: [
          [{ op: 'equal', stream: 'body', move_id: null, text: 'By:', normalized: 'by', token_count: 1, orig_boxes: [], mod_boxes: [] }],
          [{ op: 'insert', stream: 'body', move_id: null, text: 'Director', normalized: 'director', token_count: 1, orig_boxes: [], mod_boxes: [] }],
        ],
      },
    ],
    footnote_blocks: [
      {
        id: 4,
        kind: 'Paragraph',
        level: null,
        stream: 'footnote',
        hunks: [{ op: 'equal', stream: 'footnote', move_id: null, text: 'Subject to Schedule 1.', normalized: 'subject to schedule 1', token_count: 4, orig_boxes: [], mod_boxes: [] }],
      },
    ],
  };
}

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const folder = mkdtempSync(join(tmpdir(), 'redline-schema-'));

try {
  await initialize();
  const pairs: { id: string; original: Uint8Array; modified: Uint8Array }[] = [];
  for (const spec of ALL_PAIR_SPECS) pairs.push({ id: spec.id, ...(await buildPair(spec)) });
  // ...and the pairs whose changes are of paragraph marks alone, so that the paragraph break note is validated as well (Stage 9).
  for (const { id } of CHECK_ONLY_PAIRS.filter((pair) => /paragraph|empty/.test(pair.id))) pairs.push({ id, ...(await buildPair(pairById(id))) });
  pairs.push({ id: 'large-contract', ...(await buildLargeContract()) });
  for (const pair of pairs) {
    writeFileSync(join(folder, `${pair.id}.upload-original.docx`), pair.original);
    writeFileSync(join(folder, `${pair.id}.upload-modified.docx`), pair.modified);
    const tracked = await compareDocuments(pair.original, pair.modified, { authorName: REVISION_AUTHOR });
    writeFileSync(join(folder, `${pair.id}.output-tracked.docx`), tracked);
    const staticRedline = await makeStaticRedline(tracked, pair.original, { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '23 November 2026 at 14:05 (UTC+00:00)' });
    writeFileSync(join(folder, `${pair.id}.output-static.docx`), staticRedline.docx);
  }
  const phase1Diff = samplePhase1Diff();
  const phase1Meta = {
    originalName: 'original.pdf',
    modifiedName: 'modified.pdf',
    comparedAt: '14 December 2026 at 19:30 (UTC+00:00)',
  };
  const phase1Static = await buildStaticRedlineDocx(phase1Diff, phase1Meta);
  writeFileSync(join(folder, 'phase1-local-static.output-static.docx'), phase1Static);

  const insightsDoc = fromPdfCompareOutput(phase1Diff, { meta: { ...phase1Meta, pairKind: 'pdf-pdf' } });
  const insightsReport = analyzeLegalInsights(insightsDoc);
  const issuesSummary = buildIssuesList(insightsDoc, insightsReport, { filter: 'all', meta: insightsDoc.meta });
  const issuesListDocx = await buildIssuesListDocx(issuesSummary);
  writeFileSync(join(folder, 'pillar1-issues-list.output-issues-list.docx'), issuesListDocx);

  const dirtyDocx = await buildDirtyDocx();
  const scrubbedResult = await scrubDocx(dirtyDocx, { removeHiddenText: true });
  writeFileSync(join(folder, 'pillar1-scrubbed.output-scrubbed.docx'), scrubbedResult.docx);

  // The validator must have teeth: one deliberately schema-invalid file (an
  // element Word does not define, inside a run) has to be reported as invalid.
  const sample = await unzip(await compareDocuments(pairs[0]!.original, pairs[0]!.modified, { authorName: REVISION_AUTHOR }));
  const documentXml = new TextDecoder().decode(sample.get('word/document.xml')!);
  if (!documentXml.includes('<w:r><w:t')) throw new Error('schema-check: could not build the invalid control file');
  sample.set('word/document.xml', new TextEncoder().encode(documentXml.replace('<w:r><w:t', '<w:r><w:notARealElement/><w:t')));
  writeFileSync(join(folder, 'zz-control.deliberately-invalid.docx'), await zip(sample));

  const run = spawnSync('dotnet', ['run', '-c', 'Release', '--project', join(root, 'scripts', 'validate-docx'), '--', folder], {
    encoding: 'utf8',
    env: { ...process.env, DOTNET_CLI_TELEMETRY_OPTOUT: '1', DOTNET_NOLOGO: '1' },
  });
  if (run.error) {
    console.error(`schema-check: could not run "dotnet" (${run.error.message}). Install the .NET 10 SDK: apt-get install -y dotnet-sdk-10.0`);
    process.exit(2);
  }
  const lines = run.stdout.split('\n');
  const verdicts = lines.filter((line) => /^(VALID  |INVALID) /.test(line));
  const control = verdicts.filter((line) => line.includes('zz-control.'));
  if (verdicts.length !== pairs.length * 4 + 4 || control.length !== 1) {
    console.error(run.stdout, run.stderr);
    console.error(`schema-check: expected ${pairs.length * 4 + 4} verdicts, got ${verdicts.length}`);
    process.exit(2);
  }
  if (!control[0]!.startsWith('INVALID')) {
    console.error('schema-check: FAILED: the validator accepted a deliberately invalid file, so its verdicts cannot be trusted.');
    process.exit(1);
  }
  verdicts.splice(verdicts.indexOf(control[0]!), 1);
  const invalidOutputs = verdicts.filter((line) => line.startsWith('INVALID') && line.includes('.output-'));
  const invalidUploads = verdicts.filter((line) => line.startsWith('INVALID') && line.includes('.upload-'));
  if (invalidOutputs.length > 0 || invalidUploads.length > 0) console.log(run.stdout);
  console.log(`schema-check: ${verdicts.length} files validated with the Open XML SDK: ${pairs.length * 2 + 3} outputs (including Phase 1 local static redline, Pillar 1 Issues List, and Pillar 1 scrubbed DOCX), ${pairs.length * 2} uploads.`);
  if (invalidUploads.length > 0) console.log(`schema-check: note: ${invalidUploads.length} generated upload(s) are themselves invalid (a test-fixture matter, not an output failure).`);
  if (invalidOutputs.length > 0) {
    console.error(`schema-check: FAILED: ${invalidOutputs.length} output(s) do not validate.`);
    process.exit(1);
  }
  console.log('schema-check: every output validates against the Office Open XML schema (and the deliberately invalid control file was rejected).');
} finally {
  rmSync(folder, { recursive: true, force: true });
}
