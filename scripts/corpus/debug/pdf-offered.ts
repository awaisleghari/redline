// pdf-offered.ts <folder of contracts> <results.jsonl>: each contract through the page's own path: ordinary edits, both
// Word files, and (where the static redline passed its checks) the PDF by runPdf with the real converter (port 8099).
// Records whether a PDF was offered, whether its own comparison matched, its size and the time taken.
import { appendFileSync, existsSync, readdirSync, readFileSync } from 'node:fs';
import { initialize } from 'docxodus/core';
import { runPdf } from '../../../src/app/flow';
import { checkPdfComplete, checkStaticRedline } from '../../../src/checker';
import { acceptTrackedChanges } from '../../../src/producer/accept-changes';
import { makeStaticRedline } from '../../../src/producer/make-static-redline';
import { makePrintCopy } from '../../../src/producer/print-copy';
import { produceTrackedChanges } from '../../../src/producer/produce';
import { mutate } from '../mutate';
const [folder, out] = process.argv.slice(2);
await initialize();
const done = new Set(existsSync(out!) ? readFileSync(out!, 'utf8').split('\n').filter(Boolean).map((l) => JSON.parse(l).file) : []);
const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '1 December 2026 at 12:00 (UTC+00:00)' };
for (const file of readdirSync(folder!).filter((n) => n.toLowerCase().endsWith('.docx')).sort()) {
  if (done.has(file)) continue;
  const row: Record<string, unknown> = { file };
  try {
    const seed = [...file].reduce((h, c) => (Math.imul(h, 31) + c.charCodeAt(0)) >>> 0, 7);
    const original = new Uint8Array(readFileSync(`${folder}/${file}`));
    const modified = (await mutate(await acceptTrackedChanges(original), seed)).docx;
    const made = await makeStaticRedline(await produceTrackedChanges(original, modified), original, COVER);
    row.staticPassed = (await checkStaticRedline({ original, modified, output: made.docx, ...COVER })).passed;
    if (row.staticPassed) {
      const started = Date.now();
      let status = 0;
      const result = await runPdf(made.docx, {
        convert: async (docx) => {
          const copy = await makePrintCopy(docx);
          row.sentMb = Number((copy.length / 1048576).toFixed(2));
          const reply = await fetch('http://127.0.0.1:8099/convert', { method: 'POST', headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }, body: new Blob([copy.slice().buffer]) });
          status = reply.status;
          if (!reply.ok) throw new Error((await reply.text()).slice(0, 200));
          return new Uint8Array(await reply.arrayBuffer());
        },
        check: (input) => checkPdfComplete(input),
      });
      row.status = status;
      row.offered = !!result.file;
      row.matched = result.matched;
      row.pdfMb = result.file ? Number((result.file.length / 1048576).toFixed(2)) : 0;
      row.seconds = Number(((Date.now() - started) / 1000).toFixed(1));
      if (!result.file) row.why = result.report.checks[0]?.failure?.message;
    }
  } catch (error) {
    row.error = String(error).slice(0, 300);
  }
  appendFileSync(out!, JSON.stringify(row) + '\n');
  console.log(file.slice(0, 60).padEnd(60), 'static', row.staticPassed, 'offered', row.offered, 'matched', row.matched, row.seconds ?? '', row.error ?? row.why ?? '');
}
