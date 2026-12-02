// pdf-complete-all.ts <folder of dirs holding static.docx> [converter url]: each static redline through the print copy
// and the converter (default: port 8099), then the page's own check (all of the redline's text is in the PDF).
import { existsSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { checkPdfComplete } from '../../../src/checker';
import { makePrintCopy } from '../../../src/producer/print-copy';
const [folder, url = 'http://127.0.0.1:8099/convert'] = process.argv.slice(2);
let offered = 0, passed = 0, total = 0, slowest = 0;
for (const name of readdirSync(folder!).sort()) {
  const path = `${folder}/${name}/static.docx`;
  if (!existsSync(path)) continue;
  total++;
  const redline = new Uint8Array(readFileSync(path));
  const started = Date.now();
  const reply = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }, body: new Blob([(await makePrintCopy(redline)).slice().buffer]) });
  const seconds = (Date.now() - started) / 1000;
  slowest = Math.max(slowest, seconds);
  if (!reply.ok) { console.log('NO PDF', name, reply.status); continue; }
  offered++;
  const pdf = new Uint8Array(await reply.arrayBuffer());
  writeFileSync(`${folder}/${name}/final.pdf`, pdf);
  const report = await checkPdfComplete({ staticRedline: redline, pdf });
  if (report.passed) passed++;
  else console.log('short', name.slice(0, 50), report.checks[0]!.failure?.found ?? report.checks[0]!.failure?.message);
}
console.log(`${total} redlines: ${offered} PDFs returned, ${passed} hold all of the redline's text; slowest conversion ${slowest.toFixed(1)}s`);
