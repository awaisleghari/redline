/**
 * Shadow-mode benchmark: compares the existing `docxodus` pipeline
 * (`produceTrackedChanges`) side-by-side against our new native Rust WASM core
 * (`redline-docx-core`).
 *
 * Also validates every Rust-produced output (round-tripped uploads, tracked
 * changes, static redlines) against Microsoft's Open XML SDK validator
 * (`scripts/validate-docx`), including a deliberately invalid control file.
 *
 * Usage:
 *   npx tsx scripts/benchmark-rust-vs-docxodus.ts [--samples <dir>] [--corpus <dir>]
 */
import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { gzipSync } from 'node:zlib';
import { initialize } from 'docxodus/core';
import { checkStaticRedline, checkTrackedChanges } from '../src/checker';
import { unzip, zip } from '../src/common/zip';
import initDocxWasm, { compare_docx, roundtrip_docx } from '../src/producer/docx-wasm/docx_compare_wasm.js';
import { makeStaticRedline } from '../src/producer/make-static-redline';
import { produceTrackedChanges } from '../src/producer/produce';
import { buildLargeContract } from '../tests/fixtures/large';
import { ALL_PAIR_SPECS, CHECK_ONLY_PAIRS, buildPair, pairById } from '../tests/fixtures/pairs';
import {
  withClauseStyle,
  withDocumentWideSpaces,
  withNoteInTable,
  withSections,
  withSvgPicture,
} from '../tests/fixtures/real-world';
import { markedIn, trueDifference } from './corpus/measure';
import { mutate } from './corpus/mutate';

const COVER = {
  originalName: 'original.docx',
  modifiedName: 'modified.docx',
  comparedAt: '23 December 2026 at 00:00 (UTC+00:00)',
};
const RUST_OPTS = JSON.stringify({ date: '2026-12-23T00:00:00Z' });

function parseArg(flag: string): string | undefined {
  const idx = process.argv.indexOf(flag);
  return idx >= 0 ? process.argv[idx + 1] : undefined;
}

const samplesDir = parseArg('--samples');
const corpusDir = parseArg('--corpus');
const verbose = process.argv.includes('--verbose');
const root = join(dirname(fileURLToPath(import.meta.url)), '..');

interface EngineStats {
  trackedPass: number;
  staticPass: number;
  totalMs: number;
  largeMs: number;
  peakRssMb: number;
  trueWords: number;
  markedWords: number;
  errors: string[];
}

function emptyStats(): EngineStats {
  return {
    trackedPass: 0,
    staticPass: 0,
    totalMs: 0,
    largeMs: 0,
    peakRssMb: 0,
    trueWords: 0,
    markedWords: 0,
    errors: [],
  };
}

function dirSize(dir: string): { raw: number; gzip: number } {
  if (!existsSync(dir)) return { raw: 0, gzip: 0 };
  let raw = 0;
  let gzip = 0;
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) {
      const sub = dirSize(full);
      raw += sub.raw;
      gzip += sub.gzip;
    } else if (entry.isFile()) {
      const bytes = readFileSync(full);
      raw += statSync(full).size;
      gzip += gzipSync(bytes).length;
    }
  }
  return { raw, gzip };
}

const mb = (n: number) => `${(n / (1024 * 1024)).toFixed(2)} MiB`;

const schemaDir = mkdtempSync(join(tmpdir(), 'redline-rust-schema-'));
if (samplesDir) mkdirSync(samplesDir, { recursive: true });

try {
  await initialize();
  const wasmPath = join(root, 'src', 'producer', 'docx-wasm', 'docx_compare_wasm_bg.wasm');
  await initDocxWasm({ module_or_path: readFileSync(wasmPath) });

  const cases: { id: string; original: Uint8Array; modified: Uint8Array; isLarge?: boolean; sample?: boolean }[] = [];
  for (const spec of ALL_PAIR_SPECS) {
    const p = await buildPair(spec);
    cases.push({
      id: spec.id,
      original: p.original,
      modified: p.modified,
      sample: ['moved-block', 'text-box-change', 'table-cell-change', 'table-row-deleted', 'formatting-only-change', 'footnote-change', 'header-change', 'hyperlink-address-change'].includes(spec.id),
    });
  }
  for (const c of CHECK_ONLY_PAIRS) {
    const p = await buildPair(pairById(c.id));
    cases.push({ id: c.id, original: p.original, modified: p.modified });
  }
  // Key real-world shapes
  {
    const base = await buildPair(ALL_PAIR_SPECS[0]!);
    cases.push({
      id: 'rw-wide-spaces',
      original: await withDocumentWideSpaces(base.original),
      modified: await withDocumentWideSpaces(base.modified),
    });
    cases.push({
      id: 'rw-style-collision',
      original: await withClauseStyle(base.original, '<w:rPr><w:b/></w:rPr>'),
      modified: await withClauseStyle(base.modified, '<w:rPr><w:i/></w:rPr>'),
    });
    cases.push({
      id: 'rw-svg',
      original: await withSvgPicture(base.original),
      modified: await withSvgPicture(base.modified),
    });
    const hdr = await buildPair(pairById('header-change'));
    cases.push({
      id: 'rw-multi-section',
      original: await withSections(hdr.original, false),
      modified: await withSections(hdr.modified, false),
    });
    const fn = await buildPair(pairById('footnote-change'));
    cases.push({
      id: 'rw-footnote-in-table',
      original: await withNoteInTable(fn.original, 'Row 2 before'),
      modified: await withNoteInTable(fn.modified, 'Row 2 after'),
      sample: true,
    });
  }
  const large = await buildLargeContract();
  cases.push({ id: 'large-contract-100p', original: large.original, modified: large.modified, isLarge: true });

  if (corpusDir && existsSync(corpusDir)) {
    for (const file of readdirSync(corpusDir).filter((f) => f.toLowerCase().endsWith('.docx')).sort()) {
      const orig = new Uint8Array(readFileSync(join(corpusDir, file)));
      const edited = await mutate(orig, 42);
      cases.push({ id: `corpus-${file.slice(0, 24)}`, original: orig, modified: edited.docx });
    }
  }

  const docxodusStats = emptyStats();
  const rustStats = emptyStats();
  let schemaFiles = 0;

  for (const item of cases) {
    const truth = await trueDifference(item.original, item.modified);
    const truthTotal = truth.deleted + truth.inserted;
    docxodusStats.trueWords += truthTotal;
    rustStats.trueWords += truthTotal;
    let dMarked = 0;
    let rMarked = 0;

    // 1. docxodus
    try {
      const t0 = performance.now();
      const dTracked = await produceTrackedChanges(item.original, item.modified);
      const dt = performance.now() - t0;
      docxodusStats.totalMs += dt;
      if (item.isLarge) docxodusStats.largeMs = dt;
      docxodusStats.peakRssMb = Math.max(docxodusStats.peakRssMb, process.memoryUsage().rss / (1024 * 1024));
      const m = await markedIn(dTracked);
      dMarked = m.inserted + m.deleted + m.movedFrom + m.movedTo;
      docxodusStats.markedWords += dMarked;
      const tr = await checkTrackedChanges({ original: item.original, modified: item.modified, output: dTracked });
      if (tr.passed) docxodusStats.trackedPass++;
      else docxodusStats.errors.push(`docxodus/${item.id}/tracked: ${tr.checks.find((c) => !c.passed)?.failure?.message}`);
      const ds = await makeStaticRedline(dTracked, item.original, COVER);
      const sr = await checkStaticRedline({ original: item.original, modified: item.modified, output: ds.docx, ...COVER });
      if (sr.passed) docxodusStats.staticPass++;
      else docxodusStats.errors.push(`docxodus/${item.id}/static: ${sr.checks.find((c) => !c.passed)?.failure?.message}`);
    } catch (err) {
      docxodusStats.errors.push(`docxodus/${item.id}: ${err instanceof Error ? err.message : String(err)}`);
    }

    // 2. redline-docx-core (Rust WASM)
    try {
      // Round-trip proof for schema validation
      const rtOrig = roundtrip_docx(item.original);
      writeFileSync(join(schemaDir, `${item.id}.roundtrip-orig.docx`), rtOrig);
      schemaFiles++;

      const t0 = performance.now();
      const rTracked = compare_docx(item.original, item.modified, RUST_OPTS);
      const dt = performance.now() - t0;
      rustStats.totalMs += dt;
      if (item.isLarge) rustStats.largeMs = dt;
      rustStats.peakRssMb = Math.max(rustStats.peakRssMb, process.memoryUsage().rss / (1024 * 1024));
      writeFileSync(join(schemaDir, `${item.id}.output-tracked.docx`), rTracked);
      schemaFiles++;

      const m = await markedIn(rTracked);
      rMarked = m.inserted + m.deleted + m.movedFrom + m.movedTo;
      rustStats.markedWords += rMarked;
      if (verbose && rMarked !== dMarked) {
        console.log(`  diff ${item.id.padEnd(28)} true=${truthTotal} docxodus=${dMarked} rust=${rMarked} delta=${rMarked - dMarked}`);
      }
      const tr = await checkTrackedChanges({ original: item.original, modified: item.modified, output: rTracked });
      if (tr.passed) rustStats.trackedPass++;
      else rustStats.errors.push(`rust/${item.id}/tracked: ${tr.checks.find((c) => !c.passed)?.failure?.message}`);

      const rs = await makeStaticRedline(rTracked, item.original, COVER);
      writeFileSync(join(schemaDir, `${item.id}.output-static.docx`), rs.docx);
      schemaFiles++;
      const sr = await checkStaticRedline({ original: item.original, modified: item.modified, output: rs.docx, ...COVER });
      if (sr.passed) rustStats.staticPass++;
      else rustStats.errors.push(`rust/${item.id}/static: ${sr.checks.find((c) => !c.passed)?.failure?.message}`);

      if (samplesDir && item.sample) {
        writeFileSync(join(samplesDir, `${item.id} - 1 original.docx`), item.original);
        writeFileSync(join(samplesDir, `${item.id} - 2 modified.docx`), item.modified);
        writeFileSync(join(samplesDir, `${item.id} - 3 rust tracked.docx`), rTracked);
        writeFileSync(join(samplesDir, `${item.id} - 4 rust static.docx`), rs.docx);
      }
    } catch (err) {
      rustStats.errors.push(`rust/${item.id}: ${err instanceof Error ? err.message : String(err)}`);
    }
  }

  // Deliberately invalid control file so validator teeth are proven.
  const sample = await unzip(compare_docx(cases[0]!.original, cases[0]!.modified, RUST_OPTS));
  const docXml = new TextDecoder().decode(sample.get('word/document.xml')!);
  if (!docXml.includes('<w:r><w:t')) throw new Error('benchmark: could not construct invalid control file');
  sample.set('word/document.xml', new TextEncoder().encode(docXml.replace('<w:r><w:t', '<w:r><w:notARealElement/><w:t')));
  writeFileSync(join(schemaDir, 'zz-control.deliberately-invalid.docx'), await zip(sample));

  const run = spawnSync('dotnet', ['run', '-c', 'Release', '--project', join(root, 'scripts', 'validate-docx'), '--', schemaDir], {
    encoding: 'utf8',
    env: { ...process.env, DOTNET_CLI_TELEMETRY_OPTOUT: '1', DOTNET_NOLOGO: '1' },
  });
  if (run.error) {
    throw new Error(`benchmark: could not run dotnet (${run.error.message})`);
  }
  const lines = run.stdout.split('\n');
  const verdicts = lines.filter((l) => /^(VALID  |INVALID) /.test(l));
  const control = verdicts.filter((l) => l.includes('zz-control.'));
  if (control.length !== 1 || !control[0]!.startsWith('INVALID')) {
    throw new Error('benchmark: Open XML SDK validator failed to reject deliberately invalid control file');
  }
  const invalidRust = verdicts.filter((l) => l.startsWith('INVALID') && !l.includes('zz-control.'));

  const dotnetSize = dirSize(join(root, 'public', 'wasm', '_framework'));
  const rustWasmBytes = readFileSync(wasmPath);
  const rustSize = { raw: rustWasmBytes.length, gzip: gzipSync(rustWasmBytes).length };

  const ratio = (s: EngineStats) => (s.trueWords > 0 ? (s.markedWords / s.trueWords).toFixed(2) : '1.00');
  const speedup = rustStats.totalMs > 0 ? (docxodusStats.totalMs / rustStats.totalMs).toFixed(1) : 'n/a';
  const largeSpeedup = rustStats.largeMs > 0 ? (docxodusStats.largeMs / rustStats.largeMs).toFixed(1) : 'n/a';

  console.log('\n=== Pillar 3 Shadow-Mode Scorecard: docxodus (.NET) vs redline-docx-core (Rust WASM) ===');
  console.log(`Cases evaluated: ${cases.length} (${ALL_PAIR_SPECS.length} pairs + ${CHECK_ONLY_PAIRS.length} check-only + 5 real-world + 100p contract)`);
  console.log(`| Metric                         | docxodus (.NET)         | redline-docx-core (Rust) |`);
  console.log(`| ------------------------------ | ----------------------- | ------------------------ |`);
  console.log(`| Tracked-Changes Checker pass   | ${docxodusStats.trackedPass}/${cases.length}                    | ${rustStats.trackedPass}/${cases.length}                    |`);
  console.log(`| Static Redline Checker pass    | ${docxodusStats.staticPass}/${cases.length}                    | ${rustStats.staticPass}/${cases.length}                    |`);
  console.log(`| Open XML SDK schema valid      | (baseline npm test:schema) | ${schemaFiles - invalidRust.length}/${schemaFiles} (${invalidRust.length} invalid)      |`);
  console.log(`| Over-marking ratio (marked/true)| ${ratio(docxodusStats)}x (${docxodusStats.markedWords}/${docxodusStats.trueWords})    | ${ratio(rustStats)}x (${rustStats.markedWords}/${rustStats.trueWords})     |`);
  console.log(`| Total compare time             | ${docxodusStats.totalMs.toFixed(0)} ms                 | ${rustStats.totalMs.toFixed(0)} ms (${speedup}x faster)    |`);
  console.log(`| 100-page contract compare time | ${docxodusStats.largeMs.toFixed(0)} ms                 | ${rustStats.largeMs.toFixed(0)} ms (${largeSpeedup}x faster)    |`);
  console.log(`| Engine footprint (raw / gzip)  | ${mb(dotnetSize.raw)} / ${mb(dotnetSize.gzip)} | ${mb(rustSize.raw)} / ${mb(rustSize.gzip)} |`);
  console.log(`| Process RSS peak observed      | ${docxodusStats.peakRssMb.toFixed(0)} MiB                 | ${rustStats.peakRssMb.toFixed(0)} MiB                  |`);
  if (samplesDir) console.log(`Owner Word Check samples written to: ${samplesDir}`);

  if (docxodusStats.errors.length > 0) {
    console.log('\ndocxodus failures:\n' + docxodusStats.errors.map((e) => `  - ${e}`).join('\n'));
  }
  if (rustStats.errors.length > 0) {
    console.log('\nRust failures:\n' + rustStats.errors.map((e) => `  - ${e}`).join('\n'));
  }
  if (invalidRust.length > 0) {
    console.log('\nOpen XML SDK invalid Rust files:\n' + invalidRust.map((e) => `  - ${e}`).join('\n'));
    console.log(run.stdout);
  }
  if (rustStats.errors.length > 0 || invalidRust.length > 0) {
    process.exitCode = 1;
  }
} finally {
  rmSync(schemaDir, { recursive: true, force: true });
}
