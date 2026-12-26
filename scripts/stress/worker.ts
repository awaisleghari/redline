/** Stress test tooling: one worker process. Makes a pair of documents, or runs one engine and the Checker on a pair. */
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { initialize } from 'docxodus/core';
import { checkStaticRedline, checkTrackedChanges, createUploadCache, type CheckReport } from '../../src/checker';
import { acceptTrackedChanges, hasTrackedChanges } from '../../src/producer/accept-changes';
import initDocxWasm, { compare_docx } from '../../src/producer/docx-wasm/docx_compare_wasm.js';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { mutate } from '../corpus/mutate';
import { harden, KINDS } from './hard';
import { scoreOf, truthOf } from './score';

export interface MakeJob { type: 'make'; id: string; dir: string; scenario: string; a: string; b?: string; kinds?: string[]; seed: number }
/** `make`: how to make the pair first, if it has not been made yet. */
export interface CompareJob { type: 'compare'; id: string; dir: string; engine: 'rust' | 'dotnet'; make?: MakeJob }
/** The same two files compared several times by the same running engine, as when a user presses Compare again. */
export interface RepeatJob { type: 'repeat'; id: string; dir: string; times: number }
export type Job = MakeJob | CompareJob | RepeatJob;

const RUST_WASM = process.env.RUST_WASM ?? 'src/producer/docx-wasm/docx_compare_wasm_bg.wasm';
const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '26 December 2026 at 12:00 (UTC+00:00)' };
const read = (path: string): Uint8Array => new Uint8Array(readFileSync(path));
let dotnet: Promise<unknown> | undefined;
let rust: Promise<{ memory: WebAssembly.Memory }> | undefined;
const dotnetReady = (): Promise<unknown> => (dotnet ??= initialize());
const rustReady = (): Promise<{ memory: WebAssembly.Memory }> => (rust ??= initDocxWasm({ module_or_path: readFileSync(RUST_WASM) }) as unknown as Promise<{ memory: WebAssembly.Memory }>);

function resave(docx: Uint8Array): Uint8Array {
  const dir = join(tmpdir(), `resave-${process.pid}`);
  rmSync(dir, { recursive: true, force: true });
  mkdirSync(join(dir, 'out'), { recursive: true });
  writeFileSync(join(dir, 'in.docx'), docx);
  execFileSync('soffice', [`-env:UserInstallation=file://${join(tmpdir(), `lo-${process.pid}`)}`, '--headless', '--convert-to', 'docx:MS Word 2007 XML', '--outdir', join(dir, 'out'), join(dir, 'in.docx')], { stdio: 'ignore', timeout: 240_000 });
  return read(join(dir, 'out', 'in.docx'));
}

async function make(job: MakeJob): Promise<Record<string, unknown>> {
  const published = read(job.a);
  let original = published;
  let modified: Uint8Array;
  let edits: Record<string, number> = {};
  let notes: string[] = [];
  let expect: 'marks' | 'none' = 'marks';
  const add = (tally: Record<string, number>): void => { for (const [k, v] of Object.entries(tally)) edits[k] = (edits[k] ?? 0) + v; };
  const clean = (): Promise<Uint8Array> => acceptTrackedChanges(published);
  if (job.scenario === 'self') { modified = published; expect = 'none'; }
  else if (job.scenario === 'versions' || job.scenario === 'unrelated') modified = read(job.b!);
  else if (job.scenario === 'backwards') { original = read(job.b!); modified = published; }
  else if (job.scenario === 'hard') {
    original = await clean();
    const made = await harden(original, job.kinds!, job.seed);
    if (made.applied === 0) return { skipped: 'document cannot take this edit' };
    modified = made.docx; notes = made.notes; edits = { [job.kinds![0]!]: made.applied }; expect = KINDS[job.kinds![0]!]!.expect;
  } else {
    original = await clean();
    const first = await mutate(original, job.seed, job.scenario === 'light' ? 12 : 160);
    add(first.tally);
    modified = first.docx;
    if (job.scenario === 'raw') original = published;
    if (job.scenario === 'everything') { const more = await harden(modified, job.kinds!, job.seed + 5); modified = more.docx; edits['hard edits'] = more.applied; }
    if (job.scenario === 'resaved') modified = resave(modified);
    if (job.scenario === 'tracked-original' || job.scenario === 'tracked-modified') {
      await dotnetReady();
      const second = await mutate(first.docx, job.seed + 1);
      add(second.tally);
      if (job.scenario === 'tracked-original') { modified = second.docx; original = await produceTrackedChanges(original, first.docx); }
      else modified = await produceTrackedChanges(first.docx, second.docx);
    }
  }
  const [inOriginal, inModified] = [await hasTrackedChanges(original), await hasTrackedChanges(modified)];
  // (A document against itself differs in nothing: no need to count.)
  const truth = job.scenario === 'self' ? { wordsBefore: 0, wordsAfter: 0, deleted: 0, inserted: 0 } : await truthOf(inOriginal ? await acceptTrackedChanges(original) : original, inModified ? await acceptTrackedChanges(modified) : modified);
  mkdirSync(job.dir, { recursive: true });
  writeFileSync(join(job.dir, 'original.docx'), original);
  writeFileSync(join(job.dir, 'modified.docx'), modified);
  const row = { scenario: job.scenario, kinds: job.kinds, a: job.a.split('/').pop(), b: job.b?.split('/').pop(), edits, notes, expect, truth, trackedChangesIn: inOriginal && inModified ? 'both' : inOriginal ? 'original' : inModified ? 'modified' : undefined };
  writeFileSync(join(job.dir, 'pair.json'), JSON.stringify(row));
  return row;
}

const failures = (report: CheckReport): unknown[] => report.checks.filter((c) => !c.passed).map((c) => ({ id: c.id, ...c.failure, expected: String(c.failure?.expected ?? '').slice(0, 200), found: String(c.failure?.found ?? '').slice(0, 200) }));

async function compare(job: CompareJob): Promise<Record<string, unknown>> {
  if (job.make && !existsSync(join(job.dir, 'pair.json'))) {
    const made = await make(job.make);
    if (made.skipped) return { engine: job.engine, skipped: made.skipped };
  }
  const original = read(join(job.dir, 'original.docx')), modified = read(join(job.dir, 'modified.docx'));
  const pair = JSON.parse(readFileSync(join(job.dir, 'pair.json'), 'utf8')) as { trackedChangesIn?: 'original' | 'modified' | 'both' };
  const row: Record<string, unknown> = { engine: job.engine };
  await (job.engine === 'rust' ? rustReady() : dotnetReady());
  const started = performance.now();
  let tracked: Uint8Array;
  try {
    tracked = job.engine === 'rust' ? compare_docx(original, modified, JSON.stringify({ date: '2026-12-26T12:00:00Z' })) : await produceTrackedChanges(original, modified);
  } catch (error) {
    row.engineError = String(error).slice(0, 400);
    row.poisoned = error instanceof WebAssembly.RuntimeError;
    row.engineMs = Math.round(performance.now() - started);
    return row;
  }
  row.engineMs = Math.round(performance.now() - started);
  if (job.engine === 'rust') row.wasmMiB = Math.round((await rustReady()).memory.buffer.byteLength / 1048576);
  writeFileSync(join(job.dir, `${job.engine}-tracked.docx`), tracked);
  row.bytes = tracked.byteLength;
  row.score = await scoreOf(tracked);
  const uploads = createUploadCache(original, modified);
  const checking = performance.now();
  const trackedReport = await checkTrackedChanges({ original, modified, output: tracked, uploads });
  row.trackedPassed = trackedReport.passed;
  row.trackedFailures = failures(trackedReport);
  try {
    const made = await makeStaticRedline(tracked, original, { ...COVER, trackedChangesIn: pair.trackedChangesIn });
    row.counts = made.counts;
    writeFileSync(join(job.dir, `${job.engine}-static.docx`), made.docx);
    const staticReport = await checkStaticRedline({ original, modified, output: made.docx, uploads, ...COVER });
    row.staticPassed = staticReport.passed;
    row.staticFailures = failures(staticReport);
  } catch (error) {
    row.staticPassed = false;
    row.staticError = String(error).slice(0, 400);
  }
  row.checkMs = Math.round(performance.now() - checking);
  return row;
}

async function repeat(job: RepeatJob): Promise<Record<string, unknown>> {
  const original = read(join(job.dir, 'original.docx')), modified = read(join(job.dir, 'modified.docx'));
  await rustReady();
  const variants = new Map<string, { count: number; output: Uint8Array }>();
  let errors = 0;
  for (let i = 0; i < job.times; i++) {
    let output: Uint8Array;
    try { output = compare_docx(original, modified, JSON.stringify({ date: '2026-12-26T12:00:00Z' })); }
    catch (error) { errors++; if (error instanceof WebAssembly.RuntimeError) return { poisoned: true, errors, error: String(error).slice(0, 200) }; continue; }
    const hash = createHash('sha256').update(output).digest('hex').slice(0, 12);
    const seen = variants.get(hash);
    if (seen) seen.count++; else variants.set(hash, { count: 1, output });
  }
  const uploads = createUploadCache(original, modified);
  const out: Record<string, unknown>[] = [];
  if (variants.size > 1) for (const [hash, { count, output }] of variants) {
    const report = await checkTrackedChanges({ original, modified, output, uploads });
    writeFileSync(join(job.dir, `variant-${hash}.docx`), output);
    out.push({ hash, count, passed: report.passed, failed: report.checks.filter((c) => !c.passed).map((c) => c.id) });
  }
  return { times: job.times, errors, different: variants.size, variants: out };
}

process.on('message', async (job: Job) => {
  let row: Record<string, unknown>;
  try {
    row = job.type === 'make' ? await make(job) : job.type === 'compare' ? await compare(job) : await repeat(job);
  } catch (error) {
    row = { error: String(error instanceof Error ? error.stack ?? error.message : error).slice(0, 500) };
  }
  process.send!({ ...row, id: job.id });
});
process.on('exit', () => { for (const d of [join(tmpdir(), `resave-${process.pid}`), join(tmpdir(), `lo-${process.pid}`)]) if (existsSync(d)) rmSync(d, { recursive: true, force: true }); });
process.send!({ ready: true });
