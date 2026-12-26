/**
 * Stress test tooling: runs a list of jobs over several worker processes. A worker that crashes, runs out of memory or
 * takes too long is recorded against the document it was on and replaced, and the run carries on.
 *
 * Usage: npx tsx scripts/stress/run.ts <jobs.jsonl> <results.jsonl> [workers=4] [seconds allowed per job=300]
 * Finished jobs are skipped, so a run can be stopped and started again.
 */
import { fork, type ChildProcess } from 'node:child_process';
import { appendFileSync, existsSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import type { Job } from './worker';

const [jobsPath, resultsPath, workers = '4', allowed = '300'] = process.argv.slice(2);
if (!jobsPath || !resultsPath) throw new Error('usage: run.ts <jobs.jsonl> <results.jsonl> [workers] [seconds]');
const lines = (path: string): string[] => (existsSync(path) ? readFileSync(path, 'utf8').split('\n').filter(Boolean) : []);
const key = (j: { id: string; engine?: string }): string => `${j.id}|${j.engine ?? ''}`;
const done = new Set(lines(resultsPath).map((l) => key(JSON.parse(l) as { id: string; engine?: string })));
const queue = lines(jobsPath).map((l) => JSON.parse(l) as Job).filter((j) => !done.has(key(j as { id: string; engine?: string })));
const total = queue.length;
let finished = 0;
const began = Date.now();

function start(): Promise<void> {
  return new Promise((resolve) => {
    let child: ChildProcess;
    let job: Job | undefined;
    let timer: NodeJS.Timeout | undefined;
    let complaints = '';
    const record = (row: Record<string, unknown>): void => {
      clearTimeout(timer);
      appendFileSync(resultsPath!, JSON.stringify({ ...row, id: job!.id, ...('engine' in job! ? { engine: job.engine } : {}) }) + '\n');
      job = undefined;
      if (++finished % 100 === 0 || finished === total) console.log(`${finished}/${total} in ${Math.round((Date.now() - began) / 1000)} s`);
    };
    const next = (): void => {
      job = queue.shift();
      if (!job) { child.removeAllListeners('exit'); child.kill(); resolve(); return; }
      timer = setTimeout(() => { record({ error: `took more than ${allowed} s` }); child.kill('SIGKILL'); }, Number(allowed) * 1000);
      child.send(job);
    };
    const spawn = (): void => {
      complaints = '';
      let jobsHere = 0;
      child = fork(fileURLToPath(new URL('./worker.ts', import.meta.url)), [], { execArgv: ['--import', 'tsx', '--max-old-space-size=3500'], stdio: ['ignore', 'ignore', 'pipe', 'ipc'] });
      child.stderr!.on('data', (d: Buffer) => { complaints = (complaints + d.toString()).slice(-600); });
      child.on('message', (row: Record<string, unknown>) => {
        if (row.ready) { next(); return; }
        if (!job) return;
        record(row);
        // (A worker is replaced now and then: memory freed inside an engine is not given back to the machine.)
        if (++jobsHere >= 30) { child.kill(); return; }
        // A panic leaves the engine's memory in an unknown state, as in the product: start afresh.
        if (row.poisoned) { child.kill(); return; }
        next();
      });
      child.on('exit', () => { if (job) record({ error: `worker died: ${complaints.slice(-300)}` }); if (queue.length) spawn(); else resolve(); });
    };
    spawn();
  });
}
await Promise.all(Array.from({ length: Math.min(Number(workers), Math.max(1, total)) }, start));
console.log(`done: ${finished} jobs in ${Math.round((Date.now() - began) / 1000)} s`);
process.exit(0);
