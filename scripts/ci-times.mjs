// Run locally with gh authenticated. No extra Actions job or token scope.
import { execFileSync } from 'node:child_process';

const ids = process.argv.slice(2);
if (!ids.length || ids.some(id => !/^\d+$/.test(id))) throw new Error('Usage: node scripts/ci-times.mjs RUN_ID [...]');
const read = path => JSON.parse(execFileSync('gh', ['api', 'repos/{owner}/{repo}/actions/runs/' + path], { encoding: 'utf8' }));
function seconds(start, end) {
  const value = (Date.parse(end) - Date.parse(start)) / 1000;
  if (!(value >= 0)) throw new Error('Missing or invalid timestamps');
  return value;
}

const samples = [];
for (const id of new Set(ids)) {
  const run = read(id);
  if (run.status !== 'completed' || run.run_attempt !== 1) {
    throw new Error('Use completed first attempts to avoid counting time between reruns');
  }
  const { jobs, total_count: count } = read(id + '/attempts/1/jobs?per_page=100');
  if (!count || jobs.length !== count) throw new Error('Incomplete job list');
  let total = 0;
  let rounded = 0;
  console.log(id, run.head_sha, run.event, run.conclusion);
  console.table(jobs.map(job => {
    if (job.conclusion === 'skipped') return { job: job.name, result: job.conclusion };
    const duration = seconds(job.started_at, job.completed_at);
    total += duration;
    rounded += Math.ceil(duration / 60);
    const longest = job.steps.filter(step => step.started_at && step.completed_at)
      .map(step => ({ name: step.name, time: seconds(step.started_at, step.completed_at) }))
      .sort((a, b) => b.time - a.time)[0];
    return { job: job.name, result: job.conclusion, startOffsetSec: seconds(run.created_at, job.started_at),
      runnerSec: duration, longestStep: longest?.name, stepSec: longest?.time };
  }));
  const elapsedSec = seconds(run.created_at, run.updated_at);
  const complete = run.name === 'CI' && run.conclusion === 'success' && jobs.every(job => job.conclusion === 'success');
  const meetsBudget = complete ? elapsedSec < 120 && rounded < 21 : null;
  samples.push({ id, elapsedSec, runnerSec: total, roundedJobMinutes: rounded, meetsBudget });
}

console.table(samples);
const full = samples.filter(sample => sample.meetsBudget !== null);
console.log(full.filter(sample => sample.meetsBudget).length + '/' + full.length +
  ' successful CI runs with all jobs passing met both targets. Excluded runs: ' + (samples.length - full.length));
