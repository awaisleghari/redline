// Observation only. Nothing here controls a job, step or test selection.
import { execFileSync } from 'node:child_process';

const git = (...args) => execFileSync('git', args, { encoding: 'utf8' });
const sha = /^[0-9a-f]{40}$/;

export function classify(base, head, read = git) {
  try {
    if (!sha.test(base) || !sha.test(head) || read('show', '-s', '--format=%P', 'HEAD').trim() !== base + ' ' + head) return 'full';
    // Inspect the actual merge result, including modes and both sides of moves.
    const raw = read('diff', '--raw', '--no-abbrev', '--no-renames', '-z', base, 'HEAD', '--');
    const parts = raw.split('\0');
    if (parts.pop() !== '' || !parts.length || parts.length % 2) return 'full';
    let guidance = true;
    for (let i = 0; i < parts.length; i += 2) {
      if (!/^:100644 100644 [a-f0-9]{40} [a-f0-9]{40} M$/.test(parts[i])) return 'full';
      const path = parts[i + 1];
      if (path === 'AGENTS.md' || path === '.github/CI.md') continue;
      if (!/^src\/app\/(?:[\w-]+\/)*[\w-]+\.(?:css|ts|html)$/.test(path)) return 'full';
      guidance = false;
    }
    return guidance ? 'guidance only' : 'app and optional guidance';
  } catch {
    return 'full';
  }
}
