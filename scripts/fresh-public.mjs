// Cloudflare's build machine keeps the folder public/ from an earlier build and copies it over the new checkout
// ("Restoring from build output cache"). Files that were changed since are then the old ones, and files that were
// deleted are back: the redesign was published with the old logo, and the add-in's headers never arrived.
// So before the tests and before the build, public/ is put back as it is in the commit being built.
//
// Only there (WORKERS_CI is set by Cloudflare). Anywhere else this does nothing: public/ may hold work in progress.
// What the build itself puts into public/ (wasm, OCR models) is made again by "prebuild".
import { execFileSync } from 'node:child_process';
import { rmSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

/** Whether public/ was put back. */
export function freshPublic(root, env) {
  if (!env.WORKERS_CI) return false;
  const git = (...args) => execFileSync('git', ['-c', 'safe.directory=*', ...args], { cwd: root, encoding: 'utf8' });
  // Asked first: without the commit to take it from, nothing may be removed, and the build must stop here.
  if (!git('ls-tree', '--name-only', 'HEAD', 'public').trim()) throw new Error('fresh-public: the commit has no public/ folder.');
  rmSync(join(root, 'public'), { recursive: true, force: true });
  git('checkout', 'HEAD', '--', 'public');
  return true;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  if (freshPublic(join(dirname(fileURLToPath(import.meta.url)), '..'), process.env)) console.log('fresh-public: public/ is as in this commit');
}
