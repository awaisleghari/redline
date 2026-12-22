/** Cloudflare puts an old public/ folder over the new checkout; scripts/fresh-public.mjs undoes that before tests and build. */
import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { freshPublic } from '../../scripts/fresh-public.mjs';

let root = '';
const file = (name: string): string => join(root, name);
const git = (...args: string[]): string => execFileSync('git', ['-c', 'user.name=t', '-c', 'user.email=t@example.com', '-c', 'commit.gpgsign=false', ...args], { cwd: root, encoding: 'utf8' });

beforeEach(() => {
  root = mkdtempSync(join(tmpdir(), 'fresh-public-'));
  mkdirSync(file('public'));
  writeFileSync(file('public/_headers'), 'new headers');
  writeFileSync(file('app.html'), 'page');
  git('init', '-q');
  git('add', '.');
  git('commit', '-qm', 'one');
  // What the build machine does: the old folder is laid over the new one.
  writeFileSync(file('public/_headers'), 'old headers');
  writeFileSync(file('public/deleted-logo.svg'), 'old logo');
  writeFileSync(file('app.html'), 'being edited');
});
afterEach(() => rmSync(root, { recursive: true, force: true }));

describe('public/ on the build machine', () => {
  it('is put back as it is in the commit: changed files are the new ones, deleted files are gone, nothing else is touched', () => {
    expect(freshPublic(root, { WORKERS_CI: '1' })).toBe(true);
    expect(readFileSync(file('public/_headers'), 'utf8')).toBe('new headers');
    expect(existsSync(file('public/deleted-logo.svg'))).toBe(false);
    expect(readFileSync(file('app.html'), 'utf8')).toBe('being edited');
  });

  it('is left alone everywhere else', () => {
    expect(freshPublic(root, {})).toBe(false);
    expect(readFileSync(file('public/_headers'), 'utf8')).toBe('old headers');
    expect(existsSync(file('public/deleted-logo.svg'))).toBe(true);
  });

  it('stops, and removes nothing, where the commit cannot be read', () => {
    rmSync(file('.git'), { recursive: true, force: true });
    expect(() => freshPublic(root, { WORKERS_CI: '1' })).toThrow();
    expect(existsSync(file('public/_headers'))).toBe(true);
  });

  it('runs before the tests and before the build', () => {
    const { scripts } = JSON.parse(readFileSync(join(import.meta.dirname, '..', '..', 'package.json'), 'utf8')) as { scripts: Record<string, string> };
    expect(scripts.pretest).toBe('node scripts/fresh-public.mjs');
    expect(scripts.prebuild).toMatch(/^node scripts\/fresh-public\.mjs && npm run copy-wasm && /);
  });
});
