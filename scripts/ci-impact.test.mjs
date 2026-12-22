import { strict as assert } from 'node:assert';
import { test } from 'node:test';
import { classify } from './ci-impact.mjs';

const base = 'a'.repeat(40);
const head = 'b'.repeat(40);
const parents = base + ' ' + head;
const edit = path => ':100644 100644 ' + base + ' ' + head + ' M\0' + path + '\0';
const app = edit('src/app/styles/workspace.css');
const check = (raw, refs = parents) => classify(base, head, cmd => cmd === 'show' ? refs : raw);

test('only existing regular app or guidance edits are candidates', () => {
  assert.equal(check(edit('AGENTS.md')), 'guidance only');
  assert.equal(check(app + edit('src/app/flow.ts') + edit('.github/CI.md')), 'app and optional guidance');
});

test('uncertain inputs and mixed changes retain full classification', () => {
  for (const raw of ['', app.slice(0, -1), app.replace('100644', '120000'), app.replace(' M', ' D') + app.replace(' M', ' A'),
    app + edit('crates/redline-pdf-core/Cargo.toml'), app + edit('src/producer/pdf-wasm/pdf_compare_wasm.js'),
    edit('src/app/test\nfile.ts'), edit('README.md'), edit('.github/workflows/ci.yml')]) {
    assert.equal(check(raw), 'full');
  }
  assert.equal(check(app, head + ' ' + base), 'full');
  assert.equal(classify(base, head, () => { throw new Error('missing history'); }), 'full');
});


test('Office inputs retain full classification alone and alongside app edits', () => {
  for (const path of [
    'src/addin/taskpane.ts', 'src/addin/styles.css', 'addin/index.html', 'addin/dialog.html',
    'public/addin/word-manifest.xml', 'scripts/validate-manifests.ts',
    'tests/e2e/addin.spec.ts', 'tests/unit/addin-manifests.test.ts',
  ]) {
    assert.equal(check(edit(path)), 'full', path);
    assert.equal(check(app + edit(path)), 'full', path);
  }
});
