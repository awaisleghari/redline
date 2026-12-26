# Stress test

Compares real published contracts with both engines (the Rust one and `docxodus`), checks every output with the
product's own Checker, and then checks the Checker. First run: 26 December 2026, see
`tests/corpus/stress-test-2026-12-26.md`.

No contract is kept in this repository. `tests/corpus/sources*.json` list where each one was published and its
fingerprint (sha256). Everything the scripts write goes to `tests/fixtures/private/`, which git ignores.

## The pieces

| Script | What it does |
|---|---|
| `small-cases.ts` | **Start here.** Every fault found, each reduced to a generated document of a few lines. Runs both engines on each in under a minute and says what is wrong. When a fault is fixed its line turns to "fine". |
| `profile.py` | Reads a folder of contracts: how long and how complicated each is, and which are versions of one another. |
| `jobs.py`, `compare-jobs.py` | Decide which contract gets which treatment, from fixed random seeds. |
| `hard.ts` | 39 kinds of hard structural edit (rows, columns, footnotes, sections, headers, lists, links and so on). The ordinary edits come from `scripts/corpus/mutate.ts`. |
| `run.ts`, `worker.ts` | Make the pairs, run an engine and the Checker on each, and note the result. A run can be stopped and started again. |
| `score.ts` | Counts how many words a redline marks against the fewest it could have marked. |
| `second_opinion.py` | Accepts and rejects every change with code that shares nothing with the engines or the Checker, and compares everything it can read, not only what the Checker promises. |
| `outside_opinion.py` | The same with LibreOffice, a separate word processor, including its own clause numbers. |
| `validate/` | Tests each output against Microsoft's own rules for Word files (Open XML SDK). |
| `sabotage.ts` | Spoils sound redlines in 43 ways and records whether the Checker notices. |
| `pdf.ts` | Makes the PDF and the changed-pages PDF as the page does, checks them, and spoils some. |
| `browser.ts` | Does it all in the real page in Chromium: upload, compare, view, and all four downloads. |
| `summary.py` | Puts the two engines side by side. |
| `bundle.py` | Makes the zip files: a reference set of pairs with every redline, and all the contracts. |

## Running it

The quick look, which needs no contracts:

```bash
npx tsx scripts/stress/small-cases.ts
```

The cases whose name begins with "PDF" also need the converter:

```bash
docker run --rm -d --name pdf-stress -p 127.0.0.1:8099:8080 redline-pdf
```

```bash
PDF_CONVERTER_URL=http://127.0.0.1:8099 npx tsx scripts/stress/small-cases.ts PDF
```

The full run needs the contracts in `tests/fixtures/private/corpus/`. It takes some hours on four processors; more than
four workers run out of memory on the largest contracts.

```bash
npx tsx scripts/stress/run.ts tests/fixtures/private/queue.jsonl tests/fixtures/private/results.jsonl 4 400
```

```bash
python3 scripts/stress/summary.py tests/fixtures/private/stress tests/fixtures/private/results.jsonl
```

`RUST_WASM=<path>` makes `run.ts`, `small-cases.ts` and `repeat` jobs use another build of the Rust engine, so a fix can be tried before it ships. (`browser.ts` uses the built site: run `npm run build` first.)
