# Redline CI

The pull request workflow runs the full suite on every update to a PR targeting main and on pushes to main. The separate Live Site Check requires manual dispatch. A green pull request does not attest to a live deployment.

## Updating the PDF engine

CI builds with Rust 1.100.1, the wasm32-unknown-unknown target, the committed Cargo.lock and wasm-bindgen CLI 0.2.130. The CLI archive is verified against its pinned SHA-256 digest. Keep the crate, CLI, archive digest and generator in sync when upgrading.

On Linux, install the matching CLI and select the compiler for the generation command.

```bash
rustup toolchain install 1.100.1 --profile minimal --target wasm32-unknown-unknown
cargo +1.100.1 install wasm-bindgen-cli --version 0.2.130 --locked
RUSTUP_TOOLCHAIN=1.100.1 npm run build:pdf-wasm
git diff --stat -- src/producer/pdf-wasm/
```

Review each generated file. Commit the generated JavaScript, declarations and binary under `src/producer/pdf-wasm/` in the same change as the source. Avoid manual edits to the generated files. The generator normalizes the web initialization path and redundant code from bindgen.

The canonical build runs on Ubuntu 24.04 x86-64 with the checkout at `/home/runner/work/redline/redline` and Cargo home at `/home/runner/.cargo`. Rust embeds some source paths in release binaries. A build in another directory may produce different bytes. When a local build differs, inspect the failed comparison, confirm that generation itself completed successfully, and review the `rebuilt-pdf-wasm` artifact from that exact run. It expires in one day. Never substitute artifacts from a different revision.

CI deletes all three checked-in outputs before regeneration and compares each file byte for byte with Git. The production build also compares the binary in `dist/pdf-wasm/` to the tracked input. Native tests, release target checks and runtime tests of the tracked WASM remain independent.

## Browser and converter coverage

Playwright discovers tests under `tests/e2e`. By default a new case gets Docker. Use the `@browser-only` tag only when the case needs neither the converter nor any helper that calls it. The browser and converter jobs use complementary filters on that same tag. Without a partition, `npm run test:e2e` still runs the complete suite with Docker. CI forbids focused tests and keeps retries at zero.

Two Vitest shards run separate converter containers. Each shard produces redlines serially and starts each conversion as soon as its input is ready. At most two requests are in flight. Results stay in input order and pending work drains on failure. Both suites check for leftover files, processes and logs.

## Runner budget

The full suite uses ten parallel jobs. At under two minutes end to end, those jobs total at most 20 minutes when rounded up individually. Keep the browser and PDF shards isolated. The clean Node install overlaps .NET setup. Worker tests, schema validation and lint run concurrently only after installation succeeds. Native Rust tests and Clippy start on that runner before Node and .NET setup, with three Cargo build jobs. The native process holds a lock while running and records success only after both commands pass. The final step waits for that lock, prints the log and requires the success marker. A failed or interrupted process fails the job. The WASM runner rebuilds the locked release and compares all three outputs. PDF shard 2 runs the independent locked WASM release check alongside its tests. Both must pass. Keep exactly one PDF shard marked `wasm_check: true` when changing the matrix.

## Measuring changes

Compare successful full runs with equivalent coverage. Record the tested commit, cache hits, workflow creation-to-completion time, and sum of job start-to-finish times. Report failures and cancelled runs separately. Include a cold measurement when changing provisioning. Concurrent jobs reduce elapsed time but each contributes to the runner total.

Check all three Rust dependency caches as well as the Node and converter caches. A converter cache hit alone does not make a run fully warm. A benchmark with cache reads and writes disabled measures rebuilding dependencies, but excludes uploading the resulting caches.

The schema and lint job always installs from the lockfile. Other Node jobs restore dependencies only on an exact key for the OS, architecture, Node version and package inputs. Cache misses run npm ci. The converter cache is keyed by the full Docker context tree and UTC week. Changes to that context and the weekly rollover require a fresh build. Native checks, WASM generation and the WASM target check use separate cache keys and the same pinned compiler. A cache miss compiles dependencies from scratch. CI always rebuilds workspace crates and regenerates all shipped outputs.

To measure a cold Rust run, use a fresh key in each Rust cache step on a test branch. Confirm all three Rust logs say `No cache found` and include dependency compilation and cache uploads. Preserve the normal Node and Docker setup to isolate Rust costs.

Run `node scripts/ci-times.mjs RUN_ID [RUN_ID ...]` from the repository with GitHub CLI authenticated. It reports first attempts, including time before each job starts and the longest step per job. The last table counts distinct successful CI runs with all jobs passing against both strict targets (under 120 seconds and under 21 rounded minutes). Compare runs with equivalent coverage. The rounded total is an estimate of runner use.

The schema job records possible Rust and WASM savings in its summary. It checks the actual PR merge against both expected parents. Only edits to existing regular app files or the two guidance files qualify for observation. No job depends on this result. Unit scheduling gives historically slow files a head start without filtering discovery.
