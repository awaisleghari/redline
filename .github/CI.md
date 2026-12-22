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

Two Vitest shards share one runner and Docker image. Each uses its own converter container and port. Both processes must pass. Keep extra container names and host ports distinct across files. Fixture generation remains serial within a process. Conversion batches wait for both slots to settle before advancing, including on failure. Both suites check for leftover files, processes and logs.

## Measuring changes

Compare successful full runs with equivalent coverage. Record the tested commit, cache hits, workflow creation-to-completion time, and sum of job start-to-finish times. Report failures and cancelled runs separately. Include a cold measurement when changing provisioning. Concurrent jobs reduce elapsed time but each contributes to the runner total.

Check each Rust job separately for a restored dependency cache. A converter cache hit alone does not make a run fully warm. A benchmark with cache reads and writes disabled measures rebuilding dependencies, but excludes uploading the resulting caches.

The schema and lint job always installs from the lockfile. Other Node jobs restore dependencies only on an exact key for the OS, architecture, Node version and package inputs. Cache misses run npm ci. The converter cache is keyed by the full Docker context tree and UTC week. Changes to that context and the weekly rollover require a fresh build. Rust dependency caches are separate for native checks and WASM generation.

Run `node scripts/ci-times.mjs RUN_ID [RUN_ID ...]` from the repository with GitHub CLI authenticated. It reports first attempts, including time before each job starts and the longest step per job. Rounded job minutes are an estimate, not a billing statement.

The schema job records possible Rust and WASM savings in its summary. It checks the actual PR merge against both expected parents. Only edits to existing regular app files or the two guidance files qualify for observation. No job depends on this result. Unit scheduling gives historically slow files a head start without filtering discovery.
