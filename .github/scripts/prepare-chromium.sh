#!/usr/bin/env bash
set -euo pipefail

npx playwright install --only-shell chromium
smoke() { node --input-type=module -e 'import {chromium} from "playwright"; const b = await chromium.launch(); await b.close()'; }
if ! smoke; then
  npx playwright install-deps chromium
  smoke
fi
