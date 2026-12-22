// Renders src/app/brand/redline-app-icon-dark.svg to Office Add-In PNG icons (16, 32, 64, 80, 128 px).
// Run: npm run make:addin-icons
import { existsSync, mkdirSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const svgPath = join(root, 'src', 'app', 'brand', 'redline-app-icon-dark.svg');
const outDir = join(root, 'public', 'addin', 'icons');
const SIZES = [16, 32, 64, 80, 128];

mkdirSync(outDir, { recursive: true });
const svg = readFileSync(svgPath, 'utf8');

async function launchBrowser() {
  try {
    return await chromium.launch();
  } catch (err) {
    for (const candidate of [process.env.CHROME_PATH, '/usr/bin/google-chrome', '/usr/bin/chromium', '/usr/bin/chromium-browser']) {
      if (candidate && existsSync(candidate)) {
        return chromium.launch({ executablePath: candidate });
      }
    }
    throw err;
  }
}

const browser = await launchBrowser();
try {
  for (const size of SIZES) {
    const page = await browser.newPage({ viewport: { width: size, height: size }, deviceScaleFactor: 1 });
    await page.setContent(
      `<!doctype html><html><head><style>html,body{margin:0;padding:0;width:${size}px;height:${size}px;overflow:hidden;background:transparent;}svg{display:block;width:${size}px;height:${size}px;}</style></head><body>${svg}</body></html>`,
    );
    const outPath = join(outDir, `icon-${size}.png`);
    await page.screenshot({ path: outPath, type: 'png', omitBackground: true });
    await page.close();
    console.log(`Generated ${outPath} (${size}x${size})`);
  }
} finally {
  await browser.close();
}
