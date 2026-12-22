// Takes the link-preview picture (public/share-image-….jpg, 1200 x 630) from the real landing page.
// Give it a new name each time it changes, here and in the four pages that name it: hosts and chat apps keep a picture
// by its address, and go on showing the old one.
// Run `npm run build && npm run preview` in one window, then `npm run make:share-image` in another.
import { chromium } from 'playwright';
import { fileURLToPath } from 'node:url';
const site = process.env.SITE ?? 'http://localhost:4173';
const browser = await chromium.launch(process.env.CHROME ? { executablePath: process.env.CHROME } : {});
const page = await browser.newPage({ viewport: { width: 1200, height: 630 }, deviceScaleFactor: 1 });
await page.goto(site);
await page.addStyleTag({ content: '.land-bar, .land-actions { display: none !important } #open-words h1 { font-size: 84px } #open-words p { font-size: 24px } #open-words .rl-home { margin: 0 0 26px } #open-words .rl-home img { height: 44px; margin: 0 auto }' });
await page.evaluate(() => document.getElementById('open-words').prepend(document.querySelector('.rl-home')));
await page.waitForTimeout(4500);
await page.screenshot({ path: fileURLToPath(new URL('../../public/share-image-december-2026.jpg', import.meta.url)), type: 'jpeg', quality: 90 });
await browser.close();
