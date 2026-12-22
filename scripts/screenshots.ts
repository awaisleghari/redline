/**
 * Takes screenshots of the page for the owner to review (an "owner check").
 * Needs the built site being served: run `npm run build && npm run preview`
 * in another terminal first.
 *
 * Usage: npx tsx scripts/screenshots.ts <output folder>
 */
import { chromium } from '@playwright/test';
import { mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { buildPair, pairById } from '../tests/fixtures/pairs';

const folder = process.argv[2];
if (!folder) throw new Error('usage: screenshots.ts <output folder>');
mkdirSync(folder, { recursive: true });
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 1440, height: 1000 }, deviceScaleFactor: 2 });
const shot = (name: string): Promise<Buffer> => page.screenshot({ path: join(folder, name), fullPage: true });

await page.goto('http://localhost:4173/');
await page.waitForTimeout(3000);
await shot('1 - landing page.png');
await page.goto('http://localhost:4173/docs');
await shot('2 - docs.png');

await page.goto('http://localhost:4173/app');
await page.waitForTimeout(2000);
await shot('3 - empty workspace.png');
const pair = await buildPair(pairById('several-changes'));
await page.locator('#original').setInputFiles({ name: 'Services Agreement v1.docx', mimeType: DOCX, buffer: Buffer.from(pair.original) });
await page.locator('#modified').setInputFiles({ name: 'Services Agreement v2.docx', mimeType: DOCX, buffer: Buffer.from(pair.modified) });
await page.locator('#file-modified').waitFor();
await shot('4 - files added.png');
await page.locator('#create').click();
await page.locator('#status[data-state="done"]').waitFor({ timeout: 60_000 });
await page.waitForTimeout(3000);
await shot('5 - everything.png');
await page.locator('.rl-change').nth(3).click();
await page.waitForTimeout(2000);
await shot('5a - one change.png');
await page.locator('#view-page').click();
await page.locator('#doc').getByText('Comparison of documents').waitFor();
await shot('5b - the page.png');
await page.locator('#view-side').click();
await shot('5c - side by side.png');
await page.locator('#export-open').click();
await page.locator('#checks-toggle').click();
await page.waitForTimeout(500);
await shot('6 - export, checks open.png');

await page.goto('http://localhost:4173/app');
await page.locator('#original').setInputFiles({ name: 'Old contract.doc', mimeType: 'application/msword', buffer: Buffer.from('x') });
await page.locator('#status[data-state="refused"]').waitFor();
await shot('7 - a refused file.png');

await page.setViewportSize({ width: 420, height: 900 });
await page.goto('http://localhost:4173/app');
await shot('8 - narrow screen.png');
await browser.close();
console.log(`screenshots written to ${folder}`);
