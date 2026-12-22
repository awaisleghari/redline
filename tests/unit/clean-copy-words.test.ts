import { describe, expect, it } from 'vitest';
import { cleanCopyWords } from '../../src/app/clean-copy-words';
import { scrubDocx } from '../../src/producer/scrub-docx';
import { buildDirtyDocx } from '../fixtures/dirty-docx';

describe('what is said of a clean copy', () => {
  it('says what was taken out, and that hidden text is still in it', async () => {
    const words = cleanCopyWords((await scrubDocx(await buildDirtyDocx())).report);
    expect(words).toMatch(/^The clean copy is ready: accepted \d+ tracked changes?, removed \d+ comments?, removed the author, company and other file details,.* and .*\. The rest of the wording is unchanged\./);
    expect(words).toMatch(/\d+ pieces? of hidden text (is|are) still in it: turn on “Also remove hidden text”/);
  });
  it('says so when the hidden text is out', async () => {
    const words = cleanCopyWords((await scrubDocx(await buildDirtyDocx(), { removeHiddenText: true })).report);
    expect(words).toMatch(/removed \d+ pieces? of hidden text/);
    expect(words).not.toContain('still in it');
  });
  it('says when there was nothing to take out', async () => {
    const { report } = await scrubDocx((await scrubDocx(await buildDirtyDocx(), { removeHiddenText: true })).docx);
    expect(cleanCopyWords({ ...report, customXmlStoresPreserved: 0 })).toBe('The clean copy is ready. No hidden data was found in the file.');
    // The fixture has data behind a field that fills itself in, which stays.
    expect(cleanCopyWords(report)).toMatch(/^The clean copy is ready\. Nothing had to be taken out\. Data behind fields .* is kept/);
  });
});
