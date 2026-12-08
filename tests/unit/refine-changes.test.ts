/**
 * Regression tests for Producer's word-level change refinement (Batch B1):
 *   - lastRenderedPageBreak inside runs and fields does not cause bailout;
 *   - footnoteRef / endnoteRef / separator / continuationSeparator are preserved;
 *   - linear-space Myers LCS matches classic DP LCS identically and handles large stretches without quadratic memory.
 */
import { initialize } from 'docxodus/core';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { refineChanges, shared } from '../../src/producer/refine-changes';
import { buildPair, pairById } from '../fixtures/pairs';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '08 December 2026 at 12:00 (UTC+00:00)' };
const WNS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const STAMP = 'w:author="x" w:date="2026-12-08T00:00:00Z"';
const decoder = new TextDecoder();
const encoder = new TextEncoder();

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const come = (text: string, id: number): string => `<w:ins w:id="${id}" ${STAMP}>${run(text)}</w:ins>`;
const markOf = (tag: string, id: number): string => `<w:pPr><w:rPr><w:${tag} w:id="${id}" ${STAMP}/></w:rPr></w:pPr>`;
const body = (inner: string): string => `<w:document ${WNS}><w:body>${inner}<w:sectPr/></w:body></w:document>`;
const plainText = (xml: string): string => xml.replace(/<[^>]+>/g, '');

function referenceLcsLength(a: string[], b: string[]): number {
  const n = a.length;
  const m = b.length;
  const dp = new Uint32Array((n + 1) * (m + 1));
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      dp[i * (m + 1) + j] = a[i] === b[j] ? dp[(i + 1) * (m + 1) + j + 1]! + 1 : Math.max(dp[(i + 1) * (m + 1) + j]!, dp[i * (m + 1) + j + 1]!);
    }
  }
  return dp[0]!;
}

beforeAll(async () => {
  await initialize();
});

describe('refineChanges handling of page breaks, note markers, and separators (B1)', () => {
  it('refines an over-marked stretch containing lastRenderedPageBreak inside ordinary runs and field runs', async () => {
    const oldPara =
      `<w:p>${markOf('del', 1)}` +
      `<w:del w:id="2" ${STAMP}><w:r><w:lastRenderedPageBreak/><w:delText xml:space="preserve">The Supplier shall invoice the Customer monthly.</w:delText></w:r></w:del>` +
      `<w:del w:id="3" ${STAMP}><w:r><w:fldChar w:fldCharType="begin"/><w:lastRenderedPageBreak/></w:r><w:r><w:delInstrText xml:space="preserve"> REF ClauseA </w:delInstrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:lastRenderedPageBreak/><w:delText>Clause 4</w:delText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>` +
      `</w:p>`;
    const newPara =
      `<w:p>${markOf('ins', 4)}` +
      come('The Supplier shall invoice the Customer quarterly.', 5) +
      `<w:ins w:id="6" ${STAMP}><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF ClauseA </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Clause 4</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:ins>` +
      `</w:p>`;
    const refined = refineChanges(body(`<w:p>${run('Before')}</w:p>${oldPara}${newPara}<w:p>${run('After')}</w:p>`));
    expect(refined).toBeDefined();
    expect((refined!.match(/<w:delText[^>]*>[^<]*/g) ?? []).map(plainText)).toEqual(['monthly']);
    expect(plainText((refined!.match(/<w:ins\b[^>\/]*>.*?<\/w:ins>/gs) ?? []).join(''))).toBe('quarterly');

    // Full Checker verification against an actual document pair carrying lastRenderedPageBreak.
    const pair = await buildPair(pairById('one-word-change'));
    const oZip = await unzip(pair.original);
    const mZip = await unzip(pair.modified);
    const oldBaseDoc = decoder.decode(oZip.get('word/document.xml')!);
    const oldParaClean = `<w:p><w:r><w:lastRenderedPageBreak/><w:t xml:space="preserve">The Supplier shall invoice the Customer monthly.</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/><w:lastRenderedPageBreak/></w:r><w:r><w:instrText xml:space="preserve"> REF ClauseA </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:lastRenderedPageBreak/><w:t>Clause 4</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
    const newParaClean = `<w:p><w:r><w:t xml:space="preserve">The Supplier shall invoice the Customer quarterly.</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF ClauseA </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Clause 4</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
    oZip.set('word/document.xml', encoder.encode(oldBaseDoc.replace(/<\/w:body>/, `${oldParaClean}</w:body>`)));
    mZip.set('word/document.xml', encoder.encode(oldBaseDoc.replace(/<\/w:body>/, `${newParaClean}</w:body>`)));
    const origWithField = await zip(oZip);
    const modWithField = await zip(mZip);
    const tZip = await unzip(origWithField);
    const engineDoc = oldBaseDoc.replace(/<\/w:body>/, `${oldPara}${newPara}</w:body>`);
    tZip.set('word/document.xml', encoder.encode(engineDoc));
    const trackedEngine = await zip(tZip);
    const refinedDocx = await unzip(trackedEngine);
    refinedDocx.set('word/document.xml', encoder.encode(refineChanges(engineDoc)!));
    const finalTracked = await zip(refinedDocx);
    expect((await checkTrackedChanges({ original: origWithField, modified: modWithField, output: finalTracked })).checks.filter((c) => !c.passed)).toEqual([]);
    const staticOut = await makeStaticRedline(finalTracked, origWithField, COVER);
    expect((await checkStaticRedline({ original: origWithField, modified: modWithField, output: staticOut.docx, ...COVER })).checks.filter((c) => !c.passed)).toEqual([]);
  });

  it('preserves footnoteRef, endnoteRef, separator, and continuationSeparator while refining surrounding words', () => {
    const fnXml =
      `<w:footnotes ${WNS}>` +
      `<w:footnote w:type="separator" w:id="-1"><w:p>${markOf('del', 1)}<w:del w:id="2" ${STAMP}><w:r><w:separator/></w:r><w:r><w:delText xml:space="preserve"> Notice one old text here.</w:delText></w:r></w:del></w:p><w:p>${markOf('ins', 3)}<w:ins w:id="4" ${STAMP}><w:r><w:separator/></w:r><w:r><w:t xml:space="preserve"> Notice one new text here.</w:t></w:r></w:ins></w:p><w:p>${run('End')}</w:p></w:footnote>` +
      `<w:footnote w:type="continuationSeparator" w:id="0"><w:p>${markOf('del', 5)}<w:del w:id="6" ${STAMP}><w:r><w:continuationSeparator/></w:r><w:r><w:delText xml:space="preserve"> Continued alpha clause</w:delText></w:r></w:del></w:p><w:p>${markOf('ins', 7)}<w:ins w:id="8" ${STAMP}><w:r><w:continuationSeparator/></w:r><w:r><w:t xml:space="preserve"> Continued beta clause</w:t></w:r></w:ins></w:p><w:p>${run('End')}</w:p></w:footnote>` +
      `<w:footnote w:id="1"><w:p>${markOf('del', 9)}<w:del w:id="10" ${STAMP}><w:r><w:footnoteRef/></w:r><w:r><w:delText xml:space="preserve"> See clause ten of the agreement.</w:delText></w:r></w:del></w:p><w:p>${markOf('ins', 11)}<w:ins w:id="12" ${STAMP}><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> See clause eleven of the agreement.</w:t></w:r></w:ins></w:p><w:p>${run('End')}</w:p></w:footnote>` +
      `</w:footnotes>`;
    const enXml =
      `<w:endnotes ${WNS}>` +
      `<w:endnote w:id="1"><w:p>${markOf('del', 1)}<w:del w:id="2" ${STAMP}><w:r><w:endnoteRef/></w:r><w:r><w:delText xml:space="preserve"> Subject to English law exclusively.</w:delText></w:r></w:del></w:p><w:p>${markOf('ins', 3)}<w:ins w:id="4" ${STAMP}><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> Subject to Scots law exclusively.</w:t></w:r></w:ins></w:p><w:p>${run('End')}</w:p></w:endnote>` +
      `</w:endnotes>`;

    const refinedFn = refineChanges(fnXml);
    expect(refinedFn).toBeDefined();
    expect(refinedFn).toContain('<w:separator/>');
    expect(refinedFn).toContain('<w:continuationSeparator/>');
    expect(refinedFn).toContain('<w:footnoteRef/>');
    expect((refinedFn!.match(/<w:delText[^>]*>[^<]*/g) ?? []).map(plainText)).toEqual(['old', 'alpha', 'ten']);
    expect((refinedFn!.match(/<w:ins\b[^>\/]*>.*?<\/w:ins>/gs) ?? []).map(plainText)).toEqual(['new', 'beta', 'eleven']);

    const refinedEn = refineChanges(enXml);
    expect(refinedEn).toBeDefined();
    expect(refinedEn).toContain('<w:endnoteRef/>');
    expect((refinedEn!.match(/<w:delText[^>]*>[^<]*/g) ?? []).map(plainText)).toEqual(['English']);
    expect((refinedEn!.match(/<w:ins\b[^>\/]*>.*?<\/w:ins>/gs) ?? []).map(plainText)).toEqual(['Scots']);
  });

  it('keeps the rPr element when rebuilding tokens via cached rPrKey', () => {
    const oldPara = `<w:p>${markOf('del', 1)}<w:del w:id="2" ${STAMP}><w:r><w:rPr><w:b/></w:rPr><w:delText xml:space="preserve">The Supplier shall pay promptly.</w:delText></w:r></w:del></w:p>`;
    const newPara = `<w:p>${markOf('ins', 3)}<w:ins w:id="4" ${STAMP}><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">The Supplier shall invoice promptly.</w:t></w:r></w:ins></w:p>`;
    const refined = refineChanges(body(`${oldPara}${newPara}<w:p>${run('After')}</w:p>`));
    expect(refined).toBeDefined();
    expect(refined).toContain('<w:b/>');
    expect((refined!.match(/<w:delText[^>]*>[^<]*/g) ?? []).map(plainText)).toEqual(['pay']);
    expect(plainText((refined!.match(/<w:ins\b[^>\/]*>.*?<\/w:ins>/gs) ?? []).join(''))).toBe('invoice');
  });
});

describe('linear-space Myers LCS shared() equivalence & memory guard (B1)', () => {
  it('matches classic quadratic DP LCS length across 200 seeded random token sequences', () => {
    let state = 0x5eed1234;
    const rand = (): number => {
      state = (state * 1664525 + 1013904223) >>> 0;
      return state / 4294967296;
    };
    const alphabet = ['a', 'b', 'c', 'd', 'e'];
    for (let trial = 0; trial < 250; trial++) {
      const n = trial >= 200 ? (trial % 2 === 0 ? 2 : 16 + (trial % 5)) : Math.floor(rand() * 32);
      const m = trial >= 200 ? (trial % 2 === 0 ? 16 + (trial % 5) : 2) : Math.floor(rand() * 32);
      const a = Array.from({ length: n }, () => alphabet[Math.floor(rand() * alphabet.length)]!);
      const b = Array.from({ length: m }, () => alphabet[Math.floor(rand() * alphabet.length)]!);
      const pairs = shared(a, b);
      expect(pairs).toBeDefined();
      const wantLen = referenceLcsLength(a, b);
      expect(pairs!.length, `trial ${trial}`).toBe(wantLen);
      let prevI = -1;
      let prevJ = -1;
      for (const [i, j] of pairs!) {
        expect(i).toBeGreaterThan(prevI);
        expect(j).toBeGreaterThan(prevJ);
        expect(a[i]).toBe(b[j]);
        prevI = i;
        prevJ = j;
      }
    }
    expect(shared([], [])).toEqual([]);
    expect(shared(['x', 'y'], [])).toEqual([]);
    expect(shared([], ['x', 'y'])).toEqual([]);
    expect(shared(['x', 'y', 'z'], ['x', 'y', 'z'])).toEqual([
      [0, 0],
      [1, 1],
      [2, 2],
    ]);
  });

  it('handles large stretches beyond the old 6M product cap in linear memory and bails cleanly on huge completely disjoint stretches', () => {
    // 3,500 x 3,500 = 12.25M > old 6M limit; only 5 tokens differ in the middle.
    const a = Array.from({ length: 3500 }, (_, i) => `tok_${i}`);
    const b = [...a];
    for (let k = 1750; k < 1755; k++) b[k] = `alt_${k}`;
    const pairs = shared(a, b);
    expect(pairs).toBeDefined();
    expect(pairs!.length).toBe(3495);

    // Completely disjoint 5,000 vs 5,000 -> exceeds edit distance cap cleanly without allocating 100 MB.
    const d1 = Array.from({ length: 5000 }, (_, i) => `left_${i}`);
    const d2 = Array.from({ length: 5000 }, (_, i) => `right_${i}`);
    expect(shared(d1, d2)).toBeUndefined();
  });
});
