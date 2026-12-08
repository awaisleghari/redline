/**
 * Regression tests for Batch B6 Checker edge cases:
 *   - case-insensitive ZIP part lookup in DocxPackage & contentTypeProblems;
 *   - xml:space="preserve" allowed on DrawingML <a:t>;
 *   - parsePdfColour and readPdf handling of Gray, CMYK, RGB, and Pattern colours;
 *   - static-redline move sanity check passing partial edits inside a moved clause.
 */
import { initialize } from 'docxodus/core';
import { cmyk, grayscale, PDFDocument, rgb, StandardFonts } from 'pdf-lib';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unreadText } from '../../src/checker/completeness';
import { leftoverTrackedChanges } from '../../src/checker/detail-checks';
import { DocxPackage } from '../../src/checker/package';
import { parsePdfColour, readPdf } from '../../src/checker/pdf';
import { readStories } from '../../src/checker/stories';
import { structureProblems } from '../../src/checker/structure';
import { unzip, zip } from '../../src/common/zip';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { buildPair, pairById } from '../fixtures/pairs';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '08 December 2026 at 12:00 UTC' };
const decoder = new TextDecoder();
const encoder = new TextEncoder();

beforeAll(async () => {
  await initialize();
});

describe('Checker package, structure, PDF colour, and move pairing edge cases (B6)', () => {
  it('handles mixed-case ZIP entry names consistently in has(), get(), xml(), relationships(), mainDocumentPart(), and structureProblems() (B6a)', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const origFiles = await unzip(pair.original);
    const reCased = new Map<string, Uint8Array>();
    for (const [name, bytes] of origFiles) {
      if (name === 'word/document.xml') reCased.set('word/Document.xml', bytes);
      else if (name === 'word/_rels/document.xml.rels') reCased.set('word/_rels/Document.xml.rels', bytes);
      else if (name === 'word/styles.xml') reCased.set('word/Styles.xml', bytes);
      else reCased.set(name, bytes);
    }
    const mixedCaseDocx = await zip(reCased);

    const pkg = await DocxPackage.open(mixedCaseDocx);
    expect(pkg.has('word/document.xml')).toBe(true);
    expect(pkg.has('word/styles.xml')).toBe(true);
    expect(pkg.get('word/document.xml')).toBeDefined();
    expect(pkg.get('word/styles.xml')).toBeDefined();
    expect(pkg.mainDocumentPart()).toBe('word/Document.xml');
    expect(pkg.xml('word/document.xml').name).toBe('document');
    expect(pkg.xml('word/styles.xml').name).toBe('styles');
    expect(structureProblems(pkg)).toEqual([]);

    const tracked = await produceTrackedChanges(pair.original, pair.modified);
    const trackedFiles = await unzip(tracked);
    const reCasedTracked = new Map<string, Uint8Array>();
    for (const [name, bytes] of trackedFiles) {
      if (name === 'word/styles.xml') reCasedTracked.set('word/Styles.xml', bytes);
      else reCasedTracked.set(name, bytes);
    }
    const mixedCaseTracked = await zip(reCasedTracked);
    const report = await checkTrackedChanges({ original: mixedCaseDocx, modified: pair.modified, output: mixedCaseTracked });
    expect(report.checks.filter((c) => !c.passed)).toEqual([]);
  });

  it('allows xml:space="preserve" on DrawingML <a:t> while still rejecting it on non-text elements (B6b)', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const files = await unzip(pair.original);
    const DRAWING_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
    const graphic = `<w:p><w:r><w:drawing ${DRAWING_NS}><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="D"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><a:t xml:space="preserve"> Spaced drawing text </a:t></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    files.set('word/document.xml', encoder.encode(decoder.decode(files.get('word/document.xml')!).replace('</w:body>', `${graphic}</w:body>`)));
    const okPkg = await DocxPackage.open(await zip(files));
    expect(structureProblems(okPkg)).toEqual([]);

    files.set('word/document.xml', encoder.encode(decoder.decode(files.get('word/document.xml')!).replace('<w:p>', '<w:p xml:space="preserve">')));
    const badPkg = await DocxPackage.open(await zip(files));
    expect(structureProblems(badPkg)).not.toEqual([]);
  });

  it('parses PDF RGB, Gray, CMYK, and Pattern colours properly (B6c)', async () => {
    expect(parsePdfColour('rgb', ['#ff0000'])).toBe('FF0000');
    expect(parsePdfColour('rgb', [255, 16, 0])).toBe('FF1000');
    expect(parsePdfColour('rgb', [0.5, 0, 0])).toBe('800000');
    expect(parsePdfColour('gray', [0])).toBe('000000');
    expect(parsePdfColour('gray', [0.5])).toBe('808080');
    expect(parsePdfColour('gray', [1])).toBe('FFFFFF');
    expect(parsePdfColour('cmyk', [0, 1, 1, 0])).toBe('FF0000');
    expect(parsePdfColour('cmyk', [1, 1, 0, 0])).toBe('0000FF');
    expect(parsePdfColour('cmyk', [0, 0, 0, 0.5])).toBe('808080');
    expect(parsePdfColour('pattern', ['TilingPattern', 1])).toBe('?');

    // Real pdf-lib PDF using grayscale, cmyk, and rgb colours:
    const doc = await PDFDocument.create();
    const page = doc.addPage([300, 300]);
    const font = await doc.embedFont(StandardFonts.Helvetica);
    page.drawText('G', { x: 20, y: 200, size: 12, font, color: grayscale(0.5) });
    page.drawText('C', { x: 40, y: 200, size: 12, font, color: cmyk(0, 1, 1, 0) });
    page.drawText('R', { x: 60, y: 200, size: 12, font, color: rgb(0, 0, 1) });
    const reading = await readPdf(await doc.save());
    expect(reading.chars.map((ch) => [ch.c, ch.color])).toEqual([
      ['G', '808080'],
      ['C', 'FF2E17'], // pdf-lib DeviceCMYK conversion in PDF.js ColorSpaceUtils
      ['R', '0000FF'],
    ]);
  });

  it('still accepts a legitimate moved clause when words inside its destination are inserted (B6d)', async () => {
    const pair = await buildPair(pairById('moved-paragraph'));
    const origFiles = await unzip(pair.original);
    const modFiles = await unzip(pair.modified);
    // In modified, tweak two words inside the moved confidentiality clause so destination splits round an edit:
    modFiles.set(
      'word/document.xml',
      encoder.encode(
        decoder
          .decode(modFiles.get('word/document.xml')!)
          .replace('Each party shall keep the Confidential Information', 'Each party shall keep all strict Confidential Information'),
      ),
    );
    const original = await zip(origFiles);
    const modified = await zip(modFiles);
    const tracked = await produceTrackedChanges(original, modified);
    const staticOut = await makeStaticRedline(tracked, original, COVER);
    const report = await checkStaticRedline({ original, modified, output: staticOut.docx, ...COVER });
    expect(report.checks.filter((c) => !c.passed)).toEqual([]);
  });

  it('does not let uppercase .XML / .RELS parts bypass structure, leftover, or completeness checks and reads mixed-case word/Styles.xml in Producer (review fix)', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const origFiles = await unzip(pair.original);
    const badDoc = decoder
      .decode(origFiles.get('word/document.xml')!)
      .replace('<w:p>', '<w:p xml:space="preserve"><w:ins w:id="99" w:author="x" w:date="2026-12-08T00:00:00Z"><w:r><w:t>Left</w:t></w:r></w:ins>');
    const upperFiles = new Map<string, Uint8Array>();
    for (const [name, bytes] of origFiles) {
      if (name === 'word/document.xml') upperFiles.set('word/document.XML', encoder.encode(badDoc));
      else if (name === 'word/_rels/document.xml.rels') upperFiles.set('word/_rels/document.XML.RELS', bytes);
      else upperFiles.set(name, bytes);
    }
    // Unreferenced XML part with uppercase extension and dangling uppercase .RELS
    upperFiles.set(
      'word/extra.XML',
      encoder.encode('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Unreferenced uppercase XML text</w:t></w:r></w:p><w:sectPr/></w:body></w:document>'),
    );
    upperFiles.set('word/_rels/missing.XML.RELS', encoder.encode('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'));

    const pkg = await DocxPackage.open(await zip(upperFiles));
    const problems = structureProblems(pkg);
    expect(problems.some((p) => p.includes('something other than a piece of text'))).toBe(true);
    expect(problems.some((p) => p.includes('missing.XML.RELS'))).toBe(true);
    expect(leftoverTrackedChanges(pkg).length).toBeGreaterThan(0);
    const unread = unreadText(pkg, [readStories(pkg, 'accepted')], 'output');
    expect(unread.some((p) => p.includes('word/extra.XML'))).toBe(true);

    // Producer makeStaticRedline must also read mixed-case word/Styles.xml so style-inherited colour collisions trigger magenta consistently with Checker:
    const styledOrigFiles = await unzip(pair.original);
    const reCased = new Map<string, Uint8Array>();
    for (const [name, bytes] of styledOrigFiles) {
      if (name === 'word/styles.xml') {
        const s = decoder
          .decode(bytes)
          .replace('</w:styles>', '<w:style w:type="character" w:styleId="BlueDbl"><w:name w:val="BlueDbl"/><w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr></w:style></w:styles>');
        reCased.set('word/Styles.xml', encoder.encode(s));
      } else if (name === 'word/document.xml') {
        reCased.set(name, encoder.encode(decoder.decode(bytes).replace('</w:body>', '<w:p><w:r><w:rPr><w:rStyle w:val="BlueDbl"/></w:rPr><w:t>Styled blue.</w:t></w:r></w:p></w:body>')));
      } else {
        reCased.set(name, bytes);
      }
    }
    const styledMixedOriginal = await zip(reCased);
    const tracked = await produceTrackedChanges(pair.original, pair.modified);
    const staticOut = await makeStaticRedline(tracked, styledMixedOriginal, COVER);
    const outFiles = await unzip(staticOut.docx);
    expect(decoder.decode(outFiles.get('word/document.xml')!)).toContain('w:val="AA00AA"');
  });
});
