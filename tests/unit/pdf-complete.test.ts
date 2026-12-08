/**
 * Fast unit tests for strengthened `checkPdfComplete` (Batch B5):
 *   - legally critical punctuation, currency, and math symbols ($ £ € % . , - / + =) are checked;
 *   - running headers/footers in margin bands on pages > 1 cannot mask missing body text or missing change colours;
 *   - expected change colours (inserted, deleted, moved) must appear on body/note pages after the cover page.
 */
import { initialize } from 'docxodus/core';
import { PDFDocument, rgb, StandardFonts } from 'pdf-lib';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkPdfComplete } from '../../src/checker';
import { FORMAT } from '../../src/checker/formatting';
import { DocxPackage } from '../../src/checker/package';
import { CHAR, kindOfCode, readStories } from '../../src/checker/stories';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { buildDocx, buildPair, pairById } from '../fixtures/pairs';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '08 December 2026 at 12:00 UTC' };

const hexToRgb = (hex: string) =>
  rgb(parseInt(hex.slice(0, 2), 16) / 255, parseInt(hex.slice(2, 4), 16) / 255, parseInt(hex.slice(4, 6), 16) / 255);

async function buildMatchingPdf(
  staticRedline: Uint8Array,
  options: {
    coverLines?: number;
    mutateBodyText?: (text: string) => string;
    extraHeaderOnPages?: string;
    extraFooterOnPages?: string;
    forceBodyBlack?: boolean;
    colours?: { inserted: string; deleted: string };
  } = {},
): Promise<Uint8Array> {
  const colours = options.colours ?? { inserted: '0000FF', deleted: 'FF0000' };
  const pkg = await DocxPackage.open(staticRedline);
  const reading = readStories(pkg, 'all', 'static', colours);
  const body = reading.stories.find((s) => s.kind === 'body')!;
  const coverCount = options.coverLines ?? 15;

  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);

  const drawParagraphs = (page: ReturnType<typeof pdf.addPage>, paras: typeof body.details, applyMutation: boolean): void => {
    let y = 700;
    for (const para of paras) {
      let x = 72;
      const chars = [...para.text].filter((_, i) => {
        const code = para.meta.charCodeAt(i);
        return (code & CHAR.isText) !== 0 && (code & FORMAT.hidden) === 0;
      });
      const shownText = applyMutation && options.mutateBodyText ? options.mutateBodyText(chars.join('')) : chars.join('');
      if (applyMutation && options.mutateBodyText) {
        page.drawText(shownText, { x, y, size: 10, font, color: rgb(0, 0, 0) });
      } else {
        for (let i = 0; i < para.text.length; i++) {
          const ch = para.text[i]!;
          const code = para.meta.charCodeAt(i);
          if ((code & CHAR.isText) === 0 || (code & FORMAT.hidden) !== 0) continue;
          const kind = kindOfCode(code);
          const hex =
            options.forceBodyBlack && applyMutation
              ? '000000'
              : kind === 'inserted'
                ? colours.inserted
                : kind === 'deleted'
                  ? colours.deleted
                  : kind === 'movedFrom' || kind === 'movedTo'
                    ? '008000'
                    : '000000';
          page.drawText(ch, { x, y, size: 10, font, color: hexToRgb(hex) });
          x += 5.5;
        }
      }
      y -= 14;
      if (y < 100) y = 700;
    }
  };

  // Page 1: Cover page
  const page1 = pdf.addPage([612, 792]);
  drawParagraphs(page1, body.details.slice(0, coverCount), false);

  // Page 2: Document body + notes
  const page2 = pdf.addPage([612, 792]);
  const nonCoverParas = [
    ...body.details.slice(coverCount),
    ...reading.stories.filter((s) => s.kind !== 'body' && s.kind !== 'header' && s.kind !== 'footer').flatMap((s) => s.details),
  ];
  drawParagraphs(page2, nonCoverParas, true);

  if (options.extraHeaderOnPages) {
    // Draw strictly inside the 72pt top margin (page height = 792 -> > 722pt)
    page2.drawText(options.extraHeaderOnPages, { x: 72, y: 760, size: 9, font, color: hexToRgb(colours.deleted) });
    const page3 = pdf.addPage([612, 792]);
    page3.drawText(options.extraHeaderOnPages, { x: 72, y: 760, size: 9, font, color: hexToRgb(colours.inserted) });
  }
  if (options.extraFooterOnPages) {
    // Draw strictly inside the 72pt bottom margin (y + size = 39pt < 70pt)
    page2.drawText(options.extraFooterOnPages, { x: 72, y: 30, size: 9, font, color: rgb(0, 0, 0) });
  }

  return pdf.save();
}

beforeAll(async () => {
  await initialize();
});

describe('checkPdfComplete symbol inventory, margin header exclusion, and colour check (B5)', () => {
  it('catches dropped decimal points, swapped currency symbols, and dropped math/fraction symbols ($ £ € % . , - / + =)', async () => {
    const orig = await buildDocx({
      blocks: [
        { kind: 'p', text: 'Price is $1.50 and fee is $100 or €200 plus 12.5% - 1/2 + 3 = 4,000.' },
      ],
    });
    const mod = await buildDocx({
      blocks: [
        { kind: 'p', text: 'Price is $1.50 and fee is $100 or €200 plus 15.5% - 1/2 + 3 = 4,000.' },
      ],
    });
    const tracked = await produceTrackedChanges(orig, mod);
    const staticOut = (await makeStaticRedline(tracked, orig, COVER)).docx;

    // Exact match passes
    const goodPdf = await buildMatchingPdf(staticOut);
    expect((await checkPdfComplete({ staticRedline: staticOut, pdf: goodPdf })).passed).toBe(true);

    // Sabotage each critical symbol independently:
    const sabotages: [string, (text: string) => string][] = [
      ['dropped decimal point ($1.50 -> $150)', (t) => t.replace('$1.50', '$150')],
      ['changed currency ($100 -> £100)', (t) => t.replace('$100', '£100')],
      ['dropped euro (€200 -> 200)', (t) => t.replace('€200', '200')],
      ['dropped percent (15.5% -> 15.5)', (t) => t.replace('15.5%', '15.5')],
      ['dropped comma (4,000 -> 4000)', (t) => t.replace('4,000', '4000')],
      ['dropped minus (- 1/2 -> 1/2)', (t) => t.replace('- 1/2', ' 1/2')],
      ['dropped slash (1/2 -> 1 2)', (t) => t.replace('1/2', '1 2')],
      ['dropped plus (+ 3 -> 3)', (t) => t.replace('+ 3', ' 3')],
      ['dropped equals (= 4,000 -> 4,000)', (t) => t.replace('= 4,000', ' 4,000')],
    ];

    for (const [label, fn] of sabotages) {
      const badPdf = await buildMatchingPdf(staticOut, { mutateBodyText: fn });
      const report = await checkPdfComplete({ staticRedline: staticOut, pdf: badPdf });
      expect(report.passed, label).toBe(false);
      expect(report.checks[0]!.failure?.message, label).toBe("The PDF does not hold all of the redline's text.");
    }
  });

  it('does not allow repeated running header words in the margin band to mask missing body words', async () => {
    const orig = await buildDocx({
      header: 'Alpha Agreement - Page',
      blocks: [{ kind: 'p', text: 'The Alpha party shall deliver goods promptly.' }],
    });
    const mod = await buildDocx({
      header: 'Alpha Agreement - Page',
      blocks: [{ kind: 'p', text: 'The Alpha party shall deliver goods immediately.' }],
    });
    const tracked = await produceTrackedChanges(orig, mod);
    const staticOut = (await makeStaticRedline(tracked, orig, COVER)).docx;

    // Even with repeated "Alpha" in the top margin header, dropping "Alpha" from the body must fail!
    const badPdf = await buildMatchingPdf(staticOut, {
      mutateBodyText: (t) => t.replace('Alpha', ''),
      extraHeaderOnPages: 'Alpha Alpha Alpha Agreement - Page',
    });
    const report = await checkPdfComplete({ staticRedline: staticOut, pdf: badPdf });
    expect(report.passed).toBe(false);
    expect(report.checks[0]!.failure?.message).toBe("The PDF does not hold all of the redline's text.");
  });

  it('catches PDFs where changed body text lost its change colour even when the cover legend has all colours', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const tracked = await produceTrackedChanges(pair.original, pair.modified);
    const staticOut = (await makeStaticRedline(tracked, pair.original, COVER)).docx;

    // Page 1 cover has blue/red legend, but page 2 renders everything black -> must fail!
    const blackBodyPdf = await buildMatchingPdf(staticOut, { forceBodyBlack: true });
    const report = await checkPdfComplete({ staticRedline: staticOut, pdf: blackBodyPdf });
    expect(report.passed).toBe(false);
    expect(report.checks[0]!.failure?.message).toBe('The PDF is missing the marking colour for changed text.');
  });

  it('verifies alternative magenta/dark-orange change colours when the document triggers alternative colours', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const origStyled = await buildDocx({
      blocks: [{ kind: 'p', text: 'The Supplier shall provide the Services with reasonable skill and care.' }],
    });
    const modStyled = await buildDocx({
      blocks: [{ kind: 'p', text: 'The Supplier shall provide the Services with exceptional skill and care.' }],
    });
    void pair;
    // Inject blue double-underline + red strikethrough directly into origStyled
    const { unzip, zip } = await import('../../src/common/zip');
    const files = await unzip(origStyled);
    const dec = new TextDecoder();
    const enc = new TextEncoder();
    files.set(
      'word/document.xml',
      enc.encode(
        dec
          .decode(files.get('word/document.xml')!)
          .replace(
            '<w:p>',
            '<w:p><w:r><w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr><w:t>Ref</w:t></w:r><w:r><w:rPr><w:strike/><w:color w:val="FF0000"/></w:rPr><w:t>Old</w:t></w:r></w:p><w:p>',
          ),
      ),
    );
    const origAlt = await zip(files);
    const mFiles = await unzip(modStyled);
    mFiles.set(
      'word/document.xml',
      enc.encode(
        dec
          .decode(mFiles.get('word/document.xml')!)
          .replace(
            '<w:p>',
            '<w:p><w:r><w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr><w:t>Ref</w:t></w:r><w:r><w:rPr><w:strike/><w:color w:val="FF0000"/></w:rPr><w:t>Old</w:t></w:r></w:p><w:p>',
          ),
      ),
    );
    const modAlt = await zip(mFiles);
    const tracked = await produceTrackedChanges(origAlt, modAlt);
    const staticAlt = (await makeStaticRedline(tracked, origAlt, COVER)).docx;

    // Wrong (black) body colour fails, correct alternative colours pass:
    const badAltPdf = await buildMatchingPdf(staticAlt, {
      coverLines: 15,
      forceBodyBlack: true,
      colours: { inserted: 'AA00AA', deleted: 'C55A11' },
    });
    expect((await checkPdfComplete({ staticRedline: staticAlt, pdf: badAltPdf })).passed).toBe(false);

    const goodAltPdf = await buildMatchingPdf(staticAlt, {
      coverLines: 15,
      colours: { inserted: 'AA00AA', deleted: 'C55A11' },
    });
    expect((await checkPdfComplete({ staticRedline: staticAlt, pdf: goodAltPdf })).passed).toBe(true);
  });

  it('ignores text boxes inside headers/footers excluded via margin bands while still catching missing body text-box words', async () => {
    const { unzip, zip } = await import('../../src/common/zip');
    const dec = new TextDecoder();
    const enc = new TextEncoder();

    const base = await buildDocx({
      header: 'Alpha LLP',
      blocks: [
        { kind: 'p', text: 'Main body clause one regarding delivery obligations.' },
      ],
    });
    const mod = await buildDocx({
      header: 'Alpha LLP',
      blocks: [
        { kind: 'p', text: 'Main body clause one regarding prompt delivery obligations.' },
      ],
    });

    const HEADER_BOX =
      '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<mc:Choice Requires="wps"><w:drawing><wps:txbx><w:txbxContent><w:p><w:r><w:t>Privileged</w:t></w:r></w:p></w:txbxContent></wps:txbx></w:drawing></mc:Choice>' +
      '<mc:Fallback><w:pict><v:textbox xmlns:v="urn:schemas-microsoft-com:vml"><w:txbxContent><w:p><w:r><w:t>Privileged</w:t></w:r></w:p></w:txbxContent></v:textbox></w:pict></mc:Fallback>' +
      '</mc:AlternateContent></w:r>';
    const BODY_BOX = HEADER_BOX.replace(/Privileged/g, 'ConfidentialBoxTerm');

    const origFiles = await unzip(base);
    origFiles.set('word/header1.xml', enc.encode(dec.decode(origFiles.get('word/header1.xml')!).replace('</w:p>', `${HEADER_BOX}</w:p>`)));
    origFiles.set('word/document.xml', enc.encode(dec.decode(origFiles.get('word/document.xml')!).replace('</w:body>', `<w:p>${BODY_BOX}</w:p></w:body>`)));
    const origWithBoxes = await zip(origFiles);

    const modFiles = await unzip(mod);
    modFiles.set('word/header1.xml', enc.encode(dec.decode(modFiles.get('word/header1.xml')!).replace('</w:p>', `${HEADER_BOX}</w:p>`)));
    modFiles.set('word/document.xml', enc.encode(dec.decode(modFiles.get('word/document.xml')!).replace('</w:body>', `<w:p>${BODY_BOX}</w:p></w:body>`)));
    const modWithBoxes = await zip(modFiles);

    const tracked = await produceTrackedChanges(origWithBoxes, modWithBoxes);
    const staticOut = (await makeStaticRedline(tracked, origWithBoxes, COVER)).docx;

    // PDF has body text + body text box, and "Privileged" only in the page 2 top margin (which checkPdfComplete strips): must PASS!
    const okPdf = await buildMatchingPdf(staticOut, { extraHeaderOnPages: 'Alpha LLP Privileged' });
    expect((await checkPdfComplete({ staticRedline: staticOut, pdf: okPdf })).passed).toBe(true);

    // Dropping a word inside the body text box must still FAIL!
    const missingBodyBoxPdf = await buildMatchingPdf(staticOut, {
      extraHeaderOnPages: 'Alpha LLP Privileged',
      mutateBodyText: (t) => t.replace('ConfidentialBoxTerm', ''),
    });
    const badReport = await checkPdfComplete({ staticRedline: staticOut, pdf: missingBodyBoxPdf });
    expect(badReport.passed).toBe(false);
    expect(badReport.checks[0]!.failure?.message).toBe("The PDF does not hold all of the redline's text.");
  });
});
