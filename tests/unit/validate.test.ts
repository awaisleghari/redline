/** The page's refusal of uploads it cannot compare, and its recognition of every kind of existing tracked change (compared as accepted, with a notice). */
import JSZip from 'jszip';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import { hasTrackedChanges, MAX_FILE_BYTES, containsTrackedChanges, refusalFor } from '../../src/app/validate';
import {
  estimateOcrRemainingSeconds,
  fileKindOf,
  pairKindFor,
  refusalForMeta,
} from '../../src/app/validate-meta';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

async function docx(body: string, extra: Record<string, string> = {}): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types/>');
  zip.file('word/document.xml', `<w:document ${NS}><w:body>${body}</w:body></w:document>`);
  for (const [name, xml] of Object.entries(extra)) zip.file(name, xml);
  return zip.generateAsync({ type: 'uint8array' });
}

async function samplePdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const page = doc.addPage([612, 792]);
  page.drawText('Master Services Agreement', { x: 72, y: 720, size: 12, font });
  return doc.save();
}

function makeEncryptedPdfBytes(): Uint8Array {
  // Minimal syntactically valid PDF with /Encrypt dictionary so PDF.js raises PasswordException
  const header = '%PDF-1.4\n';
  const obj1 = '1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n';
  const obj2 = '2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n';
  const obj3 = '3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>\nendobj\n';
  const hex64 = '0123456789ABCDEF'.repeat(4);
  const obj4 = `4 0 obj\n<< /Filter /Standard /V 1 /R 2 /Length 40 /P -4 /O <${hex64}> /U <${hex64}> >>\nendobj\n`;
  const bodyParts = [obj1, obj2, obj3, obj4];
  let offset = header.length;
  const offsets: number[] = [];
  for (const part of bodyParts) {
    offsets.push(offset);
    offset += part.length;
  }
  const xref = [
    `xref\n0 5\n0000000000 65535 f \n`,
    ...offsets.map((off) => `${String(off).padStart(10, '0')} 00000 n \n`),
  ].join('');
  const trailer = `trailer\n<< /Size 5 /Root 1 0 R /Encrypt 4 0 R /ID [<${hex64.slice(0, 32)}> <${hex64.slice(0, 32)}>] >>\nstartxref\n${offset}\n%%EOF\n`;
  return new TextEncoder().encode(header + bodyParts.join('') + xref + trailer);
}

const file = (name: string, bytes: Uint8Array, size = bytes.length) => ({ name, size, bytes: async () => bytes });
const refusal = async (body: string, extra?: Record<string, string>): Promise<string | undefined> => refusalFor(file('a.docx', await docx(body, extra)), 'original');

describe('uploads: what is refused, and what is recognised', () => {
  it('accepts a clean Word document, whatever the case of its extension', async () => {
    const clean = await docx('<w:p><w:r><w:t>Insert and delete are just words here: ins del.</w:t></w:r></w:p>');
    expect(await refusalFor(file('a.docx', clean), 'original')).toBeUndefined();
    expect(await refusalFor(file('A.DOCX', clean), 'modified')).toBeUndefined();
  });

  it.each([
    ['inserted text', '<w:p><w:ins w:id="1"><w:r><w:t>x</w:t></w:r></w:ins></w:p>'],
    ['deleted text', '<w:p><w:del w:id="1"><w:r><w:delText>x</w:delText></w:r></w:del></w:p>'],
    ['moved text', '<w:p><w:moveFrom w:id="1"><w:r><w:t>x</w:t></w:r></w:moveFrom></w:p>'],
    ['a tracked paragraph mark', '<w:p><w:pPr><w:rPr><w:ins w:id="1"/></w:rPr></w:pPr></w:p>'],
    ['a character formatting change', '<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="1"><w:rPr/></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p>'],
    ['a paragraph formatting change', '<w:p><w:pPr><w:pPrChange w:id="1"><w:pPr/></w:pPrChange></w:pPr></w:p>'],
    ['a section change', '<w:sectPr><w:sectPrChange w:id="1"><w:sectPr/></w:sectPrChange></w:sectPr>'],
    ['a table property change', '<w:tbl><w:tblPr><w:tblPrChange w:id="1"><w:tblPr/></w:tblPrChange></w:tblPr></w:tbl>'],
    ['a tracked table cell', '<w:tbl><w:tr><w:tc><w:tcPr><w:cellIns w:id="1"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>'],
    ['a deleted table cell', '<w:tbl><w:tr><w:tc><w:tcPr><w:cellDel w:id="1"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>'],
    ['a numbering change', '<w:p><w:pPr><w:numPr><w:numberingChange w:id="1" w:original="1."/></w:numPr></w:pPr></w:p>'],
  ])('accepts a document with %s, and recognises that it holds tracked changes', async (_name, body) => {
    // Owner's decision of 2026-11-24: such a document is no longer refused; it is compared as if its changes had been accepted, with a notice.
    expect(await refusal(body)).toBeUndefined();
    expect(await containsTrackedChanges(await docx(body))).toBe(true);
  });

  it('recognises tracked changes under a different namespace prefix, and in headers or footnotes; and none in a clean document', async () => {
    const other = '<x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:body><x:p><x:ins x:id="1"><x:r><x:t>y</x:t></x:r></x:ins></x:p></x:body></x:document>';
    expect(hasTrackedChanges(other)).toBe(true);
    const inHeader = { 'word/header1.xml': `<w:hdr ${NS}><w:p><w:del w:id="1"><w:r><w:delText>x</w:delText></w:r></w:del></w:p></w:hdr>` };
    expect(await containsTrackedChanges(await docx('<w:p/>', inHeader))).toBe(true);
    const inNotes = { 'word/footnotes.xml': `<w:footnotes ${NS}><w:footnote w:id="1"><w:p><w:ins w:id="1"><w:r><w:t>x</w:t></w:r></w:ins></w:p></w:footnote></w:footnotes>` };
    expect(await containsTrackedChanges(await docx('<w:p/>', inNotes))).toBe(true);
    expect(await containsTrackedChanges(await docx('<w:p><w:r><w:t>Insert and delete are just words here: ins del.</w:t></w:r></w:p>'))).toBe(false);
  });

  it('does not mistake a drawing for a tracked change (a freeform shape is drawn with "moveTo"; found on real contracts)', async () => {
    const shape = '<w:p><w:r><w:drawing><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:custGeom><a:pathLst><a:path><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="5" y="5"/></a:lnTo></a:path></a:pathLst></a:custGeom></a:graphic></w:drawing></w:r></w:p>';
    expect(await containsTrackedChanges(await docx(shape))).toBe(false);
    expect(hasTrackedChanges(`<w:document ${NS}><w:body>${shape}</w:body></w:document>`)).toBe(false);
    // The same name in Word's own markup still counts, and so does Word's markup as the default namespace.
    expect(await containsTrackedChanges(await docx(`${shape}<w:p><w:moveTo w:id="1"><w:r><w:t>x</w:t></w:r></w:moveTo></w:p>`))).toBe(true);
    expect(hasTrackedChanges('<document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><body><p><ins id="1"><r><t>y</t></r></ins></p></body></document>')).toBe(true);
  });

  it('refuses old, foreign, oversized, empty and unreadable files in plain words, without reading an oversized file', async () => {
    const never = { bytes: async (): Promise<Uint8Array> => { throw new Error('must not be read'); } };
    expect(await refusalFor({ name: 'old.doc', size: 10, ...never }, 'original')).toMatch(/old-format Word file \(\.doc\)/);
    expect(await refusalFor({ name: 'notes.txt', size: 10, ...never }, 'modified')).toMatch(/Only \.docx and \.pdf files can be compared\./);
    expect(await refusalFor({ name: 'macro.docm', size: 10, ...never }, 'original')).toMatch(/Only \.docx and \.pdf files can be compared\./);
    expect(await refusalFor({ name: 'big.docx', size: MAX_FILE_BYTES + 1, ...never }, 'original')).toMatch(/larger than 25 MB/);
    expect(await refusalFor({ name: 'big.pdf', size: MAX_FILE_BYTES + 1, ...never }, 'modified')).toMatch(/larger than 25 MB/);
    expect(await refusalFor({ name: 'empty.pdf', size: 0, ...never }, 'original')).toMatch(/is empty/);
    expect(await refusalFor(file('fake.docx', new TextEncoder().encode('not a zip')), 'original')).toMatch(/could not be read as a Word document/);
    expect(await refusalFor(file('fake.pdf', new TextEncoder().encode('not a pdf')), 'original')).toMatch(/could not be read as a PDF file/);
  });

  it('accepts valid PDFs (including leading junk offset before %PDF-), refuses password-protected PDFs, and routes pairKind', async () => {
    const validPdf = await samplePdf();
    expect(refusalForMeta({ name: 'contract.PDF', size: validPdf.length }, 'original')).toBeUndefined();
    expect(await refusalFor(file('contract.pdf', validPdf), 'original')).toBeUndefined();

    // PDF spec allows up to 1,024 leading bytes before %PDF-
    const withPrefix = new Uint8Array(validPdf.length + 16);
    withPrefix.set(new TextEncoder().encode('JUNK-HEADER-123\n'), 0);
    withPrefix.set(validPdf, 16);
    expect(await refusalFor(file('prefixed.pdf', withPrefix), 'modified')).toBeUndefined();

    const encrypted = makeEncryptedPdfBytes();
    expect(await refusalFor(file('locked.pdf', encrypted), 'original')).toBe(
      'The original is password-protected. Please save an unlocked PDF copy and upload that.',
    );
    expect(await refusalFor(file('locked.pdf', encrypted), 'modified')).toBe(
      'The modified document is password-protected. Please save an unlocked PDF copy and upload that.',
    );

    // Owner-password-only encrypted PDF (empty user password opens cleanly in PDF.js) must still be refused:
    const { createHash } = await import('node:crypto');
    const pad = Uint8Array.from([
      0x28, 0xbf, 0x4e, 0x5e, 0x4e, 0x75, 0x8a, 0x41, 0x64, 0x00, 0x4e, 0x56, 0xff, 0xfa, 0x01, 0x08,
      0x2e, 0x2e, 0x00, 0xb6, 0xd0, 0x68, 0x3e, 0x80, 0x2f, 0x0c, 0xa9, 0xfe, 0x64, 0x53, 0x69, 0x7a,
    ]);
    const rc4 = (key: Uint8Array, input: Uint8Array): Uint8Array => {
      const s = Array.from({ length: 256 }, (_, i) => i);
      let j = 0;
      for (let i = 0; i < 256; i++) {
        j = (j + s[i]! + key[i % key.length]!) & 0xff;
        [s[i], s[j]] = [s[j]!, s[i]!];
      }
      const out = new Uint8Array(input.length);
      let i = 0;
      j = 0;
      for (let k = 0; k < input.length; k++) {
        i = (i + 1) & 0xff;
        j = (j + s[i]!) & 0xff;
        [s[i], s[j]] = [s[j]!, s[i]!];
        out[k] = input[k]! ^ s[(s[i]! + s[j]!) & 0xff]!;
      }
      return out;
    };
    const fileId = Uint8Array.from({ length: 16 }, (_, idx) => idx + 1);
    const ownerHash = new Uint8Array(32).fill(0x41);
    const pVal = new Uint8Array(4);
    new DataView(pVal.buffer).setInt32(0, -4, true);
    const encKey = createHash('md5').update(pad).update(ownerHash).update(pVal).update(fileId).digest().subarray(0, 5);
    const userHash = rc4(encKey, pad);
    const toHex = (b: Uint8Array): string => Array.from(b, (x) => x.toString(16).padStart(2, '0')).join('');
    const h = '%PDF-1.4\n';
    const parts = [
      '1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n',
      '2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n',
      '3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>\nendobj\n',
      `4 0 obj\n<< /Filter /Standard /V 1 /R 2 /Length 40 /P -4 /O <${toHex(ownerHash)}> /U <${toHex(userHash)}> >>\nendobj\n`,
    ];
    let pos = h.length;
    const offs: number[] = [];
    for (const part of parts) {
      offs.push(pos);
      pos += part.length;
    }
    const xref = ['xref\n0 5\n0000000000 65535 f \n', ...offs.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`)].join('');
    const ownerLocked = new TextEncoder().encode(
      `${h}${parts.join('')}${xref}trailer\n<< /Size 5 /Root 1 0 R /Encrypt 4 0 R /ID [<${toHex(fileId)}> <${toHex(fileId)}>] >>\nstartxref\n${pos}\n%%EOF\n`,
    );
    expect(await refusalFor(file('owner-locked.pdf', ownerLocked), 'original')).toBe(
      'The original is password-protected. Please save an unlocked PDF copy and upload that.',
    );

    expect(fileKindOf('a.DOCX')).toBe('docx');
    expect(fileKindOf('b.pdf')).toBe('pdf');
    expect(fileKindOf('c.doc')).toBeUndefined();

    expect(pairKindFor('docx', 'docx')).toBe('docx-docx');
    expect(pairKindFor('pdf', 'pdf')).toBe('pdf-pdf');
    expect(pairKindFor('docx', 'pdf')).toBe('word-pdf');
    expect(pairKindFor('pdf', 'docx')).toBe('word-pdf');
  });

  it('calibrates OCR remaining ETA from 12s/page baseline to running average', () => {
    expect(estimateOcrRemainingSeconds(0, 5, 0)).toBe(60);
    expect(estimateOcrRemainingSeconds(1, 5, 10_000)).toBe(40);
    expect(estimateOcrRemainingSeconds(2, 5, 16_000)).toBe(24);
    expect(estimateOcrRemainingSeconds(5, 5, 40_000)).toBe(0);
  });

  it('validates structure, tracked changes, and mainTextSize selectively without decompressing media parts', async () => {
    const z = new JSZip();
    z.file('[Content_Types].xml', '<Types/>');
    z.file('word/document.xml', `<w:document ${NS}><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>`);
    const pic = Uint8Array.from({ length: 2048 }, (_, i) => (i * 37) & 0xff);
    z.file('word/media/pic.bin', pic);
    const base = await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    // Corrupt compressed stream of word/media/pic.bin in the raw ZIP while keeping its name in the central directory:
    const needle = new TextEncoder().encode('word/media/pic.bin');
    const brokenMedia = new Uint8Array(base);
    for (let i = 0; i < brokenMedia.length - needle.length - 30; i++) {
      if (brokenMedia[i] === 0x50 && brokenMedia[i + 1] === 0x4b && brokenMedia[i + 2] === 0x03 && brokenMedia[i + 3] === 0x04) {
        const nameLen = brokenMedia[i + 26]! | (brokenMedia[i + 27]! << 8);
        const extraLen = brokenMedia[i + 28]! | (brokenMedia[i + 29]! << 8);
        if (nameLen === needle.length && needle.every((b, k) => brokenMedia[i + 30 + k] === b)) {
          const dataStart = i + 30 + nameLen + extraLen;
          for (let k = 0; k < 24 && dataStart + k < brokenMedia.length; k++) brokenMedia[dataStart + k] = brokenMedia[dataStart + k]! ^ 0xff;
          break;
        }
      }
    }
    expect(await refusalFor(file('with-media.docx', brokenMedia), 'original')).toBeUndefined();
    expect(await containsTrackedChanges(brokenMedia)).toBe(false);
    const { mainTextSize } = await import('../../src/app/validate');
    expect(await mainTextSize(brokenMedia)).toBeGreaterThan(0);

    const alt = new JSZip();
    alt.file('[Content_Types].xml', '<Types/>');
    alt.file('word/Document2.XML', `<w:document ${NS}><w:body><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:body></w:document>`);
    expect(await mainTextSize(await alt.generateAsync({ type: 'uint8array' }))).toBeGreaterThan(0);
  });
});
