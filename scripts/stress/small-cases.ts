/**
 * Stress test findings, each reduced to a tiny generated document (nothing here comes from a real contract). Runs both
 * engines on each and says whether the fault shows, so that a fix can be seen to work.
 *
 * The two PDF cases need the converter: PDF_CONVERTER_URL=http://127.0.0.1:8099 (see `npm run build:pdf-image`).
 *
 * Usage: npx tsx scripts/stress/small-cases.ts [part of a name]
 */
import { readFileSync } from 'node:fs';
import { initialize } from 'docxodus/core';
import { checkPdfComplete, checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';
import initDocxWasm, { compare_docx } from '../../src/producer/docx-wasm/docx_compare_wasm.js';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { makePrintCopy } from '../../src/producer/print-copy';
import { produceTrackedChanges } from '../../src/producer/produce';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${REL}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`;
const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w15"';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const TYPES: Record<string, string> = { header: 'header+xml', footer: 'footer+xml', styles: 'styles+xml', numbering: 'numbering+xml', footnotes: 'footnotes+xml', endnotes: 'endnotes+xml' };
const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';

interface Doc { body: string; rels?: [id: string, kind: string, target: string][]; parts?: Record<string, string> }
/** A Word file of one paragraph list, with whatever extra files and links the case needs. */
async function docx({ body, rels = [], parts = {} }: Doc): Promise<Uint8Array> {
  const files = new Map<string, Uint8Array>(), put = (n: string, x: string): void => void files.set(n, new TextEncoder().encode(x));
  const all = [['rIdS', 'styles', 'styles.xml'], ...rels] as [string, string, string][];
  put('[Content_Types].xml', `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${all.filter(([, k]) => TYPES[k]).map(([, k, t]) => `<Override PartName="/word/${t}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${TYPES[k]}"/>`).join('')}</Types>`);
  put('_rels/.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  put('word/_rels/document.xml.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${all.map(([i, k, t]) => `<Relationship Id="${i}" Type="${REL}/${k}" Target="${t}"${k === 'hyperlink' ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`);
  put('word/styles.xml', `${HEAD}<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${parts.styles ?? ''}</w:styles>`);
  put('word/document.xml', `${HEAD}<w:document ${NS}><w:body>${body}</w:body></w:document>`);
  for (const [n, x] of Object.entries(parts)) if (n !== 'styles') put(n.startsWith('../') ? n.slice(3) : `word/${n}`, `${HEAD}${x}`);
  return zip(files);
}
const r = (t: string, look = ''): string => `<w:r>${look ? `<w:rPr>${look}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (inner: string, settings = ''): string => `<w:p>${settings ? `<w:pPr>${settings}</w:pPr>` : ''}${inner}</w:p>`;
const fld = (code: string, shown: string): string => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const END = `<w:sectPr>${PAGE}</w:sectPr>`;
const CLAUSE = p(r('The Supplier shall provide the Services with reasonable skill and care at all times.'));
const contents = (mark: string, page: string): string => p(`<w:hyperlink w:anchor="${mark}" w:history="1">${r('1. Definitions')}<w:r><w:tab/></w:r>${fld(`PAGEREF ${mark} \\h`, page)}</w:hyperlink>`) + CLAUSE + p(`<w:bookmarkStart w:id="1" w:name="${mark}"/>${r('1. Definitions')}<w:bookmarkEnd w:id="1"/>`) + END;
const part = (kind: 'hdr' | 'ftr', text: string): string => `<w:${kind} ${NS}>${p(r(text))}</w:${kind}>`;
const THEME = '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements/></a:theme>';
const numbering = (extra: string, attr: string, format: string): string => `<w:numbering ${NS} ${extra}><w:abstractNum w:abstractNumId="1" ${attr}><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="(%1)"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;
const NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const NOTES: [string, string, string] = ['rIdF', 'footnotes', 'footnotes.xml'];
const footnotes = (...texts: string[]): string => `<w:footnotes ${NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${texts.map((t, i) => `<w:footnote w:id="${i + 1}">${p(`<w:r><w:footnoteRef/></w:r>${r(` ${t}`)}`)}</w:footnote>`).join('')}</w:footnotes>`;
const REPEATING = (t: string): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(r('Description'))}</w:tc></w:tr><w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="8"/></w:sdtPr><w:sdtContent><w:tr><w:tc><w:tcPr/>${p(r(`${t} of the first batch`))}</w:tc></w:tr></w:sdtContent></w:sdt></w:sdtContent></w:sdt></w:tbl>`;
const BOX = (t: string): string => `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="box1" style="width:200pt;height:40pt"><v:textbox><w:txbxContent>${p(r(t))}${p('')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const REPLACED_CONTENTS = ((): string => {
  const by = 'w:author="A" w:date="2026-01-01T00:00:00Z"';
  let n = 900;
  const line = (kind: 'ins' | 'del', t: string): string => `<w:p><w:pPr><w:rPr><w:${kind} w:id="${n++}" ${by}/></w:rPr></w:pPr><w:${kind} w:id="${n++}" ${by}><w:r><w:${kind === 'del' ? 'delText' : 't'}>${t}</w:${kind === 'del' ? 'delText' : 't'}></w:r></w:${kind}></w:p>`;
  const block = (kind: 'ins' | 'del', id: number, lines: string[]): string => {
    const [Range, a, b] = [`customXml${kind === 'ins' ? 'Ins' : 'Del'}Range`, n++, n++];
    return `<w:${Range}Start w:id="${a}" ${by}/><w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent><w:${Range}End w:id="${a}"/>${lines.map((t) => line(kind, t)).join('')}<w:${Range}Start w:id="${b}" ${by}/></w:sdtContent></w:sdt><w:${Range}End w:id="${b}"/>`;
  };
  return block('del', 71, ['Contents', 'Fees 1']) + block('ins', 72, ['Contents', 'Fees 2']);
})();
const LETTERHEAD = (law: string): string => CLAUSE + `<w:p><w:pPr><w:pageBreakBefore/></w:pPr>${r(`This Agreement is governed by the law of ${law}.`)}</w:p>` + `<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="page" w:horzAnchor="margin" w:tblpX="1" w:tblpY="300"/><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${p(r('FINAL FINANCIAL REPORT XYZ'))}</w:tc></w:tr></w:tbl>${p('')}` + `<w:sectPr><w:headerReference w:type="default" r:id="rId8"/>${PAGE}</w:sectPr>`;
const ENDNOTES = `<w:endnotes ${NS}><w:endnote w:type="separator" w:id="-1">${p(r('encl'))}</w:endnote><w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote></w:endnotes>`;
const ref = (n: number): string => `<w:r><w:footnoteReference w:id="${n}"/></w:r>`;
const FEE = r('The Customer shall pay the Fees within thirty days of the date of each invoice.'), LAW = r('This Agreement is governed by the law of England and Wales.');

interface Case { name: string; what: string; original: Doc; modified: Doc; /** Make the PDF too, as the page does, and check it. */ pdf?: boolean; /** Beyond what the Checker says: what is wrong with the file? '' when nothing is. */ also?: (files: Map<string, Uint8Array>, again: () => Promise<Uint8Array>) => Promise<string> | string }
const CONVERTER = process.env.PDF_CONVERTER_URL;
async function pdfOf(staticRedline: Uint8Array): Promise<string> {
  if (!CONVERTER) return '';
  const reply = await fetch(`${CONVERTER}/convert`, { method: 'POST', headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }, body: new Blob([(await makePrintCopy(staticRedline)).slice().buffer]) });
  if (!reply.ok) return `NO PDF: the converter refuses the redline (${reply.status})`;
  const report = await checkPdfComplete({ staticRedline, pdf: new Uint8Array(await reply.arrayBuffer()) });
  return report.passed ? '' : `PDF WARNING: ${report.checks.find((k) => !k.passed)?.failure?.message?.slice(0, 200)}`;
}
const text = (f: Map<string, Uint8Array>, n: string): string => new TextDecoder().decode(f.get(n) ?? new Uint8Array());
const link = (id: string, url: string): [string, string, string] => [id, 'hyperlink', url];
const CASES: Case[] = [
  { name: 'contents line whose bookmark was renewed', what: 'The bookmarks behind a table of contents get new names when the table is rebuilt: so in 75 of the 88 real pairs of the stress test that have linked contents pages.', original: { body: contents('_Toc100', '3') }, modified: { body: contents('_Toc200', '4') } },
  {
    name: 'link to an address the contract links to twice', what: 'One word of a link\'s text changed, and the new file links to that address in two places. The engine takes either of the two internal numbers; with the wrong one the link comes out in pieces.',
    original: { body: p(`${r('See the ')}<w:hyperlink r:id="rId7">${r('Buying for Victoria website')}</w:hyperlink>${r(' for help.')}`) + CLAUSE + END, rels: [link('rId7', 'https://example.org/a')] }, modified: { body: p(`${r('See the ')}<w:hyperlink r:id="rId3">${r('Buying to Victoria website')}</w:hyperlink>${r(' for help.')}`) + CLAUSE + p(`<w:hyperlink r:id="rId4">${r('More')}</w:hyperlink>`) + END, rels: [link('rId3', 'https://example.org/a'), link('rId4', 'https://example.org/a')] },
    also: async (_f, again) => { let split = 0; for (let i = 0; i < 24; i++) if ((text(await unzip(await again()), 'word/document.xml').match(/<w:hyperlink/g) ?? []).length > 2) split++; return split ? `the link comes out in pieces in ${split} of 24 further runs` : ''; },
  },
  { name: 'two links side by side to one place', what: 'Contracts written in Google Docs hold a table of contents made this way.', original: { body: p(`<w:hyperlink w:anchor="a">${r('1.')}</w:hyperlink><w:hyperlink w:anchor="a"><w:r><w:tab/></w:r></w:hyperlink>${r('Interpretation')}`) + CLAUSE + END }, modified: { body: p(`<w:hyperlink w:anchor="a">${r('1.')}</w:hyperlink><w:hyperlink w:anchor="a"><w:r><w:tab/></w:r></w:hyperlink>${r('Interpretation and construction')}`) + CLAUSE + END } },
  { name: 'section removed, its number now used by another file', what: 'A section with its own header is deleted. The redline keeps the old internal number of that header, which in the new file belongs to something else (here the theme).', original: { body: CLAUSE + p(r('Schedule 1 is set out here in full.'), `<w:sectPr><w:headerReference w:type="default" r:id="rId9"/>${PAGE}</w:sectPr>`) + CLAUSE + `<w:sectPr><w:headerReference w:type="default" r:id="rId8"/>${PAGE}</w:sectPr>`, rels: [['rId9', 'header', 'header1.xml'], ['rId8', 'header', 'header2.xml']], parts: { 'header1.xml': part('hdr', 'Schedule header'), 'header2.xml': part('hdr', 'Main header') } }, modified: { body: CLAUSE + CLAUSE + `<w:sectPr><w:headerReference w:type="default" r:id="rId8"/>${PAGE}</w:sectPr>`, rels: [['rId8', 'header', 'header1.xml'], ['rId9', 'theme', 'theme1.xml']], parts: { 'header1.xml': part('hdr', 'Main header'), 'theme1.xml': THEME } } },
  { name: 'section removed, its number now used by a footer', what: 'As above, but the number belongs to a footer in the new file: the redline then shows a footer as a header.', original: { body: CLAUSE + p(r('Schedule 1 is set out here in full.'), `<w:sectPr><w:headerReference w:type="default" r:id="rId9"/>${PAGE}</w:sectPr>`) + CLAUSE + END, rels: [['rId9', 'header', 'header1.xml']], parts: { 'header1.xml': part('hdr', 'Schedule header') } }, modified: { body: CLAUSE + CLAUSE + `<w:sectPr><w:footerReference w:type="default" r:id="rId9"/>${PAGE}</w:sectPr>`, rels: [['rId9', 'footer', 'footer1.xml']], parts: { 'footer1.xml': part('ftr', 'Page footer') } } },
  { name: 'list settings from a newer Word', what: 'The original\'s list definition carries a setting of a newer Word, and the modified file was saved by a program that does not declare those settings.', original: { body: p(r('First matter to be agreed.'), NUM) + CLAUSE + END, rels: [['rId5', 'numbering', 'numbering.xml']], parts: { 'numbering.xml': numbering(W15, 'w15:restartNumberingAfterBreak="0"', 'lowerLetter') } }, modified: { body: p(r('First matter to be agreed upon.'), NUM) + CLAUSE + END, rels: [['rId5', 'numbering', 'numbering.xml']], parts: { 'numbering.xml': numbering('', '', 'decimal') } } },
  { name: 'field that runs over two paragraphs', what: 'The end of a field stands in a paragraph of its own; the middle marker must stay in front of the text it introduces.', original: { body: p(`<w:r><w:fldChar w:fldCharType="begin"/></w:r>${'<w:r><w:instrText xml:space="preserve">HYPERLINK "https://example.org</w:instrText></w:r>'}`) + p(`<w:r><w:instrText>"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r('https://example.org/standard-contract/')}`) + p(`<w:r><w:fldChar w:fldCharType="end"/></w:r>${r('is the place to look.')}`) + CLAUSE + END }, modified: { body: p(`<w:r><w:fldChar w:fldCharType="begin"/></w:r>${'<w:r><w:instrText xml:space="preserve">HYPERLINK "https://example.org</w:instrText></w:r>'}`) + p(`<w:r><w:instrText>"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r('https://example.org/standard-contract/')}`) + p(`<w:r><w:fldChar w:fldCharType="end"/></w:r>${r('is the only place to look.')}`) + CLAUSE + END } },
  { name: 'two italic paragraphs joined', what: 'The space put in between the two sentences loses its italics.', original: { body: p(r('The contingency is a provisional sum under the Contract.', '<w:i/>'), '<w:rPr><w:i/></w:rPr>') + p(r('The estimated cost of special work is to be shown.', '<w:i/>')) + CLAUSE + END }, modified: { body: p(r('The contingency is a provisional sum under the Contract. ', '<w:i/>') + r('The estimated cost of special work is to be shown.', '<w:i/>'), '<w:rPr><w:i/></w:rPr>') + CLAUSE + END } },
  { name: 'paragraph with a footnote removed', what: 'A clause goes, and its footnote with it. The other footnote stays.', original: { body: p(FEE + ref(1)) + CLAUSE + p(LAW + ref(2)) + END, rels: [NOTES], parts: { 'footnotes.xml': footnotes('Payment terms were agreed on 1 May.', 'Scots law was considered.') } }, modified: { body: CLAUSE + p(LAW + ref(1)) + END, rels: [NOTES], parts: { 'footnotes.xml': footnotes('Scots law was considered.') } } },
  { name: 'only footnote removed with its paragraph', what: 'The same, in a contract left with no footnotes.', original: { body: p(FEE + ref(1)) + CLAUSE + p(LAW) + END, rels: [NOTES], parts: { 'footnotes.xml': footnotes('Payment terms were agreed on 1 May.') } }, modified: { body: CLAUSE + p(LAW) + END, rels: [NOTES], parts: { 'footnotes.xml': footnotes() } } },
  { name: 'footnote removed from a sentence that stays', what: 'Only the footnote goes.', original: { body: p(FEE + ref(1)) + CLAUSE + p(LAW + ref(2)) + END, rels: [NOTES], parts: { 'footnotes.xml': footnotes('Payment terms were agreed on 1 May.', 'Scots law was considered.') } }, modified: { body: p(FEE) + CLAUSE + p(LAW + ref(1)) + END, rels: [NOTES], parts: { 'footnotes.xml': footnotes('Scots law was considered.') } } },
  { name: 'table whose rows hold footnotes, one row removed', what: 'The same inside a table.', original: { body: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(FEE + ref(1))}</w:tc></w:tr><w:tr><w:tc><w:tcPr/>${p(LAW + ref(2))}</w:tc></w:tr></w:tbl>${CLAUSE}${END}`, rels: [NOTES], parts: { 'footnotes.xml': footnotes('Payment terms were agreed on 1 May.', 'Scots law was considered.') } }, modified: { body: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(LAW + ref(1))}</w:tc></w:tr></w:tbl>${CLAUSE}${END}`, rels: [NOTES], parts: { 'footnotes.xml': footnotes('Scots law was considered.') } } },
  { name: 'table cell that is wholly a form field', what: 'The engine adds an empty line to the cell.', original: { body: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${p(r('Name of the Supplier'))}</w:sdtContent></w:sdt></w:tc></w:tr></w:tbl>${CLAUSE}${END}` }, modified: { body: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${p(r('Name of the Contractor'))}</w:sdtContent></w:sdt></w:tc></w:tr></w:tbl>${CLAUSE}${END}` } },
  { name: 'table rows in a repeating section', what: 'A form in which the reader can add further rows (two form fields, one inside the other, round each row). The rows are gone from the redline.', original: { body: REPEATING('Delivery') + p(r('The Supplier shall deliver on time.')) + END }, modified: { body: REPEATING('Delivery') + p(r('The Contractor shall deliver on time.')) + END } },
  { name: 'text box that ends with an empty line, removed', what: 'A FALSE REFUSAL, whichever engine ran. The words in the box are struck through as they should be; but our own redline adds its note ("¶ break removed") at the empty line, and the Checker objects that this note is not struck through.', original: { body: CLAUSE + p(FEE + BOX('Note to the Client: remove before signature.')) + p(LAW) + END }, modified: { body: CLAUSE + p(FEE) + p(LAW) + END } },
  { name: 'upload with its whole table of contents already struck out and replaced', what: 'An upload that holds tracked changes is read as if they were accepted. Where a whole block (a table of contents) was marked as deleted, that step leaves an empty line behind. The step exists twice, with the same fault in both: src/producer/accept-changes.ts (for docxodus) and crates/redline-docx-core/src/accept.rs (for Rust).', original: { body: CLAUSE + REPLACED_CONTENTS + p(FEE) + END }, modified: { body: CLAUSE + `<w:sdt><w:sdtPr><w:id w:val="72"/></w:sdtPr><w:sdtContent>${p(r('Contents'))}${p(r('Fees 2'))}</w:sdtContent></w:sdt>` + p(FEE + r(' in full')) + END } },
  { name: 'field code with other spacing', what: 'Word writes the hidden code of a cross-reference with one space or two; the page shows the same.', original: { body: p(`${r('There are ')}${fld('PAGEREF EndOfForm', '9')}${r(' pages in this form.')}`) + END }, modified: { body: p(`${r('There are ')}${fld(' PAGEREF  EndOfForm ', '9')}${r(' pages in this form.')}`) + END } },
  {
    name: 'form field (content control) in a sentence', what: 'A blank to be filled in, such as a date picker or a drop-down list. The words come through, the control itself is gone.',
    original: { body: p(`${r('The Commencement Date is ')}<w:sdt><w:sdtPr><w:tag w:val="Start"/><w:date/></w:sdtPr><w:sdtContent>${r('1 May 2026')}</w:sdtContent></w:sdt>${r(' unless agreed.')}`) + CLAUSE + END }, modified: { body: p(`${r('The Commencement Date is ')}<w:sdt><w:sdtPr><w:tag w:val="Start"/><w:date/></w:sdtPr><w:sdtContent>${r('1 May 2026')}</w:sdtContent></w:sdt>${r(' unless otherwise agreed.')}`) + CLAUSE + END },
    also: (f) => (/<w:sdt[ >]/.test(text(f, 'word/document.xml')) ? '' : 'the form field is gone from the redline'),
  },
  {
    name: 'page set-up changed in a section with a header', what: 'The record of the old page set-up holds a header reference, which Word\'s own rules for that record do not allow.',
    original: { body: CLAUSE + `<w:sectPr><w:headerReference w:type="default" r:id="rId8"/>${PAGE}</w:sectPr>`, rels: [['rId8', 'header', 'header1.xml']], parts: { 'header1.xml': part('hdr', 'Header') } }, modified: { body: CLAUSE + `<w:sectPr><w:headerReference w:type="default" r:id="rId8"/>${PAGE.replace('w:top="1440"', 'w:top="1000"')}</w:sectPr>`, rels: [['rId8', 'header', 'header1.xml']], parts: { 'header1.xml': part('hdr', 'Header') } },
    also: (f) => (/<w:sectPrChange[^>]*><w:sectPr[^>]*><w:(header|footer)Reference/.test(text(f, 'word/document.xml')) ? 'header reference inside the record of the old page set-up (not allowed)' : ''),
  },
  {
    name: 'row with its own table settings changed', what: 'The two boxes of settings of a table row come out in the wrong order.',
    original: { body: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${['Fee', 'Term', 'Notice'].map((t) => `<w:tr><w:tblPrEx><w:tblCellMar><w:top w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPrEx><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr/>${p(r(`${t} is as set out below`))}</w:tc></w:tr>`).join('')}</w:tbl>${CLAUSE}${END}` }, modified: { body: `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${['Fee', 'Notice'].map((t) => `<w:tr><w:tblPrEx><w:tblCellMar><w:top w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPrEx><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr/>${p(r(`${t} is as set out below`))}</w:tc></w:tr>`).join('')}</w:tbl>${CLAUSE}${END}` },
    also: (f) => (/<\/w:trPr><w:tblPrEx/.test(text(f, 'word/document.xml')) ? 'a table row\'s settings are in an order Word\'s rules forbid' : ''),
  },
  {
    name: 'paragraph in a style only the original has', what: 'A deleted paragraph refers to a style that the redline does not define.',
    original: { body: CLAUSE + p(r('This recital was in the old form only.'), '<w:pStyle w:val="OldRecital"/>') + END, parts: { styles: '<w:style w:type="paragraph" w:styleId="OldRecital"><w:name w:val="Old Recital"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' } }, modified: { body: CLAUSE + END },
    also: (f) => (/w:val="OldRecital"/.test(text(f, 'word/document.xml')) && !/w:styleId="OldRecital"/.test(text(f, 'word/styles.xml')) ? 'the deleted paragraph\'s style is not in the file, so it shows as plain text' : ''),
  },
  {
    name: 'style changed in a way nobody can see', what: 'The new file\'s clause style no longer states a size for Arabic and Hebrew letters. Nothing looks different, but every word is recorded as a formatting change.',
    original: { body: [1, 2, 3].map(() => p(r('The Supplier shall provide the Services with reasonable skill and care at all times.'), '<w:pStyle w:val="Clause"/>')).join('') + END, parts: { styles: '<w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:rPr><w:szCs w:val="24"/></w:rPr></w:style>' } }, modified: { body: [1, 2, 3].map(() => p(r('The Supplier shall provide the Services with reasonable skill and care at all times.'), '<w:pStyle w:val="Clause"/>')).join('') + END, parts: { styles: '<w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/></w:style>' } },
    also: (f) => { const n = (text(f, 'word/document.xml').match(/<w:rPrChange/g) ?? []).length; return n ? `${n} formatting changes recorded in 3 clauses that look the same in both files` : ''; },
  },
  { name: 'PDF: hidden data in two folders whose names differ in one capital', what: 'Word files sometimes hold both "customXml" and "customXML" (5 of the 552 real contracts). The redline is fine, but the converter refuses it, so there is no PDF.', pdf: true, original: { body: CLAUSE + p(LAW) + END, parts: { '../customXml/item1.xml': '<a/>', '../customXML/item2.xml': '<a/>' } }, modified: { body: CLAUSE + p(r('This Agreement is governed by the law of Scotland.')) + END, parts: { '../customXml/item1.xml': '<a/>', '../customXML/item2.xml': '<a/>' } } },
  { name: 'old smart tag', what: 'Word 2003 wrapped place names and dates in "smart tags", and many long-lived precedents still hold them. The settings of the tag end up inside a piece of text, where the rules of the file format do not allow them.', also: (f) => (/<w:r>(?:(?!<\/w:r>)[\s\S])*<w:smartTagPr/.test(text(f, 'word/document.xml')) ? 'breaks the rules of the file format (smartTagPr inside a run)' : ''), original: { body: p(`${r('The premises are in ')}<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place"><w:smartTagPr><w:attr w:name="Country" w:val="Scotland"/></w:smartTagPr>${r('Glasgow')}</w:smartTag>${r(' and nowhere else.')}`) + CLAUSE + p(FEE) + END }, modified: { body: p(`${r('The premises are in ')}<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place"><w:smartTagPr><w:attr w:name="Country" w:val="Scotland"/></w:smartTagPr>${r('Glasgow')}</w:smartTag>${r(' and nowhere else.')}`) + CLAUSE + p(FEE + r(' in full')) + END } },
  { name: 'PDF: text of the contract printed in the top margin', what: 'The title of a form, in a table placed at the very top of the page. The PDF is complete, but the check leaves out everything printed in the strips kept for headers and footers, so it reports the title as missing.', pdf: true, original: { body: LETTERHEAD('England'), rels: [['rId8', 'header', 'header1.xml']], parts: { 'header1.xml': part('hdr', 'Header') } }, modified: { body: LETTERHEAD('Scotland'), rels: [['rId8', 'header', 'header1.xml']], parts: { 'header1.xml': part('hdr', 'Header') } } },
  { name: 'PDF: tick marks', what: 'Ticks from the Wingdings font, which the file stores as the letter "ü". The PDF shows them; the check looks for the letter and reports it missing.', pdf: true, original: { body: CLAUSE + p(r('ü', '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>') + r(' Fees agreed')) + p(LAW) + END }, modified: { body: CLAUSE + p(r('ü', '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>') + r(' Fees agreed')) + p(r('This Agreement is governed by the law of Scotland.')) + END } },
  { name: 'clause with a footnote moved', what: 'A moved clause stands in the redline twice, at its old and its new place. Both point to one and the same footnote. In 2 of 133 real redlines the PDF then lacked the footnote at one of the two places.', also: (f) => { const n = [...text(f, 'word/document.xml').matchAll(/<w:footnoteReference[^>]*w:id="(\d+)"/g)].map((m) => m[1]); return new Set(n).size < n.length ? 'the old and the new place share one footnote' : ''; }, original: { body: p(r('Neither party may assign this Agreement without the written consent of the other party, which may not be unreasonably withheld.') + ref(1)) + CLAUSE + p(FEE) + p(LAW) + p(r('Notices must be given in writing and delivered by hand or by courier.')) + END, rels: [NOTES], parts: { 'footnotes.xml': footnotes('Payment terms were agreed on 1 May.') } }, modified: { body: CLAUSE + p(FEE) + p(LAW) + p(r('Notices must be given in writing and delivered by hand or by courier.')) + p(r('Neither party may assign this Agreement without the written consent of the other party, which may not be unreasonably withheld.') + ref(1)) + END, rels: [NOTES], parts: { 'footnotes.xml': footnotes('Payment terms were agreed on 1 May.') } } },
  { name: 'PDF: words in the dividing line of endnotes that do not exist', what: 'The line above endnotes is stored with a word in it, but the contract has no endnotes, so nothing is ever printed. The PDF is complete; the page says that text is missing and does not offer the changed pages.', pdf: true, original: { body: CLAUSE + p(LAW) + END, rels: [['rIdE', 'endnotes', 'endnotes.xml']], parts: { 'endnotes.xml': ENDNOTES } }, modified: { body: CLAUSE + p(r('This Agreement is governed by the law of Scotland.')) + END, rels: [['rIdE', 'endnotes', 'endnotes.xml']], parts: { 'endnotes.xml': ENDNOTES } } },
  {
    name: 'the same word stored in two pieces', what: 'Nothing changed. Word cuts text into pieces as people edit; here "the" is one piece in the original and "th" + "e" in the new file.',
    original: { body: p(r('The Customer shall pay the Supplier within thirty days.')) + CLAUSE + END }, modified: { body: p(r('The Customer shall pay th') + r('e Supplier within thir') + r('ty days.')) + CLAUSE + END },
    also: (f) => { const n = (text(f, 'word/document.xml').match(/<w:del [^>]*>/g) ?? []).length; return n ? `${n} words are struck out and typed again though nothing changed` : ''; },
  },
  {
    name: 'figure that Word stores in two pieces', what: 'The year is stored as "202" and "5". Only its last digit is marked, which is easy to misread; a figure should be marked whole.',
    original: { body: p(`${r('This Agreement ends on 31 March 202')}${r('5', '<w:b/>')}${r(' unless renewed.')}`) + CLAUSE + END }, modified: { body: p(`${r('This Agreement ends on 31 March 202')}${r('6', '<w:b/>')}${r(' unless renewed.')}`) + CLAUSE + END },
    also: (f) => (/<w:t[ >][^<]*202<\/w:t>/.test(text(f, 'word/document.xml').replace(/<w:ins [\s\S]*?<\/w:ins>/g, '')) ? 'the redline marks "5" and "6", not "2025" and "2026"' : ''),
  },
  {
    name: 'the same comparison twice', what: 'Two links to one address, so the engine has a choice of internal number. It chooses differently from one run to the next.',
    original: { body: p(`<w:hyperlink r:id="rId7">${r('Guidance')}</w:hyperlink>${r(' applies to the old form.')}`) + CLAUSE + END, rels: [link('rId7', 'https://example.org/a')] }, modified: { body: p(`<w:hyperlink r:id="rId3">${r('Notes')}</w:hyperlink>${r(' and ')}<w:hyperlink r:id="rId4">${r('advice')}</w:hyperlink>${r(' and ')}<w:hyperlink r:id="rId5">${r('help')}</w:hyperlink>`) + CLAUSE + END, rels: [link('rId3', 'https://example.org/a'), link('rId4', 'https://example.org/a'), link('rId5', 'https://example.org/a')] },
    also: async (f, again) => { const seen = new Set([text(f, 'word/document.xml')]); for (let i = 0; i < 24; i++) seen.add(text(await unzip(await again()), 'word/document.xml')); return seen.size > 1 ? `${seen.size} different redlines from 25 runs on the same two files` : ''; },
  },
];

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '26 December 2026 at 12:00 (UTC+00:00)' };
await Promise.all([initialize(), initDocxWasm({ module_or_path: readFileSync(process.env.RUST_WASM ?? 'src/producer/docx-wasm/docx_compare_wasm_bg.wasm') })]);
for (const c of CASES.filter((x) => x.name.includes(process.argv[2] ?? ''))) {
  const [original, modified] = [await docx(c.original), await docx(c.modified)];
  console.log(`\n${c.name}\n  (${c.what})`);
  for (const [engine, run] of [['Rust', async () => compare_docx(original, modified, JSON.stringify({ date: '2026-12-26T12:00:00Z' }))], ['docxodus', () => produceTrackedChanges(original, modified)]] as const) {
    let said: string;
    try {
      const output = await run();
      const files = await unzip(output);
      const wrong: string[] = [];
      const report = await checkTrackedChanges({ original, modified, output });
      let failed = report.checks.filter((k) => !k.passed);
      let ofPdf = '';
      if (!failed.length) { const made = await makeStaticRedline(output, original, { ...COVER }); failed = (await checkStaticRedline({ original, modified, output: made.docx, ...COVER })).checks.filter((k) => !k.passed); if (c.pdf) ofPdf = await pdfOf(made.docx); }
      if (failed.length) wrong.push(`CHECKER REFUSES IT: ${failed[0]!.failure?.message?.slice(0, 170)}`);
      const more = await c.also?.(files, run); if (more) wrong.push(`${failed.length ? '' : 'CHECKER PASSES IT, BUT '}${more}`);
      if (ofPdf) wrong.push(ofPdf);
      said = wrong.join('; ') || (c.pdf && !CONVERTER ? 'Word files fine (no converter given, so no PDF was made)' : 'fine');
    } catch (error) { said = `ENGINE STOPS: ${String(error).slice(0, 160)}`; }
    console.log(`  ${engine.padEnd(9)}${said}`);
  }
}
