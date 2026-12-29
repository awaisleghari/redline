/**
 * Unit tests for the native Rust DOCX->HTML viewer renderer exported from
 * `crates/redline-docx-core` as `render_docx_to_html(docx)`.
 *
 * Covers the PaginationEngine + `redline-view.ts` HTML/CSS contract, Word
 * features, strict escaping, and the "never drop words silently" guarantee.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { DOMParser } from '@xmldom/xmldom';
import { beforeAll, describe, expect, it } from 'vitest';
import { zip } from '../../src/common/zip';
import initWasm, * as docxWasm from '../../src/producer/docx-wasm/docx_compare_wasm.js';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { buildPair, PAIR_SPECS } from '../fixtures/pairs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';

const enc = new TextEncoder();

// 1x1 transparent PNG
const PNG_1X1 = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=',
    'base64',
  ),
);

function renderHtml(docx: Uint8Array): string {
  const fn = (docxWasm as unknown as { render_docx_to_html?: (b: Uint8Array) => string }).render_docx_to_html;
  if (typeof fn !== 'function') {
    throw new Error('render_docx_to_html is not exported from docx_compare_wasm');
  }
  return fn(docx);
}

interface BuildOpts {
  styles?: string;
  numbering?: string;
  settings?: string;
  theme?: string;
  headers?: Record<string, string>;
  footers?: Record<string, string>;
  footnotes?: string;
  endnotes?: string;
  media?: Record<string, Uint8Array>;
  extraRels?: string;
  extraOverrides?: string;
  extraDefaults?: string;
}

async function buildDocx(bodyXml: string, opts: BuildOpts = {}): Promise<Uint8Array> {
  const rels: string[] = [];
  const overrides: string[] = [
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
  ];
  const entries = new Map<string, Uint8Array>();

  if (opts.styles) {
    entries.set('word/styles.xml', enc.encode(opts.styles));
    rels.push(`<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`);
    overrides.push('<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>');
  }
  if (opts.numbering) {
    entries.set('word/numbering.xml', enc.encode(opts.numbering));
    rels.push(`<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`);
    overrides.push('<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>');
  }
  if (opts.settings) {
    entries.set('word/settings.xml', enc.encode(opts.settings));
    rels.push(`<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`);
    overrides.push('<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>');
  }
  if (opts.theme) {
    entries.set('word/theme/theme1.xml', enc.encode(opts.theme));
    rels.push(`<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`);
    overrides.push('<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>');
  }
  for (const [id, xml] of Object.entries(opts.headers ?? {})) {
    const file = `${id}.xml`;
    entries.set(`word/${file}`, enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W}" xmlns:r="${R}">${xml}</w:hdr>`));
    rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="${file}"/>`);
    overrides.push(`<Override PartName="/word/${file}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`);
  }
  for (const [id, xml] of Object.entries(opts.footers ?? {})) {
    const file = `${id}.xml`;
    entries.set(`word/${file}`, enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W}" xmlns:r="${R}">${xml}</w:ftr>`));
    rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="${file}"/>`);
    overrides.push(`<Override PartName="/word/${file}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`);
  }
  if (opts.footnotes) {
    entries.set('word/footnotes.xml', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W}" xmlns:r="${R}">${opts.footnotes}</w:footnotes>`));
    rels.push(`<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>`);
    overrides.push('<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>');
  }
  if (opts.endnotes) {
    entries.set('word/endnotes.xml', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:endnotes xmlns:w="${W}" xmlns:r="${R}">${opts.endnotes}</w:endnotes>`));
    rels.push(`<Relationship Id="rIdEn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>`);
    overrides.push('<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>');
  }
  for (const [name, bytes] of Object.entries(opts.media ?? {})) {
    entries.set(`word/media/${name}`, bytes);
  }
  if (opts.extraRels) rels.push(opts.extraRels);
  if (opts.extraOverrides) overrides.push(opts.extraOverrides);

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:m="${M}" xmlns:mc="${MC}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:wpg="${WPG}" xmlns:wps="${WPS}"><w:body>${bodyXml}</w:body></w:document>`;
  entries.set('word/document.xml', enc.encode(docXml));
  entries.set(
    '[Content_Types].xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${opts.extraDefaults ?? ''}${overrides.join('')}</Types>`),
  );
  entries.set(
    '_rels/.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`),
  );
  entries.set(
    'word/_rels/document.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`),
  );
  return zip(entries);
}

beforeAll(async () => {
  await initWasm({
    module_or_path: readFileSync(join(process.cwd(), 'src/producer/docx-wasm/docx_compare_wasm_bg.wasm')),
  });
});

describe('Rust DOCX->HTML viewer renderer', () => {
  it('emits PaginationEngine skeleton, section geometry, landscape, columns, and break types', async () => {
    const docx = await buildDocx(
      `<w:p><w:r><w:t>Section one portrait</w:t></w:r><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708"/><w:pgNumType w:start="1" w:fmt="decimal"/></w:sectPr></w:pPr></w:p>` +
        `<w:p><w:r><w:t>Section two landscape two cols</w:t></w:r></w:p>` +
        `<w:sectPr><w:type w:val="oddPage"/><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360"/><w:cols w:num="2" w:space="720"/><w:pgNumType w:fmt="lowerRoman"/></w:sectPr>`,
    );
    const html = renderHtml(docx);
    expect(html).toContain('id="pagination-staging"');
    expect(html).toContain('class="page-staging"');
    expect(html).toContain('id="pagination-container"');
    expect(html).toContain('class="page-container"');
    expect(html).toContain('data-section-index="0"');
    expect(html).toContain('data-page-width="595.3"');
    expect(html).toContain('data-page-height="841.9"');
    expect(html).toContain('data-section-mark="true"');
    expect(html).toContain('data-section-index="1"');
    expect(html).toContain('data-section-type="oddPage"');
    expect(html).toContain('data-page-width="792.0"');
    expect(html).toContain('data-page-height="612.0"');
    expect(html).toContain('data-cols="2"');
    expect(html).toContain('data-col-gap="36.0"');
    expect(html).toContain('data-page-num-fmt="lowerRoman"');
  });

  it('emits inherited styles, redline classes, single-class colour rules, hidden text omission, and RTL', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Georgia"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:styleId="RedlineCoverTitle"><w:rPr><w:b/></w:rPr></w:style>
      <w:style w:type="paragraph" w:styleId="RedlineOldNumber"><w:rPr><w:color w:val="FF0000"/><w:strike/></w:rPr></w:style>
      <w:style w:type="paragraph" w:styleId="RedlineParagraphSign"><w:rPr><w:shd w:val="clear" w:fill="FFF2CC"/></w:rPr></w:style>
    </w:styles>`;
    const docx = await buildDocx(
      `<w:p><w:pPr><w:pStyle w:val="RedlineCoverTitle"/></w:pPr><w:r><w:t>Comparison of documents</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr><w:t>Added text</w:t></w:r>` +
        `<w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET_HIDDEN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:rPr><w:rStyle w:val="RedlineOldNumber"/></w:rPr><w:t>1.2 </w:t></w:r>` +
        `<w:r><w:rPr><w:color w:val="FF0000"/><w:strike/></w:rPr><w:t>Deleted clause</w:t></w:r>` +
        `<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"/><w:shd w:val="clear" w:fill="FFF2CC"/></w:rPr><w:t>¶ break added</w:t></w:r></w:p>` +
        `<w:sectPr/>`,
      { styles },
    );
    const html = renderHtml(docx);
    expect(html).toContain('docx-RedlineCoverTitle');
    expect(html).toContain('docx-RedlineOldNumber');
    expect(html).toContain('docx-RedlineParagraphSign');
    expect(html).toContain('dir="rtl"');
    expect(html).toMatch(/#0000FF/i);
    expect(html).toMatch(/underline\s+double/i);
    expect(html).toMatch(/#FF0000/i);
    expect(html).toMatch(/line-through/i);
    expect(html).toMatch(/#FFF2CC/i);
    expect(html).not.toContain('SECRET_HIDDEN');
    // Must emit single-class span rules so buildRedline identifies mark classes.
    expect(html).toMatch(/span\.docx-[A-Za-z0-9_-]+\s*\{[^}]*color:\s*#0000FF/i);
  });

  it('resolves automatic clause numbering with data-list-marker and numId=0 suppression', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:suff w:val="tab"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
        <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%2)"/><w:suff w:val="space"/><w:pPr><w:ind w:left="1080" w:hanging="360"/></w:pPr></w:lvl>
      </w:abstractNum>
      <w:num w:numId="5"><w:abstractNumId w:val="1"/></w:num>
    </w:numbering>`;
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:style w:type="paragraph" w:styleId="Clause"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr></w:style>
    </w:styles>`;
    const docx = await buildDocx(
      `<w:p><w:pPr><w:pStyle w:val="Clause"/></w:pPr><w:r><w:t>First</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="5"/></w:numPr></w:pPr><w:r><w:t>Sub</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Clause"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>Unnumbered</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Clause"/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>` +
        `<w:sectPr/>`,
      { numbering, styles },
    );
    const html = renderHtml(docx);
    expect(html).toContain('data-list-marker="true"');
    expect(html).toMatch(/data-list-marker="true"[^>]*>1\.</);
    expect(html).toMatch(/data-list-marker="true"[^>]*>\(a\)/);
    expect(html).toMatch(/data-list-marker="true"[^>]*>2\.</);
    expect(html).toContain('Unnumbered');
    // Unnumbered paragraph should not carry a marker before it.
    const unnumIdx = html.indexOf('Unnumbered');
    const prevP = html.lastIndexOf('<p', unnumIdx);
    expect(html.slice(prevP, unnumIdx)).not.toContain('data-list-marker');
  });

  it('renders tables with colspan, rowspan, repeated header rows, cantSplit, exact height, and nested tables', async () => {
    const docx = await buildDocx(
      `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>` +
        `<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
        `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/><w:trHeight w:val="600" w:hRule="exact"/></w:trPr>` +
        `<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Header Span</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:p><w:r><w:t>Col 3</w:t></w:r></w:p></w:tc></w:tr>` +
        `<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Merged</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:p><w:r><w:t>R1C2</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>NestedCell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr>` +
        `<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>` +
        `<w:tc><w:p><w:r><w:t>R2C2</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:p><w:r><w:t>R2C3</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    expect(html).toContain('<colgroup>');
    expect(html).toContain('data-docx-header-row="true"');
    expect(html).toContain('data-docx-cant-split="true"');
    expect(html).toContain('data-docx-row-height-rule="exact"');
    expect(html).toContain('colspan="2"');
    expect(html).toContain('rowspan="2"');
    expect(html).toContain('NestedCell');
    expect(html).toContain('height: 30.0pt');
  });

  it('emits first/even/odd headers & footers, page-number fields, footnotes, and endnotes', async () => {
    const docx = await buildDocx(
      `<w:p><w:r><w:t>Body with note</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="3"/></w:r></w:p>` +
        `<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>Page two</w:t></w:r></w:p>` +
        `<w:sectPr><w:titlePg/>` +
        `<w:headerReference w:type="first" r:id="rIdHFirst"/>` +
        `<w:headerReference w:type="even" r:id="rIdHEven"/>` +
        `<w:headerReference w:type="default" r:id="rIdHDef"/>` +
        `<w:footerReference w:type="default" r:id="rIdFDef"/>` +
        `<w:pgSz w:w="12240" w:h="15840"/></w:sectPr>`,
      {
        settings: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W}"><w:evenAndOddHeaders/></w:settings>`,
        headers: {
          rIdHFirst: `<w:p><w:r><w:t>First Header</w:t></w:r></w:p>`,
          rIdHEven: `<w:p><w:r><w:t>Even Header</w:t></w:r></w:p>`,
          rIdHDef: `<w:p><w:r><w:t>Odd Header </w:t></w:r><w:fldSimple w:instr="PAGE \\* ROMAN"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`,
        },
        footers: {
          rIdFDef: `<w:p><w:r><w:t>Footer </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
        },
        footnotes: `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
          `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Footnote body text</w:t></w:r></w:p></w:footnote>`,
        endnotes: `<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>` +
          `<w:endnote w:id="3"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t> Endnote body text</w:t></w:r></w:p></w:endnote>`,
      },
    );
    const html = renderHtml(docx);
    expect(html).toContain('id="pagination-hf-registry"');
    expect(html).toContain('data-hf-type="header-first"');
    expect(html).toContain('data-hf-type="header-even"');
    expect(html).toContain('data-hf-type="header-default"');
    expect(html).toContain('data-hf-type="footer-default"');
    expect(html).toContain('data-field="PAGE"');
    expect(html).toContain('data-field-format="ROMAN"');
    expect(html).toContain('data-field="NUMPAGES"');
    expect(html).toContain('id="pagination-footnote-registry"');
    expect(html).toContain('data-footnote-separator="normal"');
    expect(html).toContain('data-footnote-separator="continuation"');
    expect(html).toContain('data-footnote-id="2"');
    expect(html).toContain('Footnote body text');
    expect(html).toContain('class="endnotes"');
    expect(html).toContain('Endnote body text');
    expect(html).toContain('data-page-break="true"');
  });

  it('embeds pictures as data URLs, renders text boxes once without duplication, keeps math/sdt/links/unknown words, and escapes HTML', async () => {
    const docx = await buildDocx(
      `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Logo" descr="&quot;&gt;&lt;img src=x onerror=alert(1)&gt;"/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>` +
        `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>BoxWordOnce</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:r><w:t>BoxWordOnce</w:t></w:r></mc:Fallback></mc:AlternateContent></w:r></w:p>` +
        `<w:p><w:sdt><w:sdtContent><w:hyperlink r:id="rIdExt"><w:r><w:t>ClickLink</w:t></w:r></w:hyperlink></w:sdtContent></w:sdt>` +
        `<w:customUnknown><w:r><w:t> UnknownText</w:t></w:r></w:customUnknown>` +
        `<m:oMath><m:r><m:t>E=mc2</m:t></m:r></m:oMath></w:p>` +
        `<w:p><w:r><w:t>&lt;script&gt;alert("xss")&lt;/script&gt; &amp; safe</w:t></w:r></w:p><w:sectPr/>`,
      {
        media: { 'logo.png': PNG_1X1 },
        extraRels:
          `<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>` +
          `<Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>`,
      },
    );
    const html = renderHtml(docx);
    expect(html).toContain('data:image/png;base64,');
    expect(html).toContain('data-docx-textbox="true"');
    // Textbox <div> must be hoisted outside <p> so HTML5 parsers don't auto-close <p>.
    expect(html).not.toMatch(/<p[^>]*>(?:(?!<\/p>).)*<div data-docx-textbox="true"/s);
    expect(html.split('BoxWordOnce').length - 1).toBe(1);
    expect(html).toContain('ClickLink');
    expect(html).not.toContain('href="https://example.com"');
    expect(html).toContain('UnknownText');
    expect(html).toContain('data-docx-math="true"');
    expect(html).toContain('E=mc2');
    // Strict escaping: no raw script tag or unescaped onerror attribute!
    expect(html).not.toContain('<script>');
    expect(html).not.toContain('<img src=x');
    expect(html).toContain('alt="&quot;&gt;&lt;img src=x onerror=alert(1)&gt;"');
    expect(html).toContain('&lt;script&gt;alert("xss")&lt;/script&gt; &amp; safe');
    // Verify well-formed enough to parse cleanly with DOMParser as text/html
    const parsed = new DOMParser().parseFromString(html, 'text/html');
    expect(parsed).toBeDefined();
  });

  it('continues list numbering across table cells, supports pct table width, and preserves spacer paragraphs', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="2">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="9"><w:abstractNumId w:val="2"/></w:num>
    </w:numbering>`;
    const docx = await buildDocx(
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr><w:r><w:t>Before table</w:t></w:r></w:p>` +
        `<w:p/>` +
        `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>` +
        `<w:tr><w:tc><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr><w:r><w:t>Inside table</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr><w:r><w:t>After table</w:t></w:r></w:p>` +
        `<w:sectPr/>`,
      { numbering },
    );
    const html = renderHtml(docx);
    expect(html).toMatch(/data-list-marker="true"[^>]*>1\.</);
    expect(html).toMatch(/data-list-marker="true"[^>]*>2\.</);
    expect(html).toMatch(/data-list-marker="true"[^>]*>3\.</);
    // Empty spacer paragraph preserves line height with nbsp.
    expect(html).toMatch(/<span class="docx-r\d+">(?:\u00A0|&#xA0;)<\/span><\/p>/);
    // 5000/5000 pct of default 468pt content width.
    expect(html).toContain('width: 468.0pt');
  });

  it('preserves non-empty vMerge continue cell text and respects gridBefore/gridAfter', async () => {
    const docx = await buildDocx(
      `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
        `<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>TopSpan</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>R1Rest</w:t></w:r></w:p></w:tc></w:tr>` +
        `<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>RowAddedNote</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>R2Rest</w:t></w:r></w:p></w:tc></w:tr>` +
        `<w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/></w:trPr>` +
        `<w:tc><w:p><w:r><w:t>IndentedCell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    expect(html).toContain('TopSpan');
    expect(html).toContain('RowAddedNote');
    expect(html).toContain('IndentedCell');
    expect(html).toContain('<td colspan="1"></td>');
  });

  it('wraps empty spacer paragraphs in paragraph-mark run styling without breaking marked stretches', async () => {
    const docx = await buildDocx(
      `<w:p><w:pPr><w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr></w:pPr></w:p><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    expect(html).toMatch(/span\.docx-[A-Za-z0-9_-]+\s*\{[^}]*color:\s*#0000FF[^}]*underline\s+double/i);
    expect(html).toMatch(/<p[^>]*><span class="docx-r[0-9]+">\u00A0<\/span><\/p>/);
  });

  it('emits data-docx-row-height-rule="atLeast" and CSS height for atLeast trHeight', async () => {
    const docx = await buildDocx(
      `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>` +
        `<w:tr><w:trPr><w:trHeight w:val="720" w:hRule="atLeast"/></w:trPr>` +
        `<w:tc><w:p><w:r><w:t>TallMinRow</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    expect(html).toContain('data-docx-row-height-rule="atLeast"');
    expect(html).toContain('style="height: 36.0pt;"');
  });

  it('suppresses fully-vanished numbered paragraphs without advancing numbering', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="5"><w:abstractNumId w:val="1"/></w:num>
    </w:numbering>`;
    const docx = await buildDocx(
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>HiddenItem</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr><w:r><w:t>FirstVisible</w:t></w:r></w:p>` +
        `<w:sectPr/>`,
      { numbering },
    );
    const html = renderHtml(docx);
    expect(html).not.toContain('HiddenItem');
    expect(html).toContain('FirstVisible');
    expect(html).toMatch(/data-list-marker="true"[^>]*>1\.</);
    expect(html).not.toMatch(/data-list-marker="true"[^>]*>2\.</);
  });

  it('emits unique data-source-anchor-id attributes on body paragraphs for PaginationEngine fragment tracking', async () => {
    const docx = await buildDocx(
      `<w:p><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    const ids = [...html.matchAll(/data-source-anchor-id="([^"]+)"/g)].map((m) => m[1]);
    expect(ids.length).toBeGreaterThanOrEqual(2);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it('renders a real static redline with cover page and change markers intact', async () => {
    const pair = await buildPair(PAIR_SPECS.find((p) => p.id === 'table-cell-change')!);
    const tracked = docxWasm.compare_docx(pair.original, pair.modified, JSON.stringify({ date: '2026-12-28T08:00:00Z' }));
    const sr = await makeStaticRedline(tracked, pair.original, {
      originalName: 'original.docx',
      modifiedName: 'modified.docx',
      comparedAt: '28 Dec 2026',
    });
    const html = renderHtml(sr.docx);
    expect(html).toContain('docx-RedlineCoverTitle');
    expect(html).toContain('Comparison of documents');
    expect(html).toContain('1,500');
    expect(html).toContain('2,500');
  });
});
