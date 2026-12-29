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

  it('Item 1: emits uncovered vMerge continuation cells (empty or mismatched gridSpan) without shifting columns', async () => {
    const docx = await buildDocx(
      `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
        `<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>R0C0</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:p><w:r><w:t>R0C1</w:t></w:r></w:p></w:tc></w:tr>` +
        `<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>BreakText</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:p><w:r><w:t>R1C1</w:t></w:r></w:p></w:tc></w:tr>` +
        `<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>` +
        `<w:tc><w:p><w:r><w:t>Row2Col1</w:t></w:r></w:p></w:tc></w:tr>` +
        `<w:tr><w:tc><w:tcPr><w:vMerge/><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>DiffSpan</w:t></w:r></w:p></w:tc></w:tr>` +
        `</w:tbl><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    const rows = [...html.matchAll(/<tr[^>]*>([\s\S]*?)<\/tr>/g)].map((m) => m[1]!);
    expect(rows).toHaveLength(4);
    expect(rows[0]).not.toContain('rowspan="2"');
    expect(rows[1]).toContain('BreakText');
    const r2Cells = [...rows[2]!.matchAll(/<td[^>]*>[\s\S]*?<\/td>/g)];
    expect(r2Cells).toHaveLength(2);
    expect(r2Cells[1]![0]).toContain('Row2Col1');
    expect(rows[3]).toContain('colspan="2"');
    expect(rows[3]).toContain('DiffSpan');
  });

  it('Item 2: resolves numStyleLink / styleLink numbering definitions', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:style w:type="numbering" w:styleId="ClauseList"><w:name w:val="ClauseList"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
    </w:styles>`;
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="10"><w:styleLink w:val="ClauseList"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>
      <w:abstractNum w:abstractNumId="20"><w:numStyleLink w:val="ClauseList"/></w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>
      <w:num w:numId="2"><w:abstractNumId w:val="20"/></w:num>
    </w:numbering>`;
    const docx = await buildDocx(
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>` +
        `<w:sectPr/>`,
      { styles, numbering },
    );
    const html = renderHtml(docx);
    expect(html).toMatch(/data-list-marker="true"[^>]*>1\.</);
    expect(html).toMatch(/data-list-marker="true"[^>]*>2\.</);
  });

  it('Item 3: keeps both results of interleaved fields while suppressing inner instruction in nested fields', async () => {
    const docx = await buildDocx(
      `<w:p>` +
        `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF a </w:instrText></w:r>` +
        `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF b </w:instrText></w:r>` +
        `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:color w:val="FF0000"/><w:strike/></w:rPr><w:t>6</w:t></w:r>` +
        `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr><w:t>6</w:t></w:r>` +
        `<w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>` +
        `</w:p>` +
        `<w:p>` +
        `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>` +
        `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>` +
        `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>INNER99</w:t></w:r>` +
        `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
        `<w:r><w:instrText xml:space="preserve"> = 1 "Yes" "No" </w:instrText></w:r>` +
        `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Yes</w:t></w:r>` +
        `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
        `</w:p><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    const body = html.slice(html.indexOf('<div id="pagination-staging"'));
    const p1 = body.match(/<p[^>]*>[\s\S]*?<\/p>/)![0];
    expect((p1.match(/>6</g) ?? []).length).toBe(2);
    expect(body).not.toContain('INNER99');
    expect(body).toContain('>Yes<');
  });

  it('Item 4: maps Wingdings/Symbol w:sym codes >= F000 to Unicode and emits placeholder for unmapped', async () => {
    const docx = await buildDocx(
      `<w:p>` +
        `<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>` +
        `<w:r><w:sym w:font="Wingdings" w:char="F0A8"/></w:r>` +
        `<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>` +
        `<w:r><w:sym w:font="Wingdings" w:char="F0FB"/></w:r>` +
        `<w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>` +
        `<w:r><w:sym w:font="Wingdings" w:char="F099"/></w:r>` +
        `</w:p><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    expect(html).toContain('data-docx-symbol="true"');
    expect(html).toContain('☑');
    expect(html).toContain('☐');
    expect(html).toContain('✓');
    expect(html).toContain('✗');
    expect(html).toContain('→');
    expect(html).toContain('□');
  });

  it('Item 5: emits footnote-number and endnote-number spans inside first paragraph (even without ref element)', async () => {
    const docx = await buildDocx(
      `<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p><w:sectPr/>`,
      {
        footnotes:
          `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
          `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> First note</w:t></w:r></w:p></w:footnote>` +
          `<w:footnote w:id="2"><w:p><w:r><w:t>Second note without ref</w:t></w:r></w:p></w:footnote>`,
        endnotes:
          `<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>` +
          `<w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t> First endnote</w:t></w:r></w:p></w:endnote>`,
      },
    );
    const html = renderHtml(docx);
    expect(html).toMatch(/class="footnote-content"><p[^>]*><span class="footnote-number(?:\s+[^"]*)?"[^>]*>[\s\S]*?>1<[\s\S]*?First note/);
    expect(html).toMatch(/class="footnote-content"><p[^>]*><span class="footnote-number(?:\s+[^"]*)?"[^>]*>[\s\S]*?>2<[\s\S]*?Second note without ref/);
    expect(html).toMatch(/class="endnote-number(?:\s+[^"]*)?"[^>]*data-endnote-number="true"[^>]*>[\s\S]*?>i<[\s\S]*?First endnote/);
  });

  it('Item 6: emits data-field spans for PAGE, NUMPAGES, and SECTIONPAGES without separate fldChar', async () => {
    const docx = await buildDocx(
      `<w:p>` +
        `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>` +
        `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>` +
        `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SECTIONPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>` +
        `</w:p><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    expect(html).toContain('data-field="PAGE"');
    expect(html).toContain('data-field="NUMPAGES"');
    expect(html).toContain('data-field="SECTIONPAGES"');
  });

  it('Item 7: treats notes as separators by w:type only, not by id 0 or -1', async () => {
    const docx = await buildDocx(
      `<w:p><w:r><w:t>Ref</w:t></w:r><w:r><w:footnoteReference w:id="0"/></w:r></w:p><w:sectPr/>`,
      {
        footnotes:
          `<w:footnote w:type="separator" w:id="99"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
          `<w:footnote w:id="0"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> ZeroIdRealFootnote</w:t></w:r></w:p></w:footnote>`,
      },
    );
    const html = renderHtml(docx);
    expect(html).toContain('ZeroIdRealFootnote');
  });

  it('Item 8: applies list-level indent after style for direct numbering, and lets child/same style override for style-based numbering', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="StyledListBase"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="StyledListChild"><w:basedOn w:val="StyledListBase"/><w:pPr><w:ind w:left="1080" w:hanging="240"/></w:pPr></w:style>
    </w:styles>`;
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
    </w:numbering>`;
    const docx = await buildDocx(
      `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>DirectLvlWins</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="1800"/></w:pPr><w:r><w:t>DirectParaWins</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="StyledListChild"/></w:pPr><w:r><w:t>ChildStyleWins</w:t></w:r></w:p>` +
        `<w:sectPr/>`,
      { styles, numbering },
    );
    const html = renderHtml(docx);
    const classCss = (text: string): string => {
      const m = html.match(new RegExp(`<p[^>]*class="[^"]*\\b(docx-p\\d+)\\b[^"]*"[^>]*>(?:(?!<\\/p>)[\\s\\S])*?${text}`));
      expect(m, `missing paragraph for ${text}`).toBeTruthy();
      const cls = m![1]!;
      const rule = html.match(new RegExp(`p\\.${cls}\\s*\\{([^}]*)\\}`));
      return rule ? rule[1]! : '';
    };
    const directLvl = classCss('DirectLvlWins');
    expect(directLvl).toContain('margin-left: 72.0pt');
    expect(directLvl).toContain('text-indent: -18.0pt');
    const directPara = classCss('DirectParaWins');
    expect(directPara).toContain('margin-left: 90.0pt');
    const childStyle = classCss('ChildStyleWins');
    expect(childStyle).toContain('margin-left: 54.0pt');
    expect(childStyle).toContain('text-indent: -12.0pt');
  });

  it('Item 9: computes real tab stop widths, honors clear, supports dot leaders, and sizes hanging marker tabs', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:style w:type="paragraph" w:styleId="TocEntry"><w:pPr><w:tabs><w:tab w:val="left" w:pos="2880"/><w:tab w:val="right" w:leader="dot" w:pos="8640"/></w:tabs></w:pPr></w:style>
    </w:styles>`;
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="1440" w:hanging="720"/></w:pPr></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
    </w:numbering>`;
    const settings = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W}"><w:defaultTabStop w:val="1440"/></w:settings>`;
    const docx = await buildDocx(
      `<w:p><w:pPr><w:pStyle w:val="TocEntry"/></w:pPr><w:r><w:t>Section A</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>Mid</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>12</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="TocEntry"/><w:tabs><w:tab w:val="clear" w:pos="2880"/></w:tabs></w:pPr><w:r><w:t>Cleared</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>45</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4320"/></w:tabs></w:pPr><w:r><w:t>A</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>Center</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:tabs><w:tab w:val="decimal" w:pos="4320"/></w:tabs></w:pPr><w:r><w:t>Price</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>123.45</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>ListItem</w:t></w:r></w:p>` +
        `<w:sectPr/>`,
      { styles, numbering, settings },
    );
    const html = renderHtml(docx);
    expect(html).toContain('data-docx-tab="right"');
    expect(html).toContain('data-docx-tab-leader="dot"');
    expect(html).toContain('border-bottom: 1px dotted currentColor');
    expect(html).toContain('display: inline-flex');
    // Cleared left stop should jump directly to the right dot-leader stop (not stop at 2880 twips).
    const clearedP = html.match(/<p[^>]*>[\s\S]*?Cleared[\s\S]*?<\/p>/)![0];
    expect(clearedP).toContain('data-docx-tab="right"');
    expect(clearedP).toContain('data-docx-tab-leader="dot"');
    expect(html).toContain('data-docx-tab="center"');
    expect(html).toContain('data-docx-tab="decimal"');
    // None of the computed inline tabs or marker tabs should remain hardcoded 0.500 / 0.250 here.
    expect(html).not.toContain('data-docx-tab-width="0.500"');
    expect(html).not.toContain('data-docx-tab-width="0.250"');
  });

  it('Item 10: treats lineRule="atLeast" as minimum line height instead of exact', async () => {
    const docx = await buildDocx(
      `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="atLeast"/></w:pPr><w:r><w:rPr><w:sz w:val="48"/></w:rPr><w:t>BigAtLeast</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:spacing w:line="720" w:lineRule="atLeast"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>TallAtLeast</w:t></w:r></w:p>` +
        `<w:sectPr/>`,
    );
    const html = renderHtml(docx);
    const classCss = (text: string): string => {
      const m = html.match(new RegExp(`<p[^>]*class="[^"]*\\b(docx-p\\d+)\\b[^"]*"[^>]*>(?:(?!<\\/p>)[\\s\\S])*?${text}`));
      const rule = html.match(new RegExp(`p\\.${m![1]!}\\s*\\{([^}]*)\\}`));
      return rule ? rule[1]! : '';
    };
    const bigCss = classCss('BigAtLeast');
    expect(bigCss).toContain('--docx-min-line-height: 12.0pt');
    expect(bigCss).not.toMatch(/;\s*line-height:\s*12\.0pt/);
    const tallCss = classCss('TallAtLeast');
    expect(tallCss).toContain('--docx-min-line-height: 36.0pt');
    expect(tallCss).toContain('line-height: 36.0pt');
  });

  it('Item 11: emits empty header-first/footer-first for titlePg and header-even/footer-even for evenAndOddHeaders when absent', async () => {
    const settings = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W}"><w:evenAndOddHeaders/></w:settings>`;
    const docx = await buildDocx(
      `<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:titlePg/><w:headerReference w:type="default" r:id="rH1"/><w:footerReference w:type="default" r:id="rF1"/></w:sectPr>`,
      {
        settings,
        headers: { rH1: `<w:p><w:r><w:t>DefHdr</w:t></w:r></w:p>` },
        footers: { rF1: `<w:p><w:r><w:t>DefFtr</w:t></w:r></w:p>` },
      },
    );
    const html = renderHtml(docx);
    expect(html).toContain('<div data-section="0" data-hf-type="header-first"></div>');
    expect(html).toContain('<div data-section="0" data-hf-type="footer-first"></div>');
    expect(html).toContain('<div data-section="0" data-hf-type="header-even"></div>');
    expect(html).toContain('<div data-section="0" data-hf-type="footer-even"></div>');
  });

  it('Item 12: uses w:cs font only for RTL runs and gives theme fonts priority over plain rFonts names', async () => {
    const theme = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="${A}"><a:themeElements><a:fontScheme name="T"><a:majorFont><a:latin typeface="Georgia"/><a:cs typeface="Amiri"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:cs typeface="Tahoma"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`;
    const docx = await buildDocx(
      `<w:p>` +
        `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:cs="Courier New"/></w:rPr><w:t>LatinRun</w:t></w:r>` +
        `<w:r><w:rPr><w:rFonts w:cs="Arabic Typesetting"/></w:rPr><w:t>CsOnlyLtr</w:t></w:r>` +
        `<w:r><w:rPr><w:rtl/><w:rFonts w:ascii="Arial" w:cs="Amiri"/></w:rPr><w:t>RtlRun</w:t></w:r>` +
        `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:asciiTheme="majorHAnsi"/></w:rPr><w:t>ThemeWins</w:t></w:r>` +
        `</w:p><w:sectPr/>`,
      { theme },
    );
    const html = renderHtml(docx);
    const spanCss = (text: string): string => {
      const m = html.match(new RegExp(`<span[^>]*class="[^"]*\\b(docx-r\\d+)\\b[^"]*"[^>]*>${text}</span>`));
      expect(m, `missing span for ${text}`).toBeTruthy();
      const rule = html.match(new RegExp(`span\\.${m![1]!}\\s*\\{([^}]*)\\}`));
      return rule ? rule[1]! : '';
    };
    expect(spanCss('LatinRun')).toContain("font-family: 'Arial'");
    expect(spanCss('CsOnlyLtr')).not.toContain('Arabic Typesetting');
    expect(spanCss('RtlRun')).toContain("font-family: 'Amiri'");
    expect(spanCss('ThemeWins')).toContain("font-family: 'Georgia'");
  });

  it('Item 13: applies w:tblInd from table properties or table style', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:style w:type="table" w:styleId="IndentedTable"><w:tblPr><w:tblInd w:w="720" w:type="dxa"/></w:tblPr></w:style>
    </w:styles>`;
    const docx = await buildDocx(
      `<w:tbl><w:tblPr><w:tblStyle w:val="IndentedTable"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>StyleInd</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
        `<w:tbl><w:tblPr><w:tblInd w:w="480" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>DirectInd</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
        `<w:sectPr/>`,
      { styles },
    );
    const html = renderHtml(docx);
    const tblCss = (text: string): string => {
      const m = html.match(new RegExp(`<table[^>]*class="[^"]*\\b(docx-t\\d+)\\b[^"]*"[^>]*>(?:(?!<\\/table>)[\\s\\S])*?${text}`));
      const rule = html.match(new RegExp(`table\\.${m![1]!}\\s*\\{([^}]*)\\}`));
      return rule ? rule[1]! : '';
    };
    expect(tblCss('StyleInd')).toContain('margin-left: 36.0pt');
    expect(tblCss('DirectInd')).toContain('margin-left: 24.0pt');
  });

  it('Item 14: applies table style paragraph spacing after docDefaults and before paragraph style', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="200"/></w:pPr></w:pPrDefault></w:docDefaults>
      <w:style w:type="table" w:styleId="TightTbl"><w:pPr><w:spacing w:after="40"/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="WideP"><w:pPr><w:spacing w:after="360"/></w:pPr></w:style>
    </w:styles>`;
    const docx = await buildDocx(
      `<w:tbl><w:tblPr><w:tblStyle w:val="TightTbl"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>` +
        `<w:tr><w:tc><w:p><w:r><w:t>UsesTblSpacing</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="WideP"/></w:pPr><w:r><w:t>PStyleWins</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/>`,
      { styles },
    );
    const html = renderHtml(docx);
    const classCss = (text: string): string => {
      const m = html.match(new RegExp(`<p[^>]*class="[^"]*\\b(docx-p\\d+)\\b[^"]*"[^>]*>(?:(?!<\\/p>)[\\s\\S])*?${text}`));
      const rule = html.match(new RegExp(`p\\.${m![1]!}\\s*\\{([^}]*)\\}`));
      return rule ? rule[1]! : '';
    };
    expect(classCss('UsesTblSpacing')).toContain('margin-bottom: 2.0pt');
    expect(classCss('PStyleWins')).toContain('margin-bottom: 18.0pt');
  });

  it('Item 15: supports w:contextualSpacing between adjacent paragraphs of the same style', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:style w:type="paragraph" w:styleId="CtxItem"><w:pPr><w:spacing w:before="120" w:after="240"/><w:contextualSpacing/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="Other"><w:pPr><w:spacing w:before="120" w:after="240"/></w:pPr></w:style>
    </w:styles>`;
    const docx = await buildDocx(
      `<w:p><w:pPr><w:pStyle w:val="CtxItem"/></w:pPr><w:r><w:t>CtxOne</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="CtxItem"/></w:pPr><w:r><w:t>CtxTwo</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Other"/></w:pPr><w:r><w:t>OtherPara</w:t></w:r></w:p>` +
        `<w:sectPr/>`,
      { styles },
    );
    const html = renderHtml(docx);
    const classCss = (text: string): string => {
      const m = html.match(new RegExp(`<p[^>]*class="[^"]*\\b(docx-p\\d+)\\b[^"]*"[^>]*>(?:(?!<\\/p>)[\\s\\S])*?${text}`));
      const rule = html.match(new RegExp(`p\\.${m![1]!}\\s*\\{([^}]*)\\}`));
      return rule ? rule[1]! : '';
    };
    expect(classCss('CtxOne')).toContain('margin-top: 6.0pt');
    expect(classCss('CtxOne')).toContain('margin-bottom: 0.0pt');
    expect(classCss('CtxTwo')).toContain('margin-top: 0.0pt');
    expect(classCss('CtxTwo')).toContain('margin-bottom: 12.0pt');
    expect(classCss('OtherPara')).toContain('margin-top: 6.0pt');
  });

  it('Item 16: emits data-column-break-before and break-before: column for w:br type="column"', async () => {
    const docx = await buildDocx(
      `<w:p><w:r><w:t>ColOne</w:t></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:t>ColTwo</w:t></w:r></w:p><w:sectPr><w:cols w:num="2"/></w:sectPr>`,
    );
    const html = renderHtml(docx);
    expect(html).toContain('data-column-break-before="true"');
    expect(html).toContain('break-before: column');
    expect(html).not.toMatch(/ColOne[\s\S]*?<br \/>[\s\S]*?ColTwo/);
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

  it('renders OMML fractions as stacked spans without a literal slash text node', async () => {
    const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
    const body =
      `<w:p xmlns:m="${M}"><m:oMath>` +
      `<m:r><m:t>B=</m:t></m:r>` +
      `<m:f><m:num><m:sSub><m:e><m:r><m:t>C</m:t></m:r></m:e><m:sub><m:r><m:t>low</m:t></m:r></m:sub></m:sSub></m:num>` +
      `<m:den><m:r><m:t>C</m:t></m:r></m:den></m:f>` +
      `</m:oMath></w:p><w:sectPr/>`;
    const docx = await buildDocx(body);
    const html = renderHtml(docx);
    expect(html).toContain('class="docx-math-frac"');
    expect(html).toContain('class="docx-math-num"');
    expect(html).toContain('class="docx-math-den"');
    const mathMatch = html.match(/<span[^>]*data-docx-math="true"[^>]*>([\s\S]*?)<\/span>\s*<\/p>/);
    const mathHtml = mathMatch ? mathMatch[1]! : html;
    const mathText = mathHtml.replace(/<[^>]+>/g, '');
    expect(mathText).not.toContain('/');
    expect(mathText).toContain('Clow');
  });

  it('keeps oMathPara in reading order before trailing paragraph runs and renders math w:br', async () => {
    const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
    const body =
      `<w:p xmlns:m="${M}">` +
      `<m:oMathPara><m:oMath><m:r><m:t>Actual compliance=</m:t></m:r>` +
      `<m:f><m:num><m:r><m:t>30,000</m:t></m:r></m:num><m:den><m:r><m:t>50,000</m:t></m:r></m:den></m:f>` +
      `<m:r><w:br/></m:r></m:oMath></m:oMathPara>` +
      `<w:r><w:t>After math text.</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await buildDocx(body);
    const html = renderHtml(docx);
    const mathPos = html.indexOf('Actual compliance=');
    const afterPos = html.indexOf('After math text.');
    expect(mathPos).toBeGreaterThan(-1);
    expect(afterPos).toBeGreaterThan(mathPos);
    expect(html.slice(mathPos, afterPos)).toContain('<br />');
  });

  it('does not set overflow-wrap: break-word on body or p so PaginationEngine avoids mid-word page splits', async () => {
    const docx = await buildDocx(`<w:p><w:r><w:t>Normal text.</w:t></w:r></w:p><w:sectPr/>`);
    const html = renderHtml(docx);
    const bodyRule = html.match(/\bbody\s*\{([^}]*)\}/)?.[1] ?? '';
    const pRule = html.match(/(?:^|\n)p\s*\{([^}]*)\}/)?.[1] ?? '';
    expect(bodyRule).not.toContain('overflow-wrap: break-word');
    expect(pRule).not.toContain('overflow-wrap: break-word');
  });

  it('caps tab widths to table cell width and leaves slack on bold right-aligned tab lines', async () => {
    const docx = await buildDocx(
      `<w:tbl><w:tblGrid><w:gridCol w:w="2160"/><w:gridCol w:w="7200"/></w:tblGrid>` +
        `<w:tr><w:tc><w:tcPr><w:tcW w:w="2160" w:type="dxa"/></w:tcPr>` +
        `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr><w:r><w:t>A</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>B</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:tcPr><w:tcW w:w="7200" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Wide</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
        `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs></w:pPr>` +
        `<w:r><w:rPr><w:b/><w:sz w:val="22"/></w:rPr><w:t>SECTION ONE GENERAL PROVISIONS AND DEFINITIONS</w:t></w:r>` +
        `<w:r><w:tab/></w:r><w:r><w:rPr><w:b/><w:sz w:val="22"/></w:rPr><w:t>12</w:t></w:r></w:p>` +
        `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`,
    );
    const html = renderHtml(docx);
    const cellTab = html.match(/<td[^>]*>[\s\S]*?width:\s*([0-9.]+)pt[^>]*><span data-docx-tab="right"/);
    expect(cellTab, 'expected right tab inside narrow table cell').toBeTruthy();
    expect(parseFloat(cellTab![1]!)).toBeLessThan(108.0);

    const boldTab = html.match(/SECTION ONE GENERAL PROVISIONS AND DEFINITIONS[\s\S]*?width:\s*([0-9.]+)pt[^>]*><span data-docx-tab="right"/);
    expect(boldTab, 'expected right tab on bold TOC line').toBeTruthy();
    // Conservative bold width + 6% slack + 4pt margin should produce a noticeably smaller gap than naive estimate (~170pt vs ~190pt+).
    expect(parseFloat(boldTab![1]!)).toBeLessThan(160.0);
  });
});
