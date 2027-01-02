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

  it('suppresses fully-vanished numbered paragraphs while advancing numbering like Word', async () => {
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
    expect(html).toMatch(/data-list-marker="true"[^>]*>2\.</);
    expect(html).not.toMatch(/data-list-marker="true"[^>]*>1\.</);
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
      const rule = html.match(new RegExp(`(?:^|\\n)\\.${cls}\\s*\\{([^}]*)\\}`));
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
      const rule = html.match(new RegExp(`(?:^|\\n)\\.${m![1]!}\\s*\\{([^}]*)\\}`));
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
      const rule = html.match(new RegExp(`(?:^|\\n)\\.${m![1]!}\\s*\\{([^}]*)\\}`));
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
      const rule = html.match(new RegExp(`(?:^|\\n)\\.${m![1]!}\\s*\\{([^}]*)\\}`));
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

  it('sets white-space: pre-wrap on p and overflow-wrap: break-word on body and p (Items 11 & 12)', async () => {
    const docx = await buildDocx(`<w:p><w:r><w:t xml:space="preserve">A    B</w:t></w:r></w:p><w:sectPr/>`);
    const html = renderHtml(docx);
    const bodyRule = html.match(/\bbody\s*\{([^}]*)\}/)?.[1] ?? '';
    const pRule = html.match(/(?:^|\n)p(?:,\s*\[data-docx-textbox-paragraph\])?\s*\{([^}]*)\}/)?.[1] ?? '';
    expect(bodyRule).toContain('overflow-wrap: break-word');
    expect(pRule).toContain('overflow-wrap: break-word');
    expect(pRule).toContain('white-space: pre-wrap');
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
    expect(parseFloat(boldTab![1]!)).toBeLessThan(160.0);
  });

  it('Follow-up 1: renders OMML delimiters (default and custom), radicals, and n-ary operators', async () => {
    const body =
      `<w:p><m:oMath>` +
      `<m:d><m:dPr/><m:e><m:r><m:t>1-X</m:t></m:r></m:e></m:d><m:r><m:t>*100</m:t></m:r>` +
      `<m:r><m:t>+</m:t></m:r>` +
      `<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/><m:sepChr m:val=";"/></m:dPr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d>` +
      `<m:r><m:t>+</m:t></m:r>` +
      `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad>` +
      `<m:r><m:t>+</m:t></m:r>` +
      `<m:rad><m:radPr/><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e><m:r><m:t>y</m:t></m:r></m:e></m:rad>` +
      `<m:r><m:t>+</m:t></m:r>` +
      `<m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub><m:r><m:t>i=1</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>i</m:t></m:r></m:e></m:nary>` +
      `</m:oMath></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    const mathText = (html.match(/<span[^>]*data-docx-math="true"[^>]*>([\s\S]*?)<\/span>\s*<\/p>/)?.[1] ?? '').replace(/<[^>]+>/g, '');
    expect(mathText).toContain('(1-X)*100');
    expect(mathText).toContain('[a;b]');
    expect(mathText).toContain('√x');
    expect(mathText).toContain('3√y');
    expect(mathText).toContain('∑i=1ni');
  });

  it('Follow-up 2: renders legacy FORMCHECKBOX (checked and empty) and FORMDROPDOWN chosen item from w:ffData', async () => {
    const body =
      `<w:p>` +
      `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="C1"/><w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox></w:ffData></w:fldChar></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="C2"/><w:checkBox><w:sizeAuto/><w:default w:val="0"/><w:checked w:val="1"/></w:checkBox></w:ffData></w:fldChar></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="D1"/><w:ddList><w:result w:val="1"/><w:listEntry w:val="Alpha"/><w:listEntry w:val="Beta"/><w:listEntry w:val="Gamma"/></w:ddList></w:ffData></w:fldChar></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> FORMDROPDOWN </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `</w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('data-docx-form-field="checkbox"');
    expect(html).toContain('☐');
    expect(html).toContain('☑');
    expect(html).toContain('data-docx-form-field="dropdown"');
    expect(html).toContain('Beta');
  });

  it('Follow-up 3: honors per-section footnotePr/endnotePr (numFmt, numStart, eachSect, eachPage) and customMarkFollows', async () => {
    const body =
      `<w:p><w:r><w:t>Sec1</w:t></w:r>` +
      `<w:r><w:footnoteReference w:id="1"/></w:r>` +
      `<w:r><w:footnoteReference w:id="2" w:customMarkFollows="1"/><w:t>*</w:t></w:r>` +
      `<w:r><w:footnoteReference w:id="3"/></w:r>` +
      `</w:p>` +
      `<w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numStart w:val="5"/><w:numRestart w:val="eachSect"/></w:footnotePr></w:sectPr></w:pPr><w:r><w:t>Break</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Sec2</w:t></w:r><w:r><w:footnoteReference w:id="4"/></w:r><w:r><w:footnoteReference w:id="5"/></w:r></w:p>` +
      `<w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="eachPage"/></w:footnotePr></w:sectPr>`;
    const footnotes =
      `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> NoteE</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="2"><w:p><w:r><w:t>* CustomNote</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> NoteF</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="4"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> NoteOne</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="5"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> NoteTwo</w:t></w:r></w:p></w:footnote>`;
    const html = renderHtml(await buildDocx(body, { footnotes }));
    expect(html).toContain('data-footnote-id="1" data-display-number="e"');
    expect(html).toContain('data-footnote-id="2" data-custom-mark="true"');
    expect(html).not.toMatch(/data-footnote-id="2"[^>]*data-display-number=/);
    expect(html).not.toMatch(/data-footnote-id="2"[^>]*>\s*<sup>1<\/sup>/);
    expect(html).toContain('data-footnote-id="3" data-display-number="f"');
    expect(html).toContain('data-fn-restart="eachPage"');
  });

  it('Follow-up 4: inherits style numId when paragraph sets direct ilvl only', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:style w:type="paragraph" w:styleId="Clause"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
    </w:styles>`;
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
        <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%2)"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
    </w:numbering>`;
    const body =
      `<w:p><w:pPr><w:pStyle w:val="Clause"/></w:pPr><w:r><w:t>Top</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Clause"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr><w:r><w:t>Sub</w:t></w:r></w:p>` +
      `<w:sectPr/>`;
    const html = renderHtml(await buildDocx(body, { styles, numbering }));
    expect(html).toContain('>1.</span>');
    expect(html).toContain('>(a)</span>');
  });

  it('Follow-up 6: renders auto/unset text as white on dark cell/paragraph/run fills while preserving explicit and redline colors', async () => {
    const body =
      `<w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>` +
      `<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="002060"/></w:tcPr>` +
      `<w:p><w:r><w:t>AutoDarkCell</w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="auto"/></w:rPr><w:t>ExplicitAuto</w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="FF0000"/><w:strike/></w:rPr><w:t>RedlineDel</w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="000000"/></w:rPr><w:t>ExplicitBlack</w:t></w:r>` +
      `</w:p></w:tc></w:tr></w:tbl>` +
      `<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="17365D"/></w:pPr><w:r><w:t>AutoDarkPara</w:t></w:r></w:p>` +
      `<w:p><w:r><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="000000"/></w:rPr><w:t>AutoDarkRun</w:t></w:r></w:p>` +
      `<w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    const spanCss = (text: string): string => {
      const m = html.match(new RegExp(`<span[^>]*class="[^"]*\\b(docx-r\\d+)\\b[^"]*"[^>]*>${text}</span>`));
      expect(m, `missing span for ${text}`).toBeTruthy();
      return html.match(new RegExp(`span\\.${m![1]!}\\s*\\{([^}]*)\\}`))?.[1] ?? '';
    };
    expect(spanCss('AutoDarkCell')).toContain('color: #FFFFFF');
    expect(spanCss('ExplicitAuto')).toContain('color: #FFFFFF');
    expect(spanCss('RedlineDel')).toContain('color: #FF0000');
    expect(spanCss('ExplicitBlack')).toContain('color: #000000');
    expect(spanCss('AutoDarkPara')).toContain('color: #FFFFFF');
    expect(spanCss('AutoDarkRun')).toContain('color: #FFFFFF');
  });

  it('Follow-up 7: carries DrawingML shape fill and border onto text boxes', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="3810000" cy="254000"/><wp:wrapTopAndBottom/><wp:docPr id="1" name="TB"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/>` +
      `<wps:spPr><a:solidFill><a:srgbClr val="193D64"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="EF4056"/></a:solidFill></a:ln></wps:spPr>` +
      `<wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:t>Have you:</w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
      `<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    const tbMatch = html.match(/<(?:div|span)[^>]*data-docx-textbox="true"[^>]*class="[^"]*\b(docx-tb\d+)\b[^"]*"/);
    expect(tbMatch, 'expected styled textbox element').toBeTruthy();
    const css = html.match(new RegExp(`(?:div|span)\\.${tbMatch![1]!}\\s*\\{([^}]*)\\}`))?.[1] ?? '';
    expect(css).toContain('background-color: #193D64');
    expect(css).toContain('EF4056');
  });

  it('Follow-up 8: maps Wingdings 71/72/78, Wingdings 2, and Symbol Greek/brackets accurately', async () => {
    const body =
      `<w:p>` +
      `<w:r><w:sym w:font="Wingdings" w:char="F071"/></w:r>` +
      `<w:r><w:sym w:font="Wingdings" w:char="F072"/></w:r>` +
      `<w:r><w:sym w:font="Wingdings" w:char="F078"/></w:r>` +
      `<w:r><w:sym w:font="Wingdings 2" w:char="F050"/></w:r>` +
      `<w:r><w:sym w:font="Wingdings 2" w:char="F052"/></w:r>` +
      `<w:r><w:sym w:font="Wingdings 2" w:char="F053"/></w:r>` +
      `<w:r><w:sym w:font="Symbol" w:char="F061"/></w:r>` +
      `<w:r><w:sym w:font="Symbol" w:char="F062"/></w:r>` +
      `<w:r><w:sym w:font="Symbol" w:char="F028"/></w:r>` +
      `<w:r><w:sym w:font="Symbol" w:char="F029"/></w:r>` +
      `</w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    const syms = Array.from(html.matchAll(/<span data-docx-symbol="true"[^>]*>([^<]*)<\/span>/g), (m) => m[1]);
    expect(syms).toEqual(['☐', '☐', '☒', '✓', '☑', '☒', 'α', 'β', '(', ')']);
  });

  it('Follow-up 9 & 10: does not clamp left tabs by trailing text width and emits tab-stop position metadata', async () => {
    const settings = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W}"><w:defaultTabStop w:val="720"/></w:settings>`;
    const body =
      `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="1440"/></w:tabs><w:ind w:left="1440" w:hanging="720"/></w:pPr>` +
      `<w:r><w:t>c.</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>${'longword '.repeat(25)}</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs></w:pPr>` +
      `<w:r><w:t>TOC Entry</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>12</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`;
    const html = renderHtml(await buildDocx(body, { settings }));
    expect(html).toContain('data-docx-default-tab="36.0"');
    expect(html).toContain('data-docx-tab-pos="72.0"');
    expect(html).toContain('data-docx-tab-pos="450.0"');
    const leftTab = html.match(/c\.<\/span><span[^>]*width:\s*([0-9.]+)pt[^>]*><span data-docx-tab="left"/);
    expect(leftTab).toBeTruthy();
    expect(parseFloat(leftTab![1]!)).toBeGreaterThan(20.0);
  });

  it('Follow-up 13: omits borders from <table> so cell border="nil" wins', async () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">
      <w:style w:type="table" w:styleId="Grid"><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="000000"/><w:left w:val="single" w:sz="4" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:color="000000"/><w:right w:val="single" w:sz="4" w:color="000000"/></w:tblBorders></w:tblPr></w:style>
    </w:styles>`;
    const body =
      `<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>` +
      `<w:tr><w:tc><w:tcPr><w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/></w:tcBorders></w:tcPr>` +
      `<w:p><w:r><w:t>Sig</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body, { styles }));
    const tblCls = html.match(/<table[^>]*class="[^"]*\b(docx-t\d+)\b/)?.[1];
    expect(tblCls).toBeTruthy();
    const tblCss = html.match(new RegExp(`table\\.${tblCls!}\\s*\\{([^}]*)\\}`))?.[1] ?? '';
    expect(tblCss).not.toContain('border-top:');
    expect(tblCss).not.toContain('border-left:');
    expect(tblCss).not.toContain('border-bottom:');
    expect(tblCss).not.toContain('border-right:');
    const tdCls = html.match(/<td[^>]*class="[^"]*\b(docx-c\d+)\b/)?.[1];
    const tdCss = html.match(new RegExp(`td\\.${tdCls!}\\s*\\{([^}]*)\\}`))?.[1] ?? '';
    expect(tdCss).toContain('border-top: none');
  });

  it('Follow-up 14: draws every picture AND text box inside a grouped drawing (wpg:wgp)', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="6107430" cy="1050290"/><wp:wrapTopAndBottom/><wp:docPr id="1" name="Grp"/>` +
      `<a:graphic><a:graphicData uri="${WPG}"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6107430" cy="1050290"/><a:chOff x="0" y="0"/><a:chExt cx="6107" cy="1050"/></a:xfrm></wpg:grpSpPr>` +
      `<pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="Icon1"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg1"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="300" cy="300"/></a:xfrm></pic:spPr></pic:pic>` +
      `<pic:pic><pic:nvPicPr><pic:cNvPr id="3" name="Icon2"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg2"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="500" y="100"/><a:ext cx="300" cy="300"/></a:xfrm></pic:spPr></pic:pic>` +
      `<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:noFill/><a:ln w="25400"><a:solidFill><a:srgbClr val="EF4056"/></a:solidFill></a:ln></wps:spPr>` +
      `<wps:txbx><w:txbxContent><w:p><w:r><w:t>Buyer tip text</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>` +
      `</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p><w:sectPr/>`;
    const docx = await buildDocx(body, {
      media: { 'img1.png': PNG_1X1, 'img2.png': PNG_1X1 },
      extraRels:
        `<Relationship Id="rImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/img1.png"/>` +
        `<Relationship Id="rImg2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/img2.png"/>`,
    });
    const html = renderHtml(docx);
    expect((html.match(/<img\b/g) ?? []).length).toBe(2);
    expect(html).toContain('Buyer tip text');
  });

  it('Follow-up 15: places wrapNone wp:anchor floating pictures out of text flow in body and headers', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>127000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>254000</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><wp:docPr id="1" name="FloatLogo"/>` +
      `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="a.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImgBody"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r><w:r><w:t>BodyText</w:t></w:r></w:p>` +
      `<w:sectPr><w:headerReference w:type="default" r:id="rH1"/></w:sectPr>`;
    const header =
      `<w:p xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}"><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><wp:docPr id="2" name="HdrBox"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>HdrBoxText</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r><w:r><w:t>HdrText</w:t></w:r></w:p>`;
    const docx = await buildDocx(body, {
      headers: { rH1: header },
      media: { 'logo.png': PNG_1X1 },
      extraRels: `<Relationship Id="rImgBody" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>`,
    });
    const html = renderHtml(docx);
    expect(html).toContain('data-docx-drawing-anchor="true"');
    expect(html).toContain('data-docx-anchor-origin="header"');
    expect(html).toContain('position: absolute');
    expect(html).toContain('data-docx-anchor-h-offset="10.0"');
    expect(html).toContain('data-docx-anchor-v-offset="20.0"');
  });

  it('Follow-up 16: formats cardinalText, ordinalText, and ordinal numbering', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="cardinalText"/><w:lvlText w:val="ARTICLE %1"/></w:lvl></w:abstractNum>
      <w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="ordinalText"/><w:lvlText w:val="%1 Clause"/></w:lvl></w:abstractNum>
      <w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="ordinal"/><w:lvlText w:val="%1"/></w:lvl></w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
      <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
      <w:num w:numId="3"><w:abstractNumId w:val="3"/></w:num>
    </w:numbering>`;
    const body =
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>B</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>C</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>D</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>E</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>F</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>G</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>H</w:t></w:r></w:p>` +
      `<w:sectPr/>`;
    const html = renderHtml(await buildDocx(body, { numbering }));
    expect(html).toContain('>ARTICLE One</span>');
    expect(html).toContain('>ARTICLE Two</span>');
    expect(html).toContain('>First Clause</span>');
    expect(html).toContain('>Second Clause</span>');
    expect(html).toContain('>1st</span>');
    expect(html).toContain('>2nd</span>');
    expect(html).toContain('>3rd</span>');
    expect(html).toContain('>4th</span>');
  });

  it('Follow-up 17: treats w:br type="column" as a page break in a one-column section', async () => {
    const docx = await buildDocx(
      `<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:t>After</w:t></w:r></w:p><w:sectPr/>`,
    );
    const html = renderHtml(docx);
    expect(html).toContain('data-page-break="true"');
    expect(html).not.toContain('data-column-break-before="true"');
  });

  it('Review2 Item 1: draws a bottom line across underlined tabs in the run color', async () => {
    const body =
      `<w:p><w:r><w:t>Signature:</w:t></w:r>` +
      `<w:r><w:rPr><w:color w:val="0033AA"/><w:u w:val="single"/></w:rPr><w:tab/></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('data-docx-tab-underline="true"');
    expect(html).toContain('border-bottom:');
    expect(html).toContain('currentColor');
    expect(html).toContain('#0033AA');
  });

  it('Review2 Item 2: positions footer page-relative boxes from the footer origin, not header distance', async () => {
    const footer =
      `<w:p xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}"><w:r><w:drawing>` +
      `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="0" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="page"><wp:posOffset>9525000</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="2540000" cy="254000"/><wp:wrapNone/><wp:docPr id="1" name="FtrBox"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>OFFICIAL</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r></w:p>`;
    const body =
      `<w:p><w:r><w:t>Body</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="720"/>` +
      `<w:footerReference w:type="default" r:id="rF1"/></w:sectPr>`;
    const html = renderHtml(await buildDocx(body, { footers: { rF1: footer } }));
    expect(html).toContain('data-docx-drawing-anchor="true"');
    expect(html).toContain('data-docx-anchor-origin="footer"');
    expect(html).toContain('data-docx-anchor-v-relative="page"');
    expect(html).toContain('data-docx-anchor-v-offset="750.0"');
  });

  it('Review2 Item 3: keeps room for wrapSquare/wrapTopAndBottom/wrapTight/wrapThrough and lets only wrapNone float out of flow', async () => {
    const mkPic = (id: string, wrapXml: string) =>
      `<w:r><w:drawing><wp:anchor distT="0" distB="127000" distL="0" distR="127000" simplePos="0" relativeHeight="${id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="1270000" cy="635000"/>${wrapXml}<wp:docPr id="${id}" name="P${id}"/>` +
      `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r>`;
    const body =
      `<w:p>${mkPic('1', '<wp:wrapSquare wrapText="bothSides"/>')}<w:r><w:t>Sq</w:t></w:r></w:p>` +
      `<w:p>${mkPic('2', '<wp:wrapTopAndBottom/>')}<w:r><w:t>TB</w:t></w:r></w:p>` +
      `<w:p>${mkPic('3', '<wp:wrapNone/>')}<w:r><w:t>None</w:t></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body, {
      media: { 'p.png': PNG_1X1 },
      extraRels: `<Relationship Id="rImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>`,
    }));
    expect(html).toContain('data-docx-shape-exclusion="true"');
    expect(html).toContain('data-docx-shape-clearance="true"');
    expect(html).toContain('data-docx-anchor-wrap="wrapNone"');
  });

  it('Review2 Item 4: preserves horizontal and vertical wp:align for page/margin-relative anchors', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:align>right</wp:align></wp:positionH>` +
      `<wp:positionV relativeFrom="margin"><wp:align>bottom</wp:align></wp:positionV>` +
      `<wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><wp:docPr id="1" name="W"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>DRAFT</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('data-docx-anchor-h-relative="page"');
    expect(html).toContain('data-docx-anchor-h-align="right"');
    expect(html).toContain('data-docx-anchor-v-relative="margin"');
    expect(html).toContain('data-docx-anchor-v-align="bottom"');
  });

  it('Review2 Item 5 & 6: emits body textboxes and wrapNone images inline inside their paragraph with anchor attrs', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>254000</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="page"><wp:posOffset>127000</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><wp:docPr id="1" name="TopBox"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>CoverBanner</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r><w:r><w:t>KeepWithMe</w:t></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('data-docx-textbox-paragraph="true"');
    // Must NOT sit outside <p> in hoisted_before (so page breaks move anchor with paragraph).
    const pIdx = html.indexOf('<p ');
    const anchorIdx = html.indexOf('data-docx-drawing-anchor="true"');
    expect(anchorIdx).toBeGreaterThan(pIdx);
    expect(html).not.toContain('data-docx-floating="true"');
  });

  it('Review2 Item 7: tags Rust renderer staging root with data-docx-renderer="rust"', async () => {
    const html = renderHtml(await buildDocx(`<w:p><w:r><w:t>Hello</w:t></w:r></w:p><w:sectPr/>`));
    expect(html).toContain('data-docx-renderer="rust"');
  });

  it('Review2 Item 8: honors section footnote/endnote numStart even without numRestart', async () => {
    const body =
      `<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>` +
      `<w:p><w:pPr><w:sectPr><w:footnotePr><w:numStart w:val="2"/></w:footnotePr><w:endnotePr><w:numStart w:val="4"/></w:endnotePr></w:sectPr></w:pPr></w:p>` +
      `<w:p><w:r><w:t>Sec2</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r></w:p>` +
      `<w:sectPr><w:footnotePr><w:numStart w:val="2"/></w:footnotePr><w:endnotePr><w:numStart w:val="4"/></w:endnotePr></w:sectPr>`;
    const footnotes =
      `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>FnA</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>FnB</w:t></w:r></w:p></w:footnote>`;
    const endnotes =
      `<w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t>EnA</w:t></w:r></w:p></w:endnote>` +
      `<w:endnote w:id="2"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t>EnB</w:t></w:r></w:p></w:endnote>`;
    const html = renderHtml(await buildDocx(body, { footnotes, endnotes }));
    // Sec 0 footnote starts at 2; Sec 1 also states numStart=2 -> resets to 2!
    expect(html).toContain('data-footnote-id="1" data-display-number="2"');
    expect(html).toContain('data-footnote-id="2" data-display-number="2"');
    // Sec 0 endnote starts at iv (4); Sec 1 also states numStart=4 -> resets to iv!
    expect(html).toContain('id="en-1" value="4" data-endnote-number="iv"');
    expect(html).toContain('id="en-2" value="4" data-endnote-number="iv"');
  });

  it('Review2 Item 9: preserves fixed-width over-wide table widths and marks data-docx-fixed-width="true"', async () => {
    const body =
      `<w:tbl><w:tblPr><w:tblW w:w="16645" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>` +
      `<w:tblGrid><w:gridCol w:w="8038"/><w:gridCol w:w="8607"/></w:tblGrid>` +
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="8038" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Left</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:tcPr><w:tcW w:w="8607" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('data-docx-fixed-width="true"');
    expect(html).toContain('width: 832.2pt');
  });

  it('Review2 Item 10: maps Webdings 0x63 to empty box ☐ and 0x67 to filled square ■', async () => {
    const body =
      `<w:p><w:r><w:sym w:font="Webdings" w:char="F063"/></w:r>` +
      `<w:r><w:sym w:font="Webdings" w:char="F067"/></w:r>` +
      `<w:r><w:sym w:font="Webdings" w:char="F06E"/></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('>☐</span>');
    expect(html).toContain('>■</span>');
    expect(html).toContain('>●</span>');
  });

  it('P4-1: emits data-docx-anchor-wrap="wrapTopAndBottom" when a wide wrapSquare anchor uses top/bottom clearance', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="5080000" cy="1270000"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="WideSq"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>WideBox</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r><w:r><w:t>After</w:t></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('data-docx-anchor-wrap="wrapTopAndBottom"');
    expect(html).toContain('data-docx-shape-clearance="true"');
  });

  it('P4-2: positions grouped wpg:wgp textboxes absolutely inside a fixed-height anchor', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="3810000" cy="1270000"/><wp:wrapTopAndBottom/><wp:docPr id="1" name="GrpTB"/>` +
      `<a:graphic><a:graphicData uri="${WPG}"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="3000" cy="1000"/></a:xfrm></wpg:grpSpPr>` +
      `<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1200" cy="400"/></a:xfrm></wps:spPr>` +
      `<wps:txbx><w:txbxContent><w:p><w:r><w:t>BoxLeft</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>` +
      `<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="1500" y="500"/><a:ext cx="1200" cy="400"/></a:xfrm></wps:spPr>` +
      `<wps:txbx><w:txbxContent><w:p><w:r><w:t>BoxRight</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>` +
      `</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('height: 100.0pt;');
    expect(html).toContain('position: absolute; display: block; box-sizing: border-box; left: 0.0pt; top: 0.0pt;');
    expect(html).toContain('position: absolute; display: block; box-sizing: border-box; left: 150.0pt; top: 50.0pt;');
    expect(html).toContain('BoxLeft');
    expect(html).toContain('BoxRight');
  });

  it('P4-3a: normalizes footer paragraph-relative page-top offset to relativeFrom="page"', async () => {
    const footer =
      `<w:p xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}"><w:r><w:drawing>` +
      `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="0" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>10210800</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="2540000" cy="254000"/><wp:wrapNone/><wp:docPr id="1" name="Label"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>OFFICIAL</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r></w:p>`;
    const body =
      `<w:p><w:r><w:t>Body</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>` +
      `<w:footerReference w:type="default" r:id="rF1"/></w:sectPr>`;
    const html = renderHtml(await buildDocx(body, { footers: { rF1: footer } }));
    expect(html).toContain('data-docx-anchor-origin="footer"');
    expect(html).toContain('data-docx-anchor-v-relative="page"');
    expect(html).toContain('data-docx-anchor-v-offset="804.0"');
  });

  it('P4-4: preserves textboxes that contain only an underlined tab (no text characters)', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="2540000" cy="254000"/><wp:wrapNone/><wp:docPr id="1" name="SigLine"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent>` +
      `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="2880"/></w:tabs></w:pPr><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:tab/></w:r></w:p>` +
      `</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('data-docx-textbox="true"');
    expect(html).toContain('data-docx-tab-underline="true"');
  });

  it('omits header anchors placed completely off-paper while keeping on-page header anchors', async () => {
    const header =
      `<w:p xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}">` +
      `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="0" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>7355205</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="4438650" cy="1381125"/><wp:wrapNone/><wp:docPr id="1" name="OffPaper"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>OFF_PAPER_DRAFT</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r>` +
      `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="0" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="1270000" cy="254000"/><wp:wrapNone/><wp:docPr id="2" name="OnPaper"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>ON_PAPER_HDR</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r>` +
      `</w:p>`;
    const body =
      `<w:p><w:r><w:t>Body</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>` +
      `<w:headerReference w:type="default" r:id="rH1"/></w:sectPr>`;
    const html = renderHtml(await buildDocx(body, { headers: { rH1: header } }));
    expect(html).not.toContain('OFF_PAPER_DRAFT');
    expect(html).toContain('ON_PAPER_HDR');
  });

  it('Fix 1 (Rust): applies startOverride per (numId, ilvl) without resetting shallower levels', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
        <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1">
        <w:abstractNumId w:val="1"/>
        <w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>
        <w:lvlOverride w:ilvl="1"><w:startOverride w:val="1"/></w:lvlOverride>
      </w:num>
      <w:num w:numId="2">
        <w:abstractNumId w:val="1"/>
        <w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>
        <w:lvlOverride w:ilvl="1"><w:startOverride w:val="1"/></w:lvlOverride>
      </w:num>
    </w:numbering>`;
    const body =
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>FirstSub</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>NextTop</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>SharedSub</w:t></w:r></w:p>` +
      `<w:sectPr/>`;
    const html = renderHtml(await buildDocx(body, { numbering }));
    const markers = [...html.matchAll(/data-list-marker="true"[^>]*>([^<]+)</g)].map((m) => m[1]);
    expect(markers).toEqual(['1.1', '2.', '2.1']);
  });

  it('Fix 2: emits tag-free .docx-pNNN and .docx-auto-lh rules and resets inherited styles on [data-docx-textbox]', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><wp:docPr id="1" name="StyledTB"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent>` +
      `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:t>CenteredBox</w:t></w:r></w:p>` +
      `</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    const spanM = html.match(/<span[^>]*data-docx-textbox-paragraph="true"[^>]*class="[^"]*\b(docx-p\d+)\b[^"]*"/);
    expect(spanM).toBeTruthy();
    const cls = spanM![1]!;
    expect(html).not.toContain(`p.${cls}`);
    expect(html).toMatch(new RegExp(`(?:^|\\n)\\.${cls}\\s*\\{[^}]*text-align: center`));
    expect(html).toContain('.docx-auto-lh > span');
    expect(html).not.toContain('p.docx-auto-lh');
    expect(html).toMatch(/\[data-docx-textbox\]\s*\{[^}]*text-align:\s*left[^}]*text-indent:\s*0[^}]*line-height:\s*normal[^}]*font-size:\s*10pt/);
  });

  it('Fix 4: keeps textbox text on one line when bodyPr has wrap="none"', async () => {
    const body =
      `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="635000" cy="254000"/><wp:wrapNone/><wp:docPr id="1" name="NoWrapTB"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent>` +
      `<w:p><w:r><w:t>OFFICIAL</w:t></w:r></w:p>` +
      `</w:txbxContent></wps:txbx><wps:bodyPr wrap="none"/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r></w:p><w:sectPr/>`;
    const html = renderHtml(await buildDocx(body));
    expect(html).toContain('docx-textbox-nowrap');
    expect(html).toContain('white-space: nowrap');
    expect(html).toMatch(/\.docx-textbox-nowrap,\s*\.docx-textbox-nowrap p,\s*\.docx-textbox-nowrap \[data-docx-textbox-paragraph\]\s*\{\s*white-space:\s*nowrap;\s*overflow-wrap:\s*normal;\s*\}/);
  });
});
