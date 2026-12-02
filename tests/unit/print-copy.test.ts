/**
 * The copy of the static redline sent to the PDF converter (src/producer/print-copy.ts): cross-references hold
 * their stored text, rows of fixed height may grow, and everything else is as it was.
 * Every document here is generated; none comes from a real contract.
 */
import { describe, expect, it } from 'vitest';
import { unzip, zip } from '../../src/common/zip';
import { makePrintCopy } from '../../src/producer/print-copy';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const encoder = new TextEncoder();
const decoder = new TextDecoder();
const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instruction: string, result: string): string => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>${mark('separate')}${result}${mark('end')}`;
const text = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;

async function copyOf(body: string, part = 'word/document.xml'): Promise<string> {
  const xml = `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`;
  const copy = await makePrintCopy(await zip(new Map([[part, encoder.encode(xml)]])));
  return decoder.decode((await unzip(copy)).get(part)!);
}
const shown = (xml: string): string => xml.replace(/<w:instrText[^>]*>[^<]*<\/w:instrText>/g, '').replace(/<[^>]+>/g, '');

describe('the copy sent to the PDF converter', () => {
  it('replaces a cross-reference by its stored text', async () => {
    const xml = await copyOf(`<w:p>${text('See clause ')}${field('REF _Ref123 \\r \\h', text('4.2'))}${text(' below.')}</w:p>`);
    expect(xml).not.toContain('fldChar');
    expect(xml).not.toContain('instrText');
    expect(shown(xml)).toBe('See clause 4.2 below.');
  });

  it('does the same for a repeated heading, a note reference and a cross-reference written as one element', async () => {
    const xml = await copyOf(`<w:p>${field('STYLEREF "Heading 1"', text('Preface'))}${field('NOTEREF _Ref9 \\h', text('3'))}<w:fldSimple w:instr=" REF _Ref5 \\h ">${text('7.1')}</w:fldSimple></w:p>`);
    expect(xml).not.toMatch(/fldChar|instrText|fldSimple/);
    expect(shown(xml)).toBe('Preface37.1');
  });

  it('leaves page numbers live, in a footer and inside another field', async () => {
    const footer = `<w:p>${text('Page ')}${field('PAGE', text('1'))}${text(' of ')}<w:fldSimple w:instr=" NUMPAGES ">${text('9')}</w:fldSimple></w:p>`;
    expect(await copyOf(footer, 'word/footer1.xml')).toContain(footer);
    const holding = `<w:p>${mark('begin')}<w:r><w:instrText> REF x </w:instrText></w:r>${mark('separate')}${field('PAGE', text('1'))}${mark('end')}</w:p>`;
    expect(await copyOf(holding)).toContain(holding);
  });

  it('leaves a table of contents a field, with its page references', async () => {
    const entry = `<w:p>${mark('begin')}<w:r><w:instrText> TOC \\h </w:instrText></w:r>${mark('separate')}${text('1. Definitions')}${field('PAGEREF _Toc1 \\h', text('4'))}</w:p><w:p>${text('2. Term')}${field('PAGEREF _Toc2 \\h', text('5'))}${mark('end')}</w:p>`;
    expect(await copyOf(entry)).toContain(entry);
  });

  it('freezes a cross-reference that stands inside another field\'s result', async () => {
    const xml = await copyOf(`<w:p>${mark('begin')}<w:r><w:instrText> HYPERLINK "https://example.com" </w:instrText></w:r>${mark('separate')}${text('see ')}${field('REF a', text('2.1'))}${mark('end')}</w:p>`);
    expect(xml.match(/<w:fldChar /g)?.length).toBe(3);
    expect(xml).toContain('HYPERLINK');
    expect(xml).not.toContain(' REF a ');
    expect(shown(xml)).toBe('see 2.1');
  });

  it('leaves a field without an end as it was', async () => {
    const open = `<w:p>${mark('begin')}<w:r><w:instrText> REF a </w:instrText></w:r>${mark('separate')}${text('2.1')}</w:p>`;
    expect(await copyOf(open)).toContain(open);
  });

  it('lets a row of fixed height grow, and leaves other rows alone', async () => {
    const xml = await copyOf('<w:tbl><w:tr><w:trPr><w:trHeight w:val="284" w:hRule="exact"/></w:trPr><w:tc><w:p/></w:tc></w:tr><w:tr><w:trPr><w:trHeight w:val="500"/></w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl>');
    expect(xml).toContain('<w:trHeight w:val="284" w:hRule="atLeast"/>');
    expect(xml).toContain('<w:trHeight w:val="500"/>');
  });

  it('drops the right-to-left flag from paragraphs and runs (the product is for English and French)', async () => {
    const xml = await copyOf(`<w:p><w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:rtl/><w:b/></w:rPr><w:t>Date: [insert day]</w:t></w:r></w:p>`);
    expect(xml).not.toMatch(/w:bidi|w:rtl/);
    expect(xml).toContain('<w:jc w:val="right"/>');
    expect(xml).toContain('<w:b/>');
    expect(shown(xml)).toBe('Date: [insert day]');
  });

  it('names an open look-alike for a font the converter lacks, in the text, the styles and the theme; other fonts are left alone', async () => {
    const run = (font: string): string => `<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/></w:rPr><w:t>x</w:t></w:r>`;
    const xml = await copyOf(`<w:p>${run('Lucida Bright')}${run('Georgia')}${run('Verdana')}${run('Calibri')}${run('Times New Roman')}${run('Consolas')}${run('Comic Sans MS')}${run('Gelasio')}</w:p>`);
    const fonts = [...xml.matchAll(/w:ascii="([^"]+)" w:hAnsi="([^"]+)" w:cs="([^"]+)"/g)].map((m) => m.slice(1, 4));
    expect(fonts).toEqual([
      ['Gelasio', 'Gelasio', 'Gelasio'],
      ['Gelasio', 'Gelasio', 'Gelasio'],
      ['Liberation Sans', 'Liberation Sans', 'Liberation Sans'],
      ['Carlito', 'Carlito', 'Carlito'],
      ['Liberation Serif', 'Liberation Serif', 'Liberation Serif'],
      ['Liberation Mono', 'Liberation Mono', 'Liberation Mono'],
      ['Comic Sans MS', 'Comic Sans MS', 'Comic Sans MS'],
      ['Gelasio', 'Gelasio', 'Gelasio'],
    ]);
    expect(shown(xml)).toBe('xxxxxxxx');

    const styles = `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Cambria" w:eastAsia="Lucida Sans"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`;
    const theme = '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Cambria" panose="02040503050406030204"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/></a:minorFont></a:fontScheme></a:themeElements></a:theme>';
    const copy = await unzip(await makePrintCopy(await zip(new Map([['word/styles.xml', encoder.encode(styles)], ['word/theme/theme1.xml', encoder.encode(theme)], ['word/settings.xml', encoder.encode('<w:settings xmlns:w="x" w:ascii="Georgia"/>')]]))));
    expect(decoder.decode(copy.get('word/styles.xml')!)).toContain('w:ascii="Caladea" w:eastAsia="Liberation Sans"');
    expect(decoder.decode(copy.get('word/theme/theme1.xml')!)).toContain('<a:latin typeface="Caladea" panose="02040503050406030204"/>');
    expect(decoder.decode(copy.get('word/theme/theme1.xml')!)).toContain('<a:latin typeface="Carlito"/><a:ea typeface=""/>');
    // A part that holds no fonts of the text is not touched.
    expect(decoder.decode(copy.get('word/settings.xml')!)).toContain('w:ascii="Georgia"');
  });

  it('does not touch a part that needs nothing', async () => {
    const plain = `<w:document xmlns:w="${W}"><w:body><w:p>${text('Nothing to do.')}</w:p></w:body></w:document>`;
    const copy = await makePrintCopy(await zip(new Map([['word/document.xml', encoder.encode(plain)], ['word/media/image1.png', new Uint8Array([1, 2, 3])]])));
    const files = await unzip(copy);
    expect(decoder.decode(files.get('word/document.xml')!)).toBe(plain);
    expect([...files.get('word/media/image1.png')!]).toEqual([1, 2, 3]);
  });
});
