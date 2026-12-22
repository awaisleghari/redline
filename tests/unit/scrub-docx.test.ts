import { Document, Packer, Paragraph, TextRun } from 'docx';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { scrubDocx } from '../../src/producer/scrub-docx';
import { buildDirtyDocx } from '../fixtures/dirty-docx';

describe('scrubDocx (Producer metadata & hidden-data scrubber)', () => {
  it('accepts tracked changes, removes comments/properties/RSIDs/custom.xml/thumbnail/unbound customXml, preserves bound customXml & reports hidden text without removing it by default', async () => {
    const dirty = await buildDirtyDocx();
    const { docx, report } = await scrubDocx(dirty);

    expect(report.trackedChangesRemoved).toBeGreaterThan(0);
    expect(report.trackRevisionsDisabled).toBe(true);
    expect(report.commentsRemoved).toBe(2);
    expect(report.commentPartsRemoved).toBe(5);
    expect(report.propertiesCleared).toBeGreaterThanOrEqual(10);
    expect(report.customPropertiesRemoved).toBe(true);
    expect(report.thumbnailRemoved).toBe(true);
    expect(report.rsidsRemoved).toBeGreaterThan(0);
    expect(report.customXmlStoresRemoved).toBe(1);
    expect(report.customXmlStoresPreserved).toBe(1);
    // Direct hidden run + style-inherited hidden run (NOT paragraph mark vanish, NOT visible override)
    expect(report.hiddenTextRunsFound).toBe(2);
    expect(report.hiddenTextRunsRemoved).toBe(0);
    expect(report.summary.length).toBeGreaterThan(20);

    const z = await JSZip.loadAsync(docx);
    const docXml = await z.file('word/document.xml')!.async('string');

    // Accepted text kept, deleted text gone
    expect(docXml).toContain('Payment due in ');
    expect(docXml).toContain('15');
    expect(docXml).not.toContain('w:delText');
    expect(docXml).not.toMatch(/<w:(ins|del|moveFrom|moveTo|commentRangeStart|commentRangeEnd|commentReference)\b/);

    // Hidden text preserved when removeHiddenText is false
    expect(docXml).toContain('SECRET INTERNAL NOTE');
    expect(docXml).toContain('STYLE HIDDEN');
    expect(docXml).toContain('VISIBLE OVERRIDE');

    // RSIDs removed
    expect(docXml).not.toMatch(/w:rsid\w*=/);
    const stylesXml = await z.file('word/styles.xml')!.async('string');
    expect(stylesXml).not.toMatch(/<w:rsid\b/);
    const settingsXml = await z.file('word/settings.xml')!.async('string');
    expect(settingsXml).not.toMatch(/<w:trackRevisions\b/);
    expect(settingsXml).not.toMatch(/<w:rsids\b/);

    // Comment parts, custom.xml, thumbnail deleted
    expect(z.file('word/comments.xml')).toBeNull();
    expect(z.file('word/commentsExtended.xml')).toBeNull();
    expect(z.file('word/commentsIds.xml')).toBeNull();
    expect(z.file('word/commentsExtensible.xml')).toBeNull();
    expect(z.file('word/people.xml')).toBeNull();
    expect(z.file('docProps/custom.xml')).toBeNull();
    expect(z.file('docProps/thumbnail.jpeg')).toBeNull();

    // Unbound customXml removed, bound customXml preserved
    expect(z.file('customXml/item1.xml')).toBeNull();
    expect(z.file('customXml/itemProps1.xml')).toBeNull();
    expect(z.file('customXml/_rels/item1.xml.rels')).toBeNull();
    expect(z.file('customXml/item2.xml')).not.toBeNull();
    expect(z.file('customXml/itemProps2.xml')).not.toBeNull();

    // Core & app properties cleared
    const coreXml = await z.file('docProps/core.xml')!.async('string');
    expect(coreXml).not.toContain('Jane Partner');
    expect(coreXml).not.toContain('Bob Associate');
    expect(coreXml).not.toContain('Secret Deal Title');
    const appXml = await z.file('docProps/app.xml')!.async('string');
    expect(appXml).not.toContain('Secret LLP');
    expect(appXml).not.toContain('Senior Partner');
    expect(appXml).not.toContain('FirmTemplate.dotm');
    expect(appXml).not.toContain('420');

    // Dangling refs removed from .rels and [Content_Types].xml
    const docRels = await z.file('word/_rels/document.xml.rels')!.async('string');
    expect(docRels).not.toContain('comments');
    expect(docRels).not.toContain('people.xml');
    expect(docRels).not.toContain('item1.xml');
    expect(docRels).toContain('item2.xml');
    const rootRels = await z.file('_rels/.rels')!.async('string');
    expect(rootRels).not.toContain('custom.xml');
    expect(rootRels).not.toContain('thumbnail');
    const ct = await z.file('[Content_Types].xml')!.async('string');
    expect(ct).not.toContain('comments');
    expect(ct).not.toContain('people.xml');
    expect(ct).not.toContain('itemProps1.xml');
    expect(ct).not.toContain('custom.xml');
    expect(ct).toContain('itemProps2.xml');
  });

  it('removes direct and style-inherited w:vanish hidden text when removeHiddenText is true while keeping visible override', async () => {
    const dirty = await buildDirtyDocx();
    const { docx, report } = await scrubDocx(dirty, { removeHiddenText: true });

    expect(report.hiddenTextRunsFound).toBe(2);
    expect(report.hiddenTextRunsRemoved).toBe(2);

    const z = await JSZip.loadAsync(docx);
    const docXml = await z.file('word/document.xml')!.async('string');
    expect(docXml).not.toContain('SECRET INTERNAL NOTE');
    expect(docXml).not.toContain('STYLE HIDDEN');
    expect(docXml).toContain('VISIBLE OVERRIDE');
    expect(docXml).toContain('Bound Clause Text');
    expect(docXml).toContain('Master Services Agreement');
  });

  it('handles uppercase part names (docProps/Core.XML, word/Comments.XML)', async () => {
    const dirty = await buildDirtyDocx({ uppercasePartNames: true });
    const { docx, report } = await scrubDocx(dirty);

    expect(report.commentsRemoved).toBe(2);
    const z = await JSZip.loadAsync(docx);
    expect(z.file('word/Comments.XML')).toBeNull();
    const coreXml = await z.file('docProps/Core.XML')!.async('string');
    expect(coreXml).not.toContain('Jane Partner');
  });

  it('returns a calm clean-document summary when no metadata or tracked changes exist', async () => {
    const cleanDoc = new Document({ sections: [{ children: [new Paragraph({ children: [new TextRun('Plain clean contract.')] })] }] });
    const bytes = new Uint8Array(await Packer.toBuffer(cleanDoc));
    const first = await scrubDocx(bytes);
    const second = await scrubDocx(first.docx);

    expect(second.report.trackedChangesRemoved).toBe(0);
    expect(second.report.commentsRemoved).toBe(0);
    expect(second.report.propertiesCleared).toBe(0);
    expect(second.report.rsidsRemoved).toBe(0);
    expect(second.report.hiddenTextRunsFound).toBe(0);
    expect(second.report.summary.toLowerCase()).toContain('clean');
  });
});
