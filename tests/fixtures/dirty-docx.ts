import { Document, Footer, Header, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } from 'docx';
import JSZip from 'jszip';

export const BOUND_STORE_ID = '{B0000001-1111-2222-3333-444444444444}';
export const UNBOUND_STORE_ID = '{A0000009-9999-8888-7777-666666666666}';

/**
 * Build a realistic synthetic `.docx` loaded with confidential metadata,
 * tracked changes, comments, RSIDs, custom properties, thumbnail, bound &
 * unbound customXml stores, and direct + style-inherited hidden text (`w:vanish`).
 */
export async function buildDirtyDocx(opts: { uppercasePartNames?: boolean } = {}): Promise<Uint8Array> {
  const baseDoc = new Document({
    styles: {
      characterStyles: [
        {
          id: 'HiddenNote',
          name: 'Hidden Note',
          basedOn: 'DefaultParagraphFont',
          run: { vanish: true },
        },
      ],
    },
    sections: [
      {
        headers: {
          default: new Header({ children: [new Paragraph({ children: [new TextRun('Confidential Agreement Header')] })] }),
        },
        footers: {
          default: new Footer({ children: [new Paragraph({ children: [new TextRun('Page Footer Text')] })] }),
        },
        children: [
          new Paragraph({ children: [new TextRun({ text: 'Master Services Agreement', bold: true })] }),
          new Table({
            width: { size: 9000, type: WidthType.DXA },
            rows: [
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph('Fee Cap')] }),
                  new TableCell({ children: [new Paragraph('$500,000')] }),
                ],
              }),
            ],
          }),
        ],
      },
    ],
  });

  const baseBytes = await Packer.toBuffer(baseDoc);
  const z = await JSZip.loadAsync(baseBytes);

  // Inject rich XML into word/document.xml
  const docXml = await z.file('word/document.xml')!.async('string');
  const injectedParas =
    `<w:p w:rsidR="00AA11BB" w:rsidP="00EE33FF">` +
      `<w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>` +
      `<w:commentRangeStart w:id="0"/>` +
      `<w:r w:rsidR="00AA11BB"><w:t xml:space="preserve">Payment due in </w:t></w:r>` +
      `<w:del w:id="1" w:author="Secret Lawyer" w:date="2026-12-01T10:00:00Z"><w:r w:rsidDel="00BB22CC"><w:delText>30</w:delText></w:r></w:del>` +
      `<w:ins w:id="2" w:author="Secret Lawyer" w:date="2026-12-01T10:05:00Z"><w:r w:rsidR="00CC33DD"><w:t>15</w:t></w:r></w:ins>` +
      `<w:r><w:t xml:space="preserve"> Business Days.</w:t></w:r>` +
      `<w:commentRangeEnd w:id="0"/>` +
      `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>` +
    `</w:p>` +
    `<w:p w:rsidR="00AA11BB">` +
      `<w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET INTERNAL NOTE </w:t></w:r>` +
      `<w:r><w:rPr><w:rStyle w:val="HiddenNote"/></w:rPr><w:t>STYLE HIDDEN </w:t></w:r>` +
      `<w:r><w:rPr><w:rStyle w:val="HiddenNote"/><w:vanish w:val="0"/></w:rPr><w:t>VISIBLE OVERRIDE</w:t></w:r>` +
    `</w:p>` +
    `<w:sdt>` +
      `<w:sdtPr><w:dataBinding w:xpath="/root/client" w:storeItemID="${BOUND_STORE_ID}"/></w:sdtPr>` +
      `<w:sdtContent><w:p><w:r><w:t>Bound Clause Text</w:t></w:r></w:p></w:sdtContent>` +
    `</w:sdt>`;

  const updatedDocXml = docXml.replace(/<w:sectPr\b/, `${injectedParas}<w:sectPr`);
  // Ensure w:rsid attribute on body paragraph/run and clean w:document namespaces
  const docWithRsid = updatedDocXml.replace('<w:p>', '<w:p w:rsidR="00AA11BB">');
  z.file('word/document.xml', docWithRsid);

  // Add comment reference style and RSID element in word/styles.xml
  const stylesXml = await z.file('word/styles.xml')!.async('string');
  const updatedStyles = stylesXml.replace(
    '</w:styles>',
    `<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:rsid w:val="00112233"/></w:style></w:styles>`,
  );
  z.file('word/styles.xml', updatedStyles);

  // Add settings.xml with trackRevisions and rsids
  const settingsPath = 'word/settings.xml';
  if (z.file(settingsPath)) {
    const settingsXml = await z.file(settingsPath)!.async('string');
    const updatedSettings = settingsXml.replace(
      '</w:settings>',
      `<w:trackRevisions/><w:rsids><w:rsidRoot w:val="00AA11BB"/><w:rsid w:val="00CC22DD"/></w:rsids></w:settings>`,
    );
    z.file(settingsPath, updatedSettings);
  } else {
    z.file(
      settingsPath,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:trackRevisions/><w:rsids><w:rsidRoot w:val="00AA11BB"/><w:rsid w:val="00CC22DD"/></w:rsids>` +
        `</w:settings>`,
    );
  }

  // Comment parts & people.xml
  const commentsPath = opts.uppercasePartNames ? 'word/Comments.XML' : 'word/comments.xml';
  z.file(
    commentsPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:comment w:id="0" w:author="Partner Secret" w:date="2026-12-01T12:00:00Z" w:initials="PS">` +
      `<w:p><w:r><w:t>Do not concede less than 30 days!</w:t></w:r></w:p></w:comment>` +
      `<w:comment w:id="1" w:author="Associate Secret" w:date="2026-12-01T13:00:00Z" w:initials="AS">` +
      `<w:p><w:r><w:t>Internal fee floor note</w:t></w:r></w:p></w:comment>` +
      `</w:comments>`,
  );
  z.file(
    'word/commentsExtended.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/>`,
  );
  z.file(
    'word/commentsIds.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"/>`,
  );
  z.file(
    'word/commentsExtensible.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex"/>`,
  );
  z.file(
    'word/people.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">` +
      `<w15:person w15:author="Partner Secret"><w15:presenceInfo w15:providerId="AD" w15:userId="partner@secretfirm.com"/></w15:person>` +
      `</w15:people>`,
  );

  // Unbound and bound customXml stores
  z.file('customXml/item1.xml', `<?xml version="1.0" encoding="UTF-8"?><deal><secretClient>Acme Corp</secretClient></deal>`);
  z.file(
    'customXml/itemProps1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="${UNBOUND_STORE_ID}"/>`,
  );
  z.file(
    'customXml/_rels/item1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/>` +
      `</Relationships>`,
  );

  z.file('customXml/item2.xml', `<?xml version="1.0" encoding="UTF-8"?><root><client>Bound Clause Text</client></root>`);
  z.file(
    'customXml/itemProps2.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="${BOUND_STORE_ID}"/>`,
  );
  z.file(
    'customXml/_rels/item2.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps2.xml"/>` +
      `</Relationships>`,
  );

  // Core, app, custom properties, and thumbnail
  const corePath = opts.uppercasePartNames ? 'docProps/Core.XML' : 'docProps/core.xml';
  z.file(
    corePath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
      `xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ` +
      `xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
      `<dc:title>Secret Deal Title</dc:title>` +
      `<dc:subject>Acquisition</dc:subject>` +
      `<dc:creator>Jane Partner</dc:creator>` +
      `<cp:keywords>confidential, m&amp;a</cp:keywords>` +
      `<dc:description>Internal draft</dc:description>` +
      `<cp:lastModifiedBy>Bob Associate</cp:lastModifiedBy>` +
      `<cp:revision>17</cp:revision>` +
      `<cp:lastPrinted>2026-12-01T09:00:00Z</cp:lastPrinted>` +
      `<dcterms:created xsi:type="dcterms:W3CDTF">2026-11-01T10:00:00Z</dcterms:created>` +
      `<dcterms:modified xsi:type="dcterms:W3CDTF">2026-12-01T14:00:00Z</dcterms:modified>` +
      `<cp:category>Legal</cp:category>` +
      `<cp:contentStatus>Final</cp:contentStatus>` +
      `</cp:coreProperties>`,
  );

  z.file(
    'docProps/app.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">` +
      `<Template>C:\\Users\\Jane\\FirmTemplate.dotm</Template>` +
      `<TotalTime>420</TotalTime>` +
      `<Application>Microsoft Office Word</Application>` +
      `<DocSecurity>0</DocSecurity>` +
      `<Company>Secret LLP</Company>` +
      `<Manager>Senior Partner</Manager>` +
      `<HyperlinkBase>https://intranet.secretllp.internal/</HyperlinkBase>` +
      `<AppVersion>16.0000</AppVersion>` +
      `<LinksUpToDate>false</LinksUpToDate>` +
      `<SharedDoc>false</SharedDoc>` +
      `</Properties>`,
  );

  z.file(
    'docProps/custom.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" ` +
      `xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">` +
      `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="MatterNumber"><vt:lpwstr>2026-00491</vt:lpwstr></property>` +
      `</Properties>`,
  );

  // Tiny 1-pixel-like dummy JPEG header bytes for thumbnail test
  z.file('docProps/thumbnail.jpeg', new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46, 0x49, 0x46, 0xff, 0xd9]));

  // Wire relationships in word/_rels/document.xml.rels
  const docRelsPath = 'word/_rels/document.xml.rels';
  let docRels = await z.file(docRelsPath)!.async('string');
  const addedDocRels = [
    `<Relationship Id="rIdCmt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="${commentsPath.replace(/^word\//, '')}"/>`,
    `<Relationship Id="rIdCmtEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>`,
    `<Relationship Id="rIdCmtIds" Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml"/>`,
    `<Relationship Id="rIdCmtCex" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml"/>`,
    `<Relationship Id="rIdPeople" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/>`,
    `<Relationship Id="rIdXml1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>`,
    `<Relationship Id="rIdXml2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item2.xml"/>`,
  ];
  if (!docRels.includes('settings.xml')) {
    addedDocRels.push(
      `<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`,
    );
  }
  docRels = docRels.replace('</Relationships>', `${addedDocRels.join('')}</Relationships>`);
  z.file(docRelsPath, docRels);

  // Wire _rels/.rels
  const rootRelsPath = '_rels/.rels';
  let rootRels = await z.file(rootRelsPath)!.async('string');
  if (opts.uppercasePartNames) {
    rootRels = rootRels.replace(/Target="docProps\/core\.xml"/i, 'Target="docProps/Core.XML"');
  }
  if (!rootRels.includes('docProps/app.xml')) {
    rootRels = rootRels.replace(
      '</Relationships>',
      `<Relationship Id="rIdApp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`,
    );
  }
  if (!rootRels.includes('docProps/custom.xml')) {
    rootRels = rootRels.replace(
      '</Relationships>',
      `<Relationship Id="rIdCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>`,
    );
  }
  if (!rootRels.includes('docProps/thumbnail.jpeg')) {
    rootRels = rootRels.replace(
      '</Relationships>',
      `<Relationship Id="rIdThumb" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" Target="docProps/thumbnail.jpeg"/></Relationships>`,
    );
  }
  z.file(rootRelsPath, rootRels);

  // Wire [Content_Types].xml
  let ct = await z.file('[Content_Types].xml')!.async('string');
  if (opts.uppercasePartNames) {
    ct = ct.replace(/PartName="\/docProps\/core\.xml"/i, 'PartName="/docProps/Core.XML"');
  }
  const extraTypes = [
    `<Override PartName="/${commentsPath}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>`,
    `<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>`,
    `<Override PartName="/word/commentsIds.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml"/>`,
    `<Override PartName="/word/commentsExtensible.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"/>`,
    `<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/>`,
    `<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>`,
    `<Override PartName="/customXml/itemProps2.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>`,
    `<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>`,
  ];
  if (!ct.includes('settings.xml')) {
    extraTypes.push(`<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`);
  }
  if (!ct.includes('docProps/app.xml')) {
    extraTypes.push(`<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>`);
  }
  if (!ct.includes('Extension="jpeg"')) {
    extraTypes.push(`<Default Extension="jpeg" ContentType="image/jpeg"/>`);
  }
  ct = ct.replace('</Types>', `${extraTypes.join('')}</Types>`);
  z.file('[Content_Types].xml', ct);

  // Remove old lowercase core.xml if uppercasePartNames is true
  if (opts.uppercasePartNames) {
    z.remove('docProps/core.xml');
  }

  return z.generateAsync({ type: 'uint8array' });
}
