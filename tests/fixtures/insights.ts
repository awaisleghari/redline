/**
 * Two versions of an invented contract in which everything the Insights view looks for has happened: figures of each
 * sort changed, a definition changed, added and deleted, and references broken by a clause that went.
 */
import { Document, Packer, Paragraph } from 'docx';
import { PDFDocument, StandardFonts } from 'pdf-lib';

const filler = (n: number): string[] =>
  Array.from({ length: 6 }, (_, i) => `The parties record that matter ${n} point ${i + 1} is dealt with in good faith, that nothing in it limits the remainder of this Agreement, and that each of them has taken its own advice on it before signing.`);

export const ORIGINAL = [
  'SERVICES AGREEMENT',
  '1. Definitions',
  '“Business Day” means a day other than a Saturday, a Sunday or a public holiday in Toronto.',
  '“Confidential Information” means all information disclosed in writing and marked as confidential.',
  '“Key Person” means the individual named as project lead in Schedule A.',
  '2. Payment',
  'The Client will pay a fee of $50,000 within 30 days after receiving an invoice.',
  'Overdue amounts bear interest at 5% per year.',
  ...filler(2),
  '3. Key Person',
  'The Provider will keep the Key Person on the project.',
  ...filler(3),
  '4. Confidentiality',
  'Each party will protect Confidential Information with reasonable care.',
  ...filler(4),
  '5. Liability',
  'Subject to Section 6, the liability of the Provider is limited to $1,000,000.',
  ...filler(5),
  '6. Indemnity',
  'The Provider will indemnify the Client against claims about the Key Person or a breach of Confidential Information.',
  ...filler(6),
  '7. Term',
  'This Agreement ends on 31 December 2026. A notice is given on a Business Day.',
];

export const MODIFIED = ORIGINAL.filter((line) => !line.startsWith('“Key Person”') && !line.startsWith('6. ') && !line.startsWith('The Provider will indemnify') && !filler(6).includes(line)).map((line) =>
  line
    .replace('in writing and marked as confidential', 'by one party to the other in any form')
    .replace('$50,000', '$75,000')
    .replace('30 days', '45 days')
    .replace('5% per year', '7.5% per year')
    .replace('31 December 2026', '30 June 2027')
    .replace('7. Term', '6. Term'),
);
MODIFIED.splice(4, 0, '“Service Credit” means an amount credited to the Client under Schedule B.');

export const asWord = (lines: readonly string[]): Promise<Uint8Array> =>
  Packer.toBuffer(new Document({ sections: [{ children: lines.map((line) => new Paragraph({ text: line, spacing: { after: 200 } })) }] })).then((buffer) => new Uint8Array(buffer));

export async function asPdf(lines: readonly string[]): Promise<Uint8Array> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.TimesRoman);
  let page = pdf.addPage([612, 792]);
  let y = 720;
  for (const line of lines) {
    const rows: string[] = [];
    let row = '';
    for (const word of line.split(' ')) {
      if (font.widthOfTextAtSize(`${row} ${word}`, 11) > 460) { rows.push(row); row = word; } else row = row ? `${row} ${word}` : word;
    }
    rows.push(row);
    if (y - rows.length * 14 < 72) { page = pdf.addPage([612, 792]); y = 720; }
    for (const text of rows) { page.drawText(text, { x: 72, y, size: 11, font }); y -= 14; }
    y -= 12;
  }
  return pdf.save();
}
