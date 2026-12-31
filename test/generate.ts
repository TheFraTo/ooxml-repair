import * as docx from 'docx';
import ExcelJS from 'exceljs';
import PptxGenJSModule from 'pptxgenjs';
import { fixture } from './helpers.js';

const PptxGenJS = PptxGenJSModule as unknown as typeof PptxGenJSModule.default;
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';

/** Real files, made by the libraries people (and AI agents) use. */
export async function pptxgenjs(): Promise<Uint8Array> {
  const deck = new PptxGenJS();
  const first = deck.addSlide();
  first.addText('Title & <subtitle>', { x: 0.5, y: 0.5, w: 8, h: 1, color: '1F4E79', fontSize: 24, bold: true });
  first.addNotes('Notes');
  const second = deck.addSlide();
  second.addShape('rect', { x: 1, y: 1, w: 2, h: 1, fill: { color: 'FF0000', transparency: 50 } });
  second.addImage({ data: `image/png;base64,${PNG}`, x: 4, y: 1, w: 1, h: 1 });
  second.addTable([[{ text: 'A' }, { text: 'B' }], [{ text: '1' }, { text: '2' }]], { x: 1, y: 3, w: 6 });
  const third = deck.addSlide();
  third.addChart('bar', [{ name: 'Sales', labels: ['Q1', 'Q2'], values: [3, 5] }], { x: 1, y: 1, w: 6, h: 3 });
  third.addText([{ text: 'link', options: { hyperlink: { url: 'https://example.com/?a=1&b=2' } } }], { x: 1, y: 5, w: 3, h: 0.5 });
  return (await deck.write({ outputType: 'uint8array' })) as Uint8Array;
}

export async function exceljs(): Promise<Uint8Array> {
  const book = new ExcelJS.Workbook();
  book.created = book.modified = new Date(0);
  const sheet = book.addWorksheet('Data');
  sheet.columns = [{ header: 'Name', key: 'name', width: 20 }, { header: 'Amount', key: 'amount' }];
  sheet.addRow({ name: 'Ada & co', amount: 12.5 });
  sheet.addRow({ name: '<none>', amount: 7 });
  sheet.getCell('B4').value = { formula: 'SUM(B2:B3)', result: 19.5 };
  sheet.getCell('A1').font = { bold: true, color: { argb: 'FF1F4E79' } };
  sheet.getCell('A2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFEB9C' } };
  sheet.getCell('D1').value = { text: 'site', hyperlink: 'https://example.com/?a=1&b=2' };
  sheet.mergeCells('F1:G2');
  const image = book.addImage({ base64: PNG, extension: 'png' });
  sheet.addImage(image, 'H1:I3');
  book.addWorksheet('Second');
  return new Uint8Array(await book.xlsx.writeBuffer());
}

export async function docxjs(): Promise<Uint8Array> {
  const { Document, ExternalHyperlink, Header, HeadingLevel, ImageRun, Packer, Paragraph, Table, TableCell, TableRow, TextRun } = docx;
  const cell = (text: string) => new TableCell({ children: [new Paragraph(text)] });
  const document = new Document({
    creator: 'ooxml-repair tests',
    numbering: { config: [{ reference: 'list', levels: [{ level: 0, format: 'decimal', text: '%1.' }] }] },
    sections: [{
      headers: { default: new Header({ children: [new Paragraph('Header')] }) },
      children: [
        new Paragraph({ text: 'Report', heading: HeadingLevel.HEADING_1 }),
        new Paragraph({ children: [new TextRun({ text: 'Bold & <red>', bold: true, color: 'FF0000', size: 24 })] }),
        new Paragraph({ text: 'One', numbering: { reference: 'list', level: 0 } }),
        new Paragraph({ children: [new ExternalHyperlink({ link: 'https://example.com', children: [new TextRun('link')] })] }),
        new Table({ rows: [new TableRow({ children: [cell('A'), cell('B')] }), new TableRow({ children: [cell('1'), cell('2')] })] }),
        new Paragraph({ children: [new ImageRun({ type: 'png', data: Buffer.from(PNG, 'base64'), transformation: { width: 20, height: 20 } })] }),
      ],
    }],
  });
  return new Uint8Array(await Packer.toBuffer(document));
}

export const SOURCES: Record<string, () => Promise<Uint8Array>> = {
  'pptxgenjs.pptx': pptxgenjs,
  'exceljs.xlsx': exceljs,
  'docx.docx': docxjs,
  'python-pptx.pptx': async () => fixture('python-pptx.pptx'),
  'openpyxl.xlsx': async () => fixture('openpyxl.xlsx'),
  'python-docx.docx': async () => fixture('python-docx.docx'),
};

const cache = new Map<string, Promise<Uint8Array>>();
export function source(name: string): Promise<Uint8Array> {
  if (!cache.has(name)) cache.set(name, SOURCES[name]!());
  return cache.get(name)!;
}
