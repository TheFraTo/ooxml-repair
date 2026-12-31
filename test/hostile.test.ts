import { describe, expect, test } from 'vitest';
import { diagnose, repair } from '../src/index.js';
import { damage, fixture, swap, unzip, type Files } from './helpers.js';

/*
 * Small files built to cost much. The bounds are generous: what they tell
 * apart is work that grows with the file from work that grows with its square.
 */
const N = 40_000;
const SECONDS = 12;
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SLIDE = 'ppt/slides/slide2.xml';

const CASES: [string, string, (f: Files) => void][] = [
  ['relationships with one id', 'python-docx.docx', (f) => swap(f, 'word/_rels/document.xml.rels', '</Relationships>',
    `${Array.from({ length: N }, (_, i) => `<Relationship Id="rId1" Type="${R}/hyperlink" Target="https://example.com/${i}" TargetMode="External"/>`).join('')}</Relationships>`)],
  ['relationships to parts that do not exist', 'python-docx.docx', (f) => {
    for (let i = 0; i < 5000; i++) f[`word/x${i}.txt`] = '';
    swap(f, 'word/_rels/document.xml.rels', '</Relationships>',
      `${Array.from({ length: N }, (_, i) => `<Relationship Id="x${i}" Type="${R}/image" Target="gone${i}.png"/>`).join('')}</Relationships>`);
  }],
  ['sheets with one name and one id', 'openpyxl.xlsx', (f) => swap(f, 'xl/workbook.xml', /<sheets>.*<\/sheets>/s,
    `<sheets>${`<sheet xmlns:r="${R}" name="A" sheetId="1" r:id="rId1"/>`.repeat(N)}</sheets>`)],
  ['sheets to rename in many formulas', 'openpyxl.xlsx', (f) => {
    swap(f, 'xl/workbook.xml', /<sheets>.*<\/sheets>/s,
      `<sheets>${Array.from({ length: 5000 }, (_, i) => `<sheet xmlns:r="${R}" name="A:${i}" sheetId="${i + 1}" r:id="rId1"/>`).join('')}</sheets>`);
    swap(f, 'xl/worksheets/sheet1.xml', /<sheetData>.*<\/sheetData>/s,
      `<sheetData>${Array.from({ length: N }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><f>'A:1'!B1</f></c></row>`).join('')}</sheetData>`);
  }],
  ['prefixes that are not declared', 'docx', (f) => swap(f, 'word/document.xml', '<w:body>',
    `<w:body xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="${Array.from({ length: N }, (_, i) => `q${i}`).join(' ')}">`)],
  ['relationship ids to rename', 'python-docx.docx', (f) => {
    swap(f, 'word/_rels/document.xml.rels', '</Relationships>',
      `${Array.from({ length: N / 4 }, (_, i) => `<Relationship Id="${i}" Type="${R}/hyperlink" Target="https://example.com/${i}" TargetMode="External"/>`).join('')}</Relationships>`);
    swap(f, 'word/document.xml', '<w:body>', `<w:body>${'<w:p/>'.repeat(4 * N)}`);
  }],
  ['sheets without a relationship', 'openpyxl.xlsx', (f) => swap(f, 'xl/workbook.xml', '</sheets>',
    `${Array.from({ length: N }, (_, i) => `<sheet xmlns:r="${R}" name="s${i}" sheetId="${i + 5}" r:id="q${i}"/>`).join('')}</sheets>`)],
  ['a table without a grid', 'python-pptx.pptx', (f) => swap(f, SLIDE, '</p:spTree>', `<a:tbl><a:tblGrid/><a:tr h="1">${'<a:tc/>'.repeat(N)}</a:tr></a:tbl></p:spTree>`)],
  ['parts that all lack a relationship', 'python-docx.docx', (f) => {
    for (let i = 0; i < 3000; i++) f[`word/x/header${i}.xml`] = `<w:x xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"><w:headerReference r:id="q"/></w:x>`;
  }],
  ['one long text in many table headers', 'openpyxl.xlsx', (f) => {
    const columns = Array.from({ length: 800 }, (_, i) => (i < 26 ? '' : i < 702 ? String.fromCharCode(64 + Math.floor(i / 26)) : `A${String.fromCharCode(65 + Math.floor((i - 702) / 26))}`) + String.fromCharCode(65 + (i % 26)));
    f['xl/sharedStrings.xml'] = `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>${'z'.repeat(200_000)}</t></si></sst>`;
    swap(f, 'xl/_rels/workbook.xml.rels', '</Relationships>', `<Relationship Id="rS" Type="${R}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`);
    swap(f, 'xl/worksheets/sheet1.xml', /<row r="1">.*?<\/row>/, `<row r="1">${columns.map((c) => `<c r="${c}1" t="s"><v>0</v></c>`).join('')}</row>`);
    swap(f, 'xl/tables/table1.xml', /ref="A1:C4"/g, `ref="A1:${columns.at(-1)}4"`);
    swap(f, 'xl/tables/table1.xml', /<tableColumns.*<\/tableColumns>/, `<tableColumns count="800">${columns.map((c, i) => `<tableColumn id="${i + 1}" name="${c}"/>`).join('')}</tableColumns>`);
  }],
  ['bytes that are not UTF-8', 'python-docx.docx', (f) => { f['customXml/item1.xml'] = Buffer.concat([Buffer.from('<a>'), Buffer.alloc(4_000_000, Buffer.from([0xc3, 0x20])), Buffer.from('</a>')]); }],
  ['long digits that are no number', 'openpyxl.xlsx', (f) => swap(f, 'xl/worksheets/sheet1.xml', '<v>12</v>', `<v>${'1'.repeat(200_000)}x</v>`)],
  ['long digits in an attribute', 'openpyxl.xlsx', (f) => swap(f, 'xl/worksheets/sheet1.xml', '<sheetData>', `<cols><col min="1" max="1" width="${'1'.repeat(200_000)}x"/></cols><sheetData>`)],
  ['long digits in a chart', 'python-pptx.pptx', (f) => swap(f, 'ppt/charts/chart1.xml', '<c:v>19.2</c:v>', `<c:v>${'1'.repeat(200_000)}x</c:v>`)],
  ['a sheet name of quotes', 'openpyxl.xlsx', (f) => swap(f, 'xl/workbook.xml', 'name="Sales"', `name="x${"'".repeat(300_000)}x"`)],
  ['a colour of spaces', 'python-docx.docx', (f) => swap(f, 'word/document.xml', '<w:body>', `<w:body><w:p><w:r><w:rPr><w:color w:val="rgb(1${'&#32;'.repeat(300_000)}x"/></w:rPr></w:r></w:p>`)],
  ['formulas of quotes', 'openpyxl.xlsx', (f) => {
    swap(f, 'xl/workbook.xml', 'name="Sales"', 'name="A:B"');
    swap(f, 'xl/worksheets/sheet1.xml', '<row r="4">', `${Array.from({ length: 100 }, (_, i) => `<c r="${String.fromCharCode(65 + (i % 26))}9"><f>${"'".repeat(32_000)}</f></c>`).join('')}<row r="4">`.replace(/^/, '<row r="3">').replace('<row r="4">', '</row><row r="4">'));
  }],
  ['siblings to remove', 'python-docx.docx', (f) => swap(f, 'word/document.xml', '<w:sectPr', `${'<w:tbl/>'.repeat(4 * N)}<w:p/><w:sectPr`)],
];

describe('the time a hostile file takes stays in proportion to its size', () => {
  test.each(CASES)('%s', (_name, from, edit) => {
    const bytes = damage(fixture(from === 'docx' ? 'python-docx.docx' : from), edit);
    const start = performance.now();
    const result = repair(bytes);
    expect((performance.now() - start) / 1000).toBeLessThan(SECONDS);
    expect(result.fixedCount).toBeGreaterThan(0);
  }, 600_000);

  test('elements with thousands of attributes are refused', () => {
    const attributes = Array.from({ length: 5000 }, (_, i) => `a${i}="1"`).join(' ');
    const bytes = damage(fixture('python-docx.docx'), (f) => swap(f, 'word/document.xml', '<w:body>', `<w:body ${attributes}>`));
    expect(diagnose(bytes)).toMatchObject({ readable: false, findings: [{ rule: 'too-complex' }] });
  });
});

describe('a small file cannot ask for a huge repair', () => {
  test('tables padded to their grid', () => {
    const cells = '<a:tc/>'.repeat(1000);
    const table = `<a:tbl><a:tblGrid/><a:tr h="1">${cells}</a:tr>${'<a:tr h="1"/>'.repeat(900)}</a:tbl>`;
    const bytes = damage(fixture('python-pptx.pptx'), (f) => swap(f, SLIDE, '</p:spTree>', `${table.repeat(20)}</p:spTree>`));
    const { output } = repair(bytes);
    expect(Object.values(unzip(output!)).reduce((sum, p) => sum + p.length, 0)).toBeLessThan(200_000_000);
  });

  test('a theme shared by many masters', () => {
    const bytes = damage(fixture('python-pptx.pptx'), (f) => {
      const master = 'ppt/slideMasters/slideMaster1.xml';
      const rels = 'ppt/slideMasters/_rels/slideMaster1.xml.rels';
      swap(f, 'ppt/theme/theme1.xml', '</a:theme>', `<!--${'x'.repeat(4_000_000)}--></a:theme>`);
      let more = '';
      for (let i = 2; i < 400; i++) {
        f[`ppt/slideMasters/slideMaster${i}.xml`] = f[master]!;
        f[`ppt/slideMasters/_rels/slideMaster${i}.xml.rels`] = f[rels]!;
        more += `<Relationship Id="m${i}" Type="${R}/slideMaster" Target="slideMasters/slideMaster${i}.xml"/>`;
      }
      swap(f, 'ppt/_rels/presentation.xml.rels', '</Relationships>', `${more}</Relationships>`);
    });
    const result = repair(bytes);
    expect(result).toMatchObject({ status: 'partial', remaining: expect.arrayContaining([expect.objectContaining({ rule: 'shared-theme', fix: null })]) });
    expect(Object.values(unzip(result.output!)).reduce((sum, p) => sum + p.length, 0)).toBeLessThan(200_000_000);
  });

  test('the relationships of a theme count too', () => {
    const bytes = damage(fixture('python-pptx.pptx'), (f) => {
      f['ppt/theme/_rels/theme1.xml.rels'] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><!--${'x'.repeat(1_000_000)}--></Relationships>`;
      let more = '';
      for (let i = 2; i < 150; i++) {
        f[`ppt/slideMasters/slideMaster${i}.xml`] = f['ppt/slideMasters/slideMaster1.xml']!;
        f[`ppt/slideMasters/_rels/slideMaster${i}.xml.rels`] = f['ppt/slideMasters/_rels/slideMaster1.xml.rels']!;
        more += `<Relationship Id="m${i}" Type="${R}/slideMaster" Target="slideMasters/slideMaster${i}.xml"/>`;
      }
      swap(f, 'ppt/_rels/presentation.xml.rels', '</Relationships>', `${more}</Relationships>`);
    });
    expect(Object.values(unzip(repair(bytes).output!)).reduce((sum, p) => sum + p.length, 0)).toBeLessThan(80_000_000);
  });

  test('long names and values are cut in messages and paths', () => {
    const long = 'n'.repeat(1_000_000);
    const bytes = damage(fixture('python-docx.docx'), (f) => {
      swap(f, 'word/_rels/document.xml.rels', '</Relationships>', `<Relationship Id="${long}" Type="${R}/hyperlink" Target="https://x/ ${long}" TargetMode="External"/></Relationships>`);
      swap(f, 'word/document.xml', '<w:sectPr', `<w:${long}><w:tbl/></w:${long}><w:sectPr`);
    });
    for (const finding of diagnose(bytes).findings) expect(JSON.stringify(finding).length).toBeLessThan(5000);
  });
});
