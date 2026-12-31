import { deflateRawSync } from 'node:zlib';
import { describe, expect, test } from 'vitest';
import { diagnose, repair, type RepairOptions } from '../src/index.js';
import { crc32 } from '../src/zip.js';
import { damage, fixture, swap, unzip, zipOf, type Files } from './helpers.js';

const WORD = 'python-docx.docx';
const EXCEL = 'openpyxl.xlsx';
const POWERPOINT = 'python-pptx.pptx';
const CT = '[Content_Types].xml';
const DOC = 'word/document.xml';
const BOOK = 'xl/workbook.xml';
const BOOK_RELS = 'xl/_rels/workbook.xml.rels';
const SHEET = 'xl/worksheets/sheet1.xml';
const SHEET2 = 'xl/worksheets/sheet2.xml';
const TABLE = 'xl/tables/table1.xml';
const PRES = 'ppt/presentation.xml';
const SLIDE = 'ppt/slides/slide2.xml';
const CHART = 'ppt/charts/chart1.xml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const HEADER = '<c r="B1" t="inlineStr"><is><t>Units</t></is></c>';

type Edit = (f: Files) => void;
const check = (from: string, edit: Edit) => diagnose(damage(fixture(from), edit));
const errors = (from: string, edit: Edit): string[] => check(from, edit).findings.filter((f) => f.severity === 'error').map((f) => `${f.rule}: ${f.message}`);
const fix = (from: string, edit: Edit, options?: RepairOptions) => {
  const result = repair(damage(fixture(from), edit), options);
  return { ...result, files: (result.output ? unzip(result.output) : {}) as Record<string, string> };
};
const relate = (f: Files, rels: string, type: string, target: string): void =>
  swap(f, rels, '</Relationships>', `<Relationship Id="rId900" Type="${type}" Target="${target}"/></Relationships>`);
const declare = (f: Files, part: string, type: string): void => swap(f, CT, '</Types>', `<Override PartName="/${part}" ContentType="${type}"/></Types>`);

describe('XML', () => {
  test('entities named like members of Object are text', () => {
    const { files, fixed } = fix(WORD, (f) => swap(f, DOC, '<w:t>A</w:t>', '<w:t>a &constructor; b &toString; c</w:t>'));
    expect(files[DOC]).toContain('a &amp;constructor; b &amp;toString; c');
    expect(fixed.map((f) => f.rule)).toEqual(['malformed-xml']);
  });

  test.each<[string, Edit]>([
    ['inside the document', (f) => swap(f, DOC, '<w:body>', '<w:body><?xml version="1.0"?>')],
    ['twice at the top', (f) => { f[DOC] = `<?xml version="1.0"?>\n${f[DOC] as string}`; }],
  ])('an XML declaration %s is left out', (_name, edit) => {
    const { files, status, fixed } = fix(WORD, edit);
    expect(status).toBe('repaired');
    expect(fixed.every((f) => f.fix!.lossless)).toBe(true);
    expect(files[DOC]!.match(/<\?xml/g)).toHaveLength(1);
  });

  test('"]]>" in text is escaped', () => {
    const { files, status } = fix(WORD, (f) => swap(f, DOC, '<w:t>A</w:t>', '<w:t>a]]>b</w:t>'));
    expect(status).toBe('repaired');
    expect(files[DOC]).toContain('a]]&gt;b');
  });

  test('losslessOnly writes nothing when reading the XML already lost something', () => {
    const result = fix(WORD, (f) => {
      swap(f, DOC, '<w:t>A</w:t>', '<w:t>R&D</w:t>');
      swap(f, DOC, '<w:t>B</w:t>', '<w:t w:x="1" w:x="KEEP">B</w:t>');
    }, { losslessOnly: true });
    expect(result).toMatchObject({ status: 'unrepairable', output: null, fixed: [] });
    expect(result.remaining.some((f) => f.fix && !f.fix.lossless)).toBe(true);
    expect(result.notes.join(' ')).toMatch(/lossless/i);
  });
});

describe('content types and relationships', () => {
  test('the comments of PowerPoint 365 keep their type', () => {
    const part = 'ppt/comments/modernComment_100_0.xml';
    expect(errors(POWERPOINT, (f) => {
      f[part] = '<p188:cmLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"/>';
      relate(f, 'ppt/slides/_rels/slide2.xml.rels', 'http://schemas.microsoft.com/office/2018/10/relationships/comments', '../comments/modernComment_100_0.xml');
      declare(f, part, 'application/vnd.ms-powerpoint.comments+xml');
    })).toEqual([]);
  });

  test('a workbook with macros is declared as one', () => {
    const { files } = fix(EXCEL, (f) => {
      delete f[CT];
      f['xl/vbaProject.bin'] = 'vba';
      relate(f, BOOK_RELS, 'http://schemas.microsoft.com/office/2006/relationships/vbaProject', 'vbaProject.bin');
    });
    expect(files[CT]).toContain('application/vnd.ms-excel.sheet.macroEnabled.main+xml');
    expect(files[CT]).toContain('application/vnd.ms-office.vbaProject');
    expect(files[CT]).not.toContain('oleObject');
  });

  test('the styles of the glossary do not stand in for those of the document', () => {
    const { files } = fix(WORD, (f) => { f['word/glossary/styles.xml'] = `<w:styles ${W}/>`; delete f['word/styles.xml']; });
    expect(files['word/_rels/document.xml.rels']).not.toContain('glossary');
  });

  test('shared strings that nothing points to are found again', () => {
    const { files, status, fixed } = fix(EXCEL, (f) => {
      f['xl/sharedStrings.xml'] = `<sst xmlns="${X}" count="1" uniqueCount="1"><si><t>Precious</t></si></sst>`;
      declare(f, 'xl/sharedStrings.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml');
      swap(f, SHEET, /<c r="E2".*?<\/c>/, '<c r="E2" t="s"><v>0</v></c>');
    });
    expect(status).toBe('repaired');
    expect(fixed.map((f) => [f.rule, f.fix!.lossless])).toEqual([['missing-relationship', true]]);
    expect(files[SHEET]).toContain('<c r="E2" t="s"><v>0</v></c>');
    expect(files[BOOK_RELS]).toContain('sharedStrings.xml');
  });

  test('footnotes that nothing points to are found again', () => {
    const { files, status } = fix(WORD, (f) => {
      f['word/footnotes.xml'] = `<w:footnotes ${W}><w:footnote w:id="1"><w:p/></w:footnote></w:footnotes>`;
      swap(f, DOC, '<w:t>A</w:t>', '<w:t>A</w:t></w:r><w:r><w:footnoteReference w:id="1"/>');
    });
    expect(status).toBe('repaired');
    expect(files[DOC]).toContain('footnoteReference');
    expect(files['word/_rels/document.xml.rels']).toContain('footnotes.xml');
  });
});

describe('content that Office writes is not an error', () => {
  test('footnotes of the glossary', () => {
    expect(errors(WORD, (f) => {
      f['word/glossary/document.xml'] = `<w:glossaryDocument ${W}><w:docParts><w:docPart><w:docPartPr><w:name w:val="x"/></w:docPartPr><w:docPartBody><w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`;
      f['word/glossary/footnotes.xml'] = `<w:footnotes ${W}><w:footnote w:id="1"><w:p/></w:footnote></w:footnotes>`;
      f['word/glossary/_rels/document.xml.rels'] = `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`;
      relate(f, 'word/_rels/document.xml.rels', `${R}/glossaryDocument`, 'glossary/document.xml');
      declare(f, 'word/glossary/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml');
      declare(f, 'word/glossary/footnotes.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml');
    })).toEqual([]);
  });

  test('#N/A in a chart', () => {
    expect(errors(POWERPOINT, (f) => swap(f, CHART, '<c:v>19.2</c:v>', '<c:v>#N/A</c:v>'))).toEqual([]);
  });

  test('a line break in a table header, escaped in one of two ways', () => {
    expect(errors(EXCEL, (f) => {
      swap(f, SHEET, '<t>Units</t>', '<t>a_x000D_\nb</t>');
      swap(f, TABLE, 'name="Units"', 'name="a_x000d__x000a_b"');
    })).toEqual([]);
  });
});

describe('workbooks', () => {
  const other: Edit = (f) => {
    f['xl/tables/table2.xml'] = `<table xmlns="${X}" id="9" name="Other" displayName="Other" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns count="2"><tableColumn id="1" name="Units"/><tableColumn id="2" name="K"/></tableColumns></table>`;
    f['xl/worksheets/_rels/sheet2.xml.rels'] = `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/table" Target="/xl/tables/table2.xml"/></Relationships>`;
    declare(f, 'xl/tables/table2.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml');
    f[SHEET2] = `<worksheet xmlns="${X}" xmlns:r="${R}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Units</t></is></c><c r="B1" t="inlineStr"><is><t>K</t></is></c></row>` +
      '<row r="5"><c r="D5"><f>SUM(Other[Units])+SUM(SalesTable[Units])+SUM(SalesTable[[#Totals],[Units]:[Price]])&amp;"SalesTable[Units]"</f></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>';
  };

  test('a renamed column is renamed in the formulas of its own table only', () => {
    const { files, status } = fix(EXCEL, (f) => { other(f); swap(f, SHEET, '<t>Units</t>', '<t>Qty</t>'); });
    expect(status).toBe('repaired');
    expect(files[SHEET2]).toContain('SUM(Other[Units])+SUM(SalesTable[Qty])+SUM(SalesTable[[#Totals],[Qty]:[Price]])&amp;"SalesTable[Units]"');
  });

  test('a column named like an external workbook leaves the links alone', () => {
    const { files } = fix(EXCEL, (f) => { swap(f, TABLE, 'name="Units"', 'name="1"'); swap(f, SHEET, 'SUM(B2:B4)', '[1]Sheet1!A1'); });
    expect(files[SHEET]).toContain('<f>[1]Sheet1!A1</f>');
  });

  test('sheets are renamed in formulas, not in their texts', () => {
    const { files } = fix(EXCEL, (f) => { swap(f, BOOK, 'name="Sales"', 'name="A:1"'); swap(f, SHEET, 'SUM(B2:B4)', `"it's 'A:1'!B1"&amp;'A:1'!B1`); });
    expect(files[SHEET]).toContain(`<f>"it's 'A:1'!B1"&amp;'A-1'!B1</f>`);
  });

  test('a header cell with a formula takes the name of the column, and the loss is announced', () => {
    const { files, fixed } = fix(EXCEL, (f) => { swap(f, SHEET, HEADER, '<c r="B1" s="2"><f>TODAY()</f><v>45000</v></c>'); swap(f, TABLE, 'name="Units"', 'name="2023-03-15"'); });
    expect(files[TABLE]).toContain('name="2023-03-15"');
    expect(files[SHEET]).toMatch(/<c r="B1"[^>]*><is><t>2023-03-15<\/t>/);
    expect(fixed.filter((f) => f.rule === 'table-header-mismatch').map((f) => f.fix!.lossless)).toEqual([false]);
  });

  test('a table on a sheet without cells is reported, not repaired', () => {
    expect(fix(EXCEL, (f) => swap(f, SHEET, /<sheetData>.*<\/sheetData>/s, '')).remaining.map((f) => f.rule)).not.toContain('internal-error');
  });

  test('names and tabs follow when a sheet is removed', () => {
    const { files, status } = fix(EXCEL, (f) => {
      swap(f, BOOK, '<definedNames/>', `<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">Sales!$A$1</definedName><definedName name="_xlnm.Print_Area" localSheetId="1">'Other sheet'!$A$1</definedName></definedNames>`);
      swap(f, BOOK, 'activeTab="0"', 'activeTab="1"');
      swap(f, BOOK_RELS, '/xl/worksheets/sheet1.xml', '/xl/worksheets/gone.xml');
      delete f[SHEET];
    });
    expect(status).toBe('repaired');
    expect(files[BOOK]!.match(/<definedName .*?<\/definedName>/g)).toEqual([`<definedName name="_xlnm.Print_Area" localSheetId="0">'Other sheet'!$A$1</definedName>`]);
    expect(files[BOOK]).toContain('activeTab="0"');
  });

  test('the last sheet is never removed', () => {
    const result = fix(EXCEL, (f) => {
      f[BOOK_RELS] = (f[BOOK_RELS] as string).replace('sheet1.xml', 'gone1.xml').replace('sheet2.xml', 'gone2.xml');
      delete f[SHEET];
      delete f[SHEET2];
    });
    expect(result.status).not.toBe('repaired');
    if (result.output) expect(result.files[BOOK]).toContain('<sheet ');
  });

  test('merging rows with different settings loses something', () => {
    const report = check(EXCEL, (f) => swap(f, SHEET, '<row r="3">', '<row r="2" ht="60" hidden="1"><c r="D2"><v>1</v></c></row><row r="3">'));
    expect(report.findings.find((f) => f.rule === 'cell-order')!.fix!.lossless).toBe(false);
  });

  test.each([['1,234', false], ['12,5', true]])('the width "%s": lossless is %s', (width, lossless) => {
    const report = check(EXCEL, (f) => swap(f, SHEET, '<sheetData>', `<cols><col min="1" max="1" width="${width}"/></cols><sheetData>`));
    expect(report.findings.find((f) => f.rule === 'invalid-number')!.fix!.lossless).toBe(lossless);
  });
});

test('data that does not match its checksum is reported in any part', () => {
  const parts = Object.entries(unzip(fixture(WORD)));
  const big = Buffer.alloc(3_000_000);
  const bytes = zipOf(parts, { raw: { 'word/media/big.png': { packed: deflateRawSync(big), size: 10 } } });
  expect(crc32(big)).not.toBe(0);
  expect(diagnose(bytes)).toMatchObject({ ok: false, findings: expect.arrayContaining([expect.objectContaining({ rule: 'damaged-entry', part: 'word/media/big.png', fix: null })]) });
});

describe('nothing in a file makes the tool crash', () => {
  test.each<[string, string, Edit]>([
    ['a root element that would be removed', WORD, (f) => { f['customXml/item1.xml'] = `<sheet xmlns:r="${R}" r:id="x"/>`; }],
    ['an element named "constructor" with a relationship', WORD, (f) => { f['customXml/item1.xml'] = `<a><constructor xmlns:r="${R}" r:id="x"/></a>`; }],
    ['an extension named like a member of Object', WORD, (f) => { f['word/a.constructor'] = 'x'; }],
    ['an empty presentation', POWERPOINT, (f) => { f[PRES] = ''; swap(f, 'ppt/notesMasters/_rels/notesMaster1.xml.rels', 'theme2.xml', 'theme1.xml'); }],
    ['a table without cells around it', EXCEL, (f) => swap(f, SHEET, /<sheetData>.*<\/sheetData>/s, '')],
    ['a line separator in a part name', POWERPOINT, (f) => {
      f['ppt/theme/the\u2028me1.xml'] = f['ppt/theme/theme1.xml']!;
      delete f['ppt/theme/theme1.xml'];
      for (const k of Object.keys(f)) if (k.endsWith('.rels') || k === CT) f[k] = (f[k] as string).replace('theme1.xml', 'the\u2028me1.xml');
      swap(f, 'ppt/notesMasters/_rels/notesMaster1.xml.rels', 'theme2.xml', 'the\u2028me1.xml');
    }],
    ['200,000 layouts', POWERPOINT, (f) => swap(f, 'ppt/slideMasters/slideMaster1.xml', '</p:sldLayoutIdLst>', `${'<p:sldLayoutId/>'.repeat(200_000)}</p:sldLayoutIdLst>`)],
    ['a huge value that would be copied', POWERPOINT, (f) => swap(f, SLIDE, '</p:spTree>',
      `<a:tbl><a:tblGrid><a:gridCol w="${'0'.repeat(1_000_000)}1"/></a:tblGrid><a:tr h="1">${'<a:tc/>'.repeat(600)}</a:tr></a:tbl></p:spTree>`)],
  ])('%s', (_name, from, edit) => {
    const bytes = damage(fixture(from), edit);
    expect(diagnose(bytes).findings.map((f) => f.rule)).not.toContain('internal-error');
    const result = repair(bytes);
    expect([...result.fixed, ...result.remaining].map((f) => f.rule)).not.toContain('internal-error');
  }, 60_000);

  test('a very long part name that is not UTF-8', () => {
    const long = 'q'.repeat(40_000);
    const bytes = Buffer.from(damage(fixture(WORD), (f) => { f[`word/${long}.png`] = 'x'; swap(f, DOC, '<w:body>', '<w:body><w:tbl/>'); }));
    for (let at = bytes.indexOf(long); at >= 0; at = bytes.indexOf(long)) bytes.fill(0xff, at, at + long.length);
    expect(repair(bytes)).toMatchObject({ status: 'repaired', fixed: expect.arrayContaining([expect.objectContaining({ rule: 'unsafe-part-name' })]) });
  });

  test('an error nobody foresaw becomes a finding', () => {
    const hostile = { get byteLength(): number { throw new Error('boom'); } } as unknown as Uint8Array;
    expect(diagnose(hostile)).toMatchObject({ ok: false, readable: false, findings: [{ rule: 'internal-error', fix: null }] });
    expect(repair(hostile)).toMatchObject({ status: 'unrepairable', output: null, remaining: [{ rule: 'internal-error' }] });
  });
});
