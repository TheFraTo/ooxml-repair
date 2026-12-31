import { describe, expect, test } from 'vitest';
import { diagnose, repair } from '../src/index.js';
import { SOURCES, source } from './generate.js';
import { damage, swap, unzip, zipOf, type Files } from './helpers.js';
import { sdkErrors } from './oracle.js';

type Case = {
  name: string;
  from: keyof typeof SOURCES & string;
  rule: string;
  edit: (files: Files) => void;
  /** True when the repair may not lose anything. */
  lossless: boolean;
  check?: (files: Files) => void;
};

const str = (files: Files, part: string): string => {
  const v = files[part];
  if (typeof v !== 'string') throw new Error(`no such part: ${part}`);
  return v;
};
const CT = '[Content_Types].xml';
const DOC = 'word/document.xml';
const SHEET = 'xl/worksheets/sheet1.xml';
const PRES = 'ppt/presentation.xml';
const SLIDE = 'ppt/slides/slide2.xml';

const CASES: Case[] = [
  // --- Package ---
  { name: 'a part that falls back to plain XML', from: 'python-docx.docx', rule: 'wrong-content-type', lossless: true,
    edit: (f) => swap(f, CT, /<Override PartName="\/word\/styles.xml"[^>]*>/, ''),
    check: (f) => expect(str(f, CT)).toContain('wordprocessingml.styles+xml') },
  { name: 'an image without a content type', from: 'python-pptx.pptx', rule: 'missing-content-type', lossless: true,
    edit: (f) => swap(f, CT, /<Default Extension="png"[^>]*>/, ''),
    check: (f) => expect(str(f, CT)).toContain('image/png') },
  { name: 'no [Content_Types].xml at all', from: 'openpyxl.xlsx', rule: 'missing-content-type', lossless: true,
    edit: (f) => { delete f[CT]; },
    check: (f) => expect(str(f, CT)).toContain('spreadsheetml.sheet.main+xml') },
  { name: 'a main part declared as plain XML', from: 'openpyxl.xlsx', rule: 'wrong-content-type', lossless: true,
    edit: (f) => swap(f, CT, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/xml') },
  { name: 'a content type for a part that does not exist', from: 'python-pptx.pptx', rule: 'dangling-content-type', lossless: true,
    edit: (f) => swap(f, CT, '</Types>', '<Override PartName="/ppt/slides/slide99.xml" ContentType="application/xml"/></Types>'),
    check: (f) => expect(str(f, CT)).not.toContain('slide99') },
  { name: 'a content type declared twice', from: 'python-docx.docx', rule: 'duplicate-content-type', lossless: true,
    edit: (f) => swap(f, CT, '</Types>', '<Default Extension="XML" ContentType="application/xml"/></Types>') },
  { name: 'no package relationships', from: 'python-docx.docx', rule: 'missing-main-relationship', lossless: true,
    edit: (f) => { delete f['_rels/.rels']; },
    check: (f) => expect(str(f, '_rels/.rels')).toContain('word/document.xml') },
  { name: 'a picture whose file is gone', from: 'python-pptx.pptx', rule: 'missing-relationship-target', lossless: false,
    edit: (f) => { delete f['ppt/media/image1.png']; },
    check: (f) => { expect(str(f, SLIDE)).not.toContain('r:embed'); expect(str(f, SLIDE)).toContain('<p:pic>'); } },
  { name: 'a target written from the package root', from: 'python-pptx.pptx', rule: 'missing-relationship-target', lossless: true,
    edit: (f) => swap(f, 'ppt/slides/_rels/slide2.xml.rels', '../media/image1.png', 'ppt/media/image1.png'),
    check: (f) => expect(str(f, SLIDE)).toContain('r:embed') },
  { name: 'a slide that uses an undefined relationship', from: 'python-pptx.pptx', rule: 'missing-relationship', lossless: true,
    edit: (f) => swap(f, PRES, /(<p:sldId [^>]*r:id=")[^"]*/, '$1rId999'),
    check: (f) => { expect(str(f, PRES)).not.toContain('rId999'); expect(str(f, PRES).match(/<p:sldId /g)).toHaveLength(3); } },
  { name: 'a hyperlink that uses an undefined relationship', from: 'docx.docx', rule: 'missing-relationship', lossless: false,
    edit: (f) => swap(f, DOC, /(<w:hyperlink [^>]*r:id=")[^"]*/, '$1nope'),
    check: (f) => expect(str(f, DOC)).toContain('>link<') },
  { name: 'two relationships with one id', from: 'python-docx.docx', rule: 'duplicate-relationship-id', lossless: true,
    edit: (f) => swap(f, 'word/_rels/document.xml.rels', '</Relationships>',
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/></Relationships>') },
  { name: 'a relationship id that starts with a digit', from: 'docx.docx', rule: 'invalid-relationship-id', lossless: true,
    edit: (f) => {
      const id = /<w:hyperlink [^>]*r:id="([^"]*)/.exec(str(f, DOC))![1]!;
      swap(f, DOC, `r:id="${id}"`, 'r:id="1 bad"');
      swap(f, 'word/_rels/document.xml.rels', `Id="${id}"`, 'Id="1 bad"');
    },
    check: (f) => expect(str(f, DOC)).toMatch(/<w:hyperlink [^>]*r:id="[^"\s]+"/) },
  { name: 'a web link not marked as external', from: 'openpyxl.xlsx', rule: 'external-target-mode', lossless: true,
    edit: (f) => swap(f, 'xl/worksheets/_rels/sheet1.xml.rels', ' TargetMode="External"', ''),
    check: (f) => expect(str(f, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain('TargetMode="External"') },
  { name: 'a web link with a space', from: 'docx.docx', rule: 'invalid-target-uri', lossless: true,
    edit: (f) => swap(f, 'word/_rels/document.xml.rels', 'https://example.com', 'https://example.com/my file.pdf'),
    check: (f) => expect(str(f, 'word/_rels/document.xml.rels')).toContain('my%20file.pdf') },

  // --- XML ---
  { name: 'unescaped ampersands', from: 'python-docx.docx', rule: 'malformed-xml', lossless: true,
    edit: (f) => swap(f, DOC, 'Plain, ', 'R&D, '),
    check: (f) => expect(str(f, DOC)).toContain('R&amp;D, ') },
  { name: 'control characters', from: 'exceljs.xlsx', rule: 'malformed-xml', lossless: true,
    edit: (f) => swap(f, 'xl/sharedStrings.xml', 'Ada', 'Ada\u000b') },
  { name: 'HTML inside text', from: 'pptxgenjs.pptx', rule: 'malformed-xml', lossless: true,
    edit: (f) => swap(f, 'ppt/slides/slide1.xml', 'Title', '<b>Title</b>'),
    check: (f) => expect(str(f, 'ppt/slides/slide1.xml')).toContain('&lt;b&gt;Title&lt;/b&gt;') },
  { name: 'a truncated part', from: 'python-docx.docx', rule: 'malformed-xml', lossless: false,
    edit: (f) => { const d = str(f, DOC); f[DOC] = d.slice(0, d.indexOf('First') + 5); },
    check: (f) => expect(str(f, DOC)).toContain('First') },
  { name: 'Latin-1 bytes in a UTF-8 part', from: 'python-docx.docx', rule: 'wrong-encoding', lossless: true,
    edit: (f) => { f[DOC] = Buffer.from(str(f, DOC).replace('Plain', 'Été'), 'latin1'); },
    check: (f) => expect(str(f, DOC)).toContain('Été, ') },
  { name: 'an XML declaration with a broken encoding', from: 'python-docx.docx', rule: 'wrong-encoding', lossless: true,
    edit: (f) => swap(f, DOC, /^<\?xml[^>]*>/, '<?xml version="1.0" encoding="x\'?>'),
    check: (f) => expect(str(f, DOC)).toMatch(/^<\?xml version="1.0" encoding="UTF-8"/) },
  { name: 'mc:Ignorable naming an undeclared prefix', from: 'docx.docx', rule: 'undeclared-ignorable', lossless: true,
    edit: (f) => swap(f, DOC, / xmlns:w14="[^"]*"/, ''),
    check: (f) => expect(str(f, DOC)).toContain('xmlns:w14=') },

  // --- Schema ---
  { name: 'run properties in the wrong order', from: 'docx.docx', rule: 'element-order', lossless: true,
    edit: (f) => swap(f, DOC, /<w:rPr>(<w:b\/>)(.*?)<\/w:rPr>/, '<w:rPr>$2$1</w:rPr>') },
  { name: 'w:num before w:abstractNum', from: 'docx.docx', rule: 'element-order', lossless: true,
    edit: (f) => swap(f, 'word/numbering.xml', /(<w:abstractNum .*<\/w:abstractNum>)(<w:num .*<\/w:num>)/s, '$2$1') },
  { name: 'worksheet children in the wrong order', from: 'openpyxl.xlsx', rule: 'element-order', lossless: true,
    edit: (f) => swap(f, SHEET, /(<mergeCells.*?<\/mergeCells>)(.*)(<\/worksheet>)/s, '$2$1$3') },
  { name: 'shape properties in the wrong order', from: 'python-pptx.pptx', rule: 'element-order', lossless: true,
    edit: (f) => swap(f, SLIDE, /(<a:prstGeom prst="roundRect">.*?<\/a:prstGeom>)(<a:solidFill>.*?<\/a:solidFill>)/s, '$2$1') },
  { name: 'one property given twice', from: 'python-docx.docx', rule: 'repeated-element', lossless: false,
    edit: (f) => swap(f, DOC, '<w:tblPr>', '<w:tblPr><w:jc w:val="left"/><w:jc w:val="center"/>'),
    check: (f) => { expect(str(f, DOC)).toContain('<w:jc w:val="center"/>'); expect(str(f, DOC)).not.toContain('<w:jc w:val="left"/>'); } },
  { name: 'a colour with a hash', from: 'python-pptx.pptx', rule: 'invalid-color', lossless: true,
    edit: (f) => swap(f, SLIDE, 'srgbClr val="1F4E79"', 'srgbClr val="#1f4e79"'),
    check: (f) => expect(str(f, SLIDE)).toContain('srgbClr val="1F4E79"') },
  { name: 'a three-digit colour', from: 'docx.docx', rule: 'invalid-color', lossless: true,
    edit: (f) => swap(f, DOC, 'w:color w:val="FF0000"', 'w:color w:val="#F00"'),
    check: (f) => expect(str(f, DOC)).toContain('w:color w:val="FF0000"') },
  { name: 'a colour name', from: 'python-pptx.pptx', rule: 'invalid-color', lossless: true,
    edit: (f) => swap(f, SLIDE, 'srgbClr val="1F4E79"', 'srgbClr val="Navy"'),
    check: (f) => expect(str(f, SLIDE)).toContain('srgbClr val="000080"') },
  { name: 'a colour with an alpha channel', from: 'python-pptx.pptx', rule: 'invalid-color', lossless: false,
    edit: (f) => swap(f, SLIDE, 'srgbClr val="1F4E79"', 'srgbClr val="1F4E7980"'),
    check: (f) => expect(str(f, SLIDE)).toMatch(/srgbClr val="1F4E79"><a:alpha val="50196"\/>/) },
  { name: 'an Excel colour without alpha', from: 'exceljs.xlsx', rule: 'invalid-color', lossless: true,
    edit: (f) => swap(f, 'xl/styles.xml', 'rgb="FF1F4E79"', 'rgb="#1F4E79"'),
    check: (f) => expect(str(f, 'xl/styles.xml')).toContain('rgb="FF1F4E79"') },
  { name: 'a hex colour used as a theme colour', from: 'python-pptx.pptx', rule: 'invalid-color', lossless: true,
    edit: (f) => swap(f, SLIDE, '<a:srgbClr val="1F4E79"/>', '<a:schemeClr val="1F4E79"/>'),
    check: (f) => expect(str(f, SLIDE)).toContain('<a:srgbClr val="1F4E79"/>') },
  { name: 'a position with decimals', from: 'python-pptx.pptx', rule: 'invalid-number', lossless: true,
    edit: (f) => swap(f, SLIDE, /<a:off x="914400"/, '<a:off x="914400.4999"'),
    check: (f) => expect(str(f, SLIDE)).toContain('<a:off x="914400"') },
  { name: 'a position that is NaN', from: 'python-pptx.pptx', rule: 'invalid-number', lossless: false,
    edit: (f) => swap(f, SLIDE, /<a:off x="914400"/, '<a:off x="NaN"') },
  { name: 'a font size in points', from: 'python-pptx.pptx', rule: 'invalid-number', lossless: true,
    edit: (f) => swap(f, SLIDE, 'sz="1800"', 'sz="18"'),
    check: (f) => expect(str(f, SLIDE)).toContain('sz="1800"') },
  { name: 'a half-point size with decimals', from: 'docx.docx', rule: 'invalid-number', lossless: true,
    edit: (f) => swap(f, DOC, '<w:sz w:val="24"/>', '<w:sz w:val="24.0"/>') },
  { name: 'a Python boolean', from: 'python-pptx.pptx', rule: 'invalid-boolean', lossless: true,
    edit: (f) => swap(f, SLIDE, 'sz="1800"', 'sz="1800" b="True"'),
    check: (f) => expect(str(f, SLIDE)).toContain('b="1"') },
  { name: 'a CSS alignment', from: 'python-pptx.pptx', rule: 'invalid-enum', lossless: true,
    edit: (f) => swap(f, SLIDE, '<a:r><a:t>Shapes', '<a:pPr algn="center"/><a:r><a:t>Shapes'),
    check: (f) => expect(str(f, SLIDE)).toContain('algn="ctr"') },
  { name: 'an unknown alignment', from: 'python-pptx.pptx', rule: 'invalid-enum', lossless: false,
    edit: (f) => swap(f, SLIDE, '<a:r><a:t>Shapes', '<a:pPr algn="sideways"/><a:r><a:t>Shapes'),
    check: (f) => expect(str(f, SLIDE)).not.toContain('sideways') },

  // --- Word ---
  { name: 'a table cell without a paragraph', from: 'docx.docx', rule: 'missing-paragraph', lossless: true,
    edit: (f) => swap(f, DOC, /<w:tc>((?:(?!<\/w:tc>).)*?)<w:p>.*?<\/w:p><\/w:tc>/s, '<w:tc>$1</w:tc>'),
    check: (f) => expect(str(f, DOC)).toContain('<w:p/></w:tc>') },
  { name: 'a table row without cells', from: 'python-docx.docx', rule: 'empty-table', lossless: true,
    edit: (f) => swap(f, DOC, '</w:tbl>', '<w:tr/></w:tbl>') },
  { name: 'drawings with one id', from: 'python-docx.docx', rule: 'duplicate-drawing-id', lossless: true,
    edit: (f) => swap(f, DOC, /(<w:p>(?:(?!<\/w:p>).)*<w:drawing>.*?<\/w:p>)/s, '$1$1') },
  { name: 'paragraph ids beyond the limit', from: 'python-docx.docx', rule: 'invalid-paragraph-id', lossless: true,
    edit: (f) => { swap(f, DOC, '<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '); swap(f, DOC, '<w:p>', '<w:p w14:paraId="FFFFFFFF">'); },
    check: (f) => expect(str(f, DOC)).not.toContain('FFFFFFFF') },
  { name: 'a footnote that does not exist', from: 'python-docx.docx', rule: 'missing-note', lossless: false,
    edit: (f) => swap(f, DOC, '</w:p>', '<w:r><w:footnoteReference w:id="9"/></w:r></w:p>'),
    check: (f) => expect(str(f, DOC)).not.toContain('footnoteReference') },

  // --- Excel ---
  { name: 'sheets with one id', from: 'openpyxl.xlsx', rule: 'duplicate-sheet-id', lossless: true,
    edit: (f) => swap(f, 'xl/workbook.xml', 'sheetId="2"', 'sheetId="1"') },
  { name: 'a sheet name with a slash and more than 31 characters', from: 'openpyxl.xlsx', rule: 'invalid-sheet-name', lossless: false,
    edit: (f) => {
      const name = 'Sales by region / quarter, 2026 edition';
      swap(f, 'xl/workbook.xml', 'name="Sales"', `name="${name}"`);
      swap(f, 'xl/worksheets/sheet2.xml', "'Sales'!B2", `'${name}'!B2`);
    },
    check: (f) => {
      const name = /<sheet [^>]*name="([^"]*)"/.exec(str(f, 'xl/workbook.xml'))![1]!;
      expect(name.length).toBeLessThanOrEqual(31);
      expect(str(f, 'xl/worksheets/sheet2.xml')).toContain(`'${name}'!B2`);
    } },
  { name: 'two sheets with one name', from: 'openpyxl.xlsx', rule: 'invalid-sheet-name', lossless: true,
    edit: (f) => swap(f, 'xl/workbook.xml', 'name="Other sheet"', 'name="SALES"') },
  { name: 'rows out of order', from: 'openpyxl.xlsx', rule: 'cell-order', lossless: true,
    edit: (f) => swap(f, SHEET, /(<row r="2".*?<\/row>)(<row r="3".*?<\/row>)/s, '$2$1'),
    check: (f) => expect(str(f, SHEET).indexOf('<row r="2"')).toBeLessThan(str(f, SHEET).indexOf('<row r="3"')) },
  { name: 'cells out of order', from: 'openpyxl.xlsx', rule: 'cell-order', lossless: true,
    edit: (f) => swap(f, SHEET, /(<c r="A3".*?<\/c>)(<c r="B3".*?<\/c>)/s, '$2$1') },
  { name: 'a number cell that holds NaN', from: 'exceljs.xlsx', rule: 'invalid-cell-value', lossless: true,
    edit: (f) => swap(f, SHEET, '<v>12.5</v>', '<v>NaN</v>'),
    check: (f) => expect(str(f, SHEET)).toMatch(/<c r="B2"[^>]*t="e"[^>]*><v>#NUM!<\/v>/) },
  { name: 'a number cell that holds text', from: 'exceljs.xlsx', rule: 'invalid-cell-value', lossless: true,
    edit: (f) => swap(f, SHEET, '<v>12.5</v>', '<v>n/a</v>'),
    check: (f) => expect(str(f, SHEET)).toMatch(/<c r="B2"[^>]*t="str"[^>]*><v>n\/a<\/v>/) },
  { name: 'a shared string that does not exist', from: 'exceljs.xlsx', rule: 'invalid-cell-value', lossless: false,
    edit: (f) => swap(f, SHEET, /t="s"><v>0<\/v>/, 't="s"><v>999</v>') },
  { name: 'a cell style that does not exist', from: 'exceljs.xlsx', rule: 'invalid-style-index', lossless: false,
    edit: (f) => swap(f, SHEET, /<c r="A1" s="\d+"/, '<c r="A1" s="77"') },
  { name: 'overlapping merged cells', from: 'exceljs.xlsx', rule: 'overlapping-merge', lossless: false,
    edit: (f) => swap(f, SHEET, '</mergeCells>', '<mergeCell ref="G2:H3"/></mergeCells>'),
    check: (f) => { expect(str(f, SHEET)).toContain('F1:G2'); expect(str(f, SHEET)).not.toContain('G2:H3'); } },
  { name: 'an empty list element', from: 'exceljs.xlsx', rule: 'empty-container', lossless: true,
    edit: (f) => swap(f, SHEET, /<mergeCells.*<\/mergeCells>/, '<mergeCells count="0"/>'),
    check: (f) => expect(str(f, SHEET)).not.toContain('mergeCells') },
  { name: 'a table column that does not match its header cell', from: 'openpyxl.xlsx', rule: 'table-header-mismatch', lossless: true,
    edit: (f) => { swap(f, 'xl/tables/table1.xml', 'name="Units"', 'name="Quantity"'); swap(f, SHEET, /<f>SUM\([^<]*/, '<f>SUM(SalesTable[Quantity])'); },
    check: (f) => { expect(str(f, 'xl/tables/table1.xml')).toContain('name="Units"'); expect(str(f, SHEET)).toContain('SalesTable[Units]'); } },
  { name: 'a table over an empty header row', from: 'openpyxl.xlsx', rule: 'table-header-mismatch', lossless: true,
    edit: (f) => swap(f, SHEET, /<row r="1".*?<\/row>/s, ''),
    check: (f) => expect(str(f, SHEET)).toMatch(/<sheetData><row r="1"><c r="A1" t="inlineStr">.*<c r="B1".*<c r="C1".*<row r="2"/s) },
  { name: 'two tables with one id and one name', from: 'openpyxl.xlsx', rule: 'duplicate-table', lossless: true,
    edit: (f) => {
      f['xl/tables/table2.xml'] = str(f, 'xl/tables/table1.xml').replace('ref="A1:C4"', 'ref="A10:C11"').replace('<autoFilter ref="A1:C4"', '<autoFilter ref="A10:C11"');
      swap(f, CT, '</Types>', '<Override PartName="/xl/tables/table2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>');
      f['xl/worksheets/_rels/sheet2.xml.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="/xl/tables/table2.xml"/></Relationships>';
      swap(f, 'xl/worksheets/sheet2.xml', '</worksheet>', '<tableParts xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" count="1"><tablePart r:id="rId1"/></tableParts></worksheet>');
      swap(f, 'xl/worksheets/sheet2.xml', '</sheetData>', '<row r="10"><c r="A10" t="inlineStr"><is><t>Region</t></is></c><c r="B10" t="inlineStr"><is><t>Units</t></is></c><c r="C10" t="inlineStr"><is><t>Price</t></is></c></row></sheetData>');
    } },
  { name: 'a formula that starts with an equals sign', from: 'openpyxl.xlsx', rule: 'formula-equals-sign', lossless: true,
    edit: (f) => swap(f, SHEET, '<f>SUM(', '<f>=SUM('),
    check: (f) => expect(str(f, SHEET)).toContain('<f>SUM(') },
  { name: 'a list validation longer than 255 characters', from: 'openpyxl.xlsx', rule: 'long-list-validation', lossless: false,
    edit: (f) => swap(f, SHEET, '"yes,no"', `"${'option,'.repeat(50)}"`) },
  { name: 'a cell text longer than Excel allows', from: 'exceljs.xlsx', rule: 'long-text', lossless: false,
    edit: (f) => swap(f, 'xl/sharedStrings.xml', 'Ada', 'x'.repeat(40_000)) },

  // --- PowerPoint ---
  { name: 'shapes with one id', from: 'python-pptx.pptx', rule: 'duplicate-shape-id', lossless: true,
    edit: (f) => swap(f, SLIDE, /<p:cNvPr id="3"/, '<p:cNvPr id="2"') },
  { name: 'slides with one id', from: 'python-pptx.pptx', rule: 'invalid-slide-id', lossless: true,
    edit: (f) => swap(f, PRES, '<p:sldId id="257"', '<p:sldId id="256"') },
  { name: 'a slide id below 256', from: 'python-pptx.pptx', rule: 'invalid-slide-id', lossless: true,
    edit: (f) => swap(f, PRES, '<p:sldId id="257"', '<p:sldId id="2"') },
  { name: 'masters that share one theme', from: 'python-pptx.pptx', rule: 'shared-theme', lossless: true,
    edit: (f) => {
      const slideTheme = /Target="\.\.\/theme\/(theme\d+\.xml)"/.exec(str(f, 'ppt/slideMasters/_rels/slideMaster1.xml.rels'))![1]!;
      swap(f, 'ppt/notesMasters/_rels/notesMaster1.xml.rels', /theme\d+\.xml/, slideTheme);
    },
    check: (f) => {
      const theme = (p: string) => /Target="([^"]*theme[^"]*\.xml)"/.exec(str(f, p))![1]!;
      expect(theme('ppt/notesMasters/_rels/notesMaster1.xml.rels')).not.toBe(theme('ppt/slideMasters/_rels/slideMaster1.xml.rels'));
    } },
  { name: 'a slide without a layout', from: 'python-pptx.pptx', rule: 'missing-slide-layout', lossless: true,
    edit: (f) => swap(f, 'ppt/slides/_rels/slide2.xml.rels', /<Relationship [^>]*slideLayout"[^>]*>/, ''),
    check: (f) => expect(str(f, 'ppt/slides/_rels/slide2.xml.rels')).toContain('slideLayouts/slideLayout1.xml') },
  { name: 'an animation of a shape that is gone', from: 'python-pptx.pptx', rule: 'stranded-animation', lossless: false,
    edit: (f) => swap(f, SLIDE, '</p:sld>', '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"/></p:par></p:tnLst><p:bldLst><p:bldP spid="99" grpId="0"/></p:bldLst></p:timing></p:sld>'),
    check: (f) => expect(str(f, SLIDE)).not.toContain('p:timing') },
  { name: 'a text body without a paragraph', from: 'python-pptx.pptx', rule: 'missing-element', lossless: true,
    edit: (f) => swap(f, 'ppt/slides/slide1.xml', /<p:txBody>.*?<\/p:txBody>/s, '<p:txBody/>'),
    check: (f) => expect(str(f, 'ppt/slides/slide1.xml')).toContain('<p:txBody><a:bodyPr/><a:p/></p:txBody>') },
  { name: 'a table row with a missing cell', from: 'python-pptx.pptx', rule: 'ragged-table', lossless: true,
    edit: (f) => swap(f, SLIDE, /<a:tc>.*?<\/a:tc>/s, ''),
    check: (f) => expect(str(f, SLIDE).match(/<a:tc>/g)).toHaveLength(9) },
  { name: 'a chart value that is not a number', from: 'python-pptx.pptx', rule: 'invalid-chart-value', lossless: false,
    edit: (f) => swap(f, 'ppt/charts/chart1.xml', '<c:v>19.2</c:v>', '<c:v>NaN</c:v>') },
];

describe('healthy files', () => {
  test.each(Object.keys(SOURCES).filter((n) => n !== 'pptxgenjs.pptx'))('%s is reported as fine and left alone', async (name) => {
    const bytes = await source(name);
    const report = diagnose(bytes);
    expect(report.findings.filter((f) => f.severity === 'error')).toEqual([]);
    expect(report).toMatchObject({ ok: true, readable: true, format: name.slice(-4) });
  });

  test.each(['docx.docx', 'python-docx.docx'])('%s needs no repair, so none is made', async (name) => {
    expect(repair(await source(name))).toMatchObject({ status: 'clean', output: null, fixed: [] });
  });
});

describe.each(CASES)('$name', ({ from, rule, edit, lossless, check }) => {
  test('is found, repaired and accepted by the Open XML SDK', async () => {
    const original = await source(from);
    const broken = damage(original, edit);
    const known = new Set(diagnose(original).findings.map((f) => f.message));
    const found = diagnose(broken).findings.filter((f) => f.rule === rule && !known.has(f.message));
    expect(found.length, 'the defect is found').toBeGreaterThan(0);
    expect(found.every((f) => f.fix !== null), 'the defect can be fixed').toBe(true);
    expect(found.every((f) => f.fix!.lossless), 'loss is announced').toBe(lossless);

    const before = Buffer.from(broken);
    const result = repair(broken);
    expect(Buffer.compare(before, Buffer.from(broken)), 'the input is untouched').toBe(0);
    expect(result.status).toBe('repaired');
    expect(result.remaining.filter((f) => f.severity === 'error')).toEqual([]);
    const files = unzip(result.output!);
    check?.(files);

    // Repairing twice changes nothing more.
    expect(repair(result.output!).status).toBe('clean');
    // Nothing the SDK did not already say about the healthy file.
    const baseline = new Set((await sdkErrors(original, from)).map((e) => e.replace(/\[\d+\]/g, '')));
    const after = (await sdkErrors(result.output!, from)).filter((e) => !baseline.has(e.replace(/\[\d+\]/g, '')));
    expect(after).toEqual([]);
  });
});

describe('what Office writes itself is not reported', () => {
  const HYPERLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
  const relationship = (attributes: string) => `<Relationship Id="rId900" ${attributes}/></Relationships>`;

  // All of these come from files saved by Office, found in the test files of the Open XML SDK.
  test.each<[string, string, (f: Files) => void]>([
    ['a Windows path in a file link', 'python-docx.docx', (f) => swap(f, 'word/_rels/document.xml.rels', '</Relationships>',
      relationship(`Type="${HYPERLINK}" Target="file:///C:\\Program%20Files\\a.dot" TargetMode="External"`))],
    ['a link to a place in the same file', 'python-docx.docx', (f) => swap(f, 'word/_rels/document.xml.rels', '</Relationships>',
      relationship(`Type="${HYPERLINK}" Target="#_Bookmark"`))],
    ['the target "NULL" of a picture Office lost', 'python-pptx.pptx', (f) => swap(f, 'ppt/slides/_rels/slide2.xml.rels', '../media/image1.png', 'NULL')],
    ['smart tags', 'python-docx.docx', (f) => {
      swap(f, DOC, /<w:r>(.*?)<\/w:r>/s, '<w:smartTag w:uri="urn:x" w:element="place"><w:r>$1</w:r></w:smartTag>');
      swap(f, 'word/settings.xml', '</w:settings>', '<w:smartTagType w:namespaceuri="urn:x" w:name="place"/><w:doNotEmbedSmartTags/></w:settings>');
    }],
  ])('%s', async (_name, from, edit) => {
    const report = diagnose(damage(await source(from), edit));
    expect(report.findings.filter((f) => f.severity === 'error')).toEqual([]);
  });

  test('a stale content type is an error in PowerPoint only', async () => {
    const add = (f: Files): void => swap(f, CT, '</Types>', '<Override PartName="/gone.xml" ContentType="application/xml"/></Types>');
    const severity = async (from: string) => diagnose(damage(await source(from), add)).findings.find((f) => f.rule === 'dangling-content-type')?.severity;
    expect(await severity('python-pptx.pptx')).toBe('error');
    expect(await severity('openpyxl.xlsx')).toBe('warning');
  });
});

test('the known defects of PptxGenJS output are repaired', async () => {
  const bytes = await source('pptxgenjs.pptx');
  const rules = new Set(diagnose(bytes).findings.map((f) => f.rule));
  expect([...rules]).toEqual(expect.arrayContaining(['dangling-content-type', 'folder-entry', 'shared-theme', 'dangling-chart-axis']));
  const result = repair(bytes);
  expect(result).toMatchObject({ status: 'repaired', remaining: [] });
  expect(result.fixed.every((f) => f.fix!.lossless)).toBe(true);
  expect(await sdkErrors(result.output!, 'x.pptx')).toEqual([]);
});

describe('archives', () => {
  type Entries = [string, string | Uint8Array][];
  const parts = async (): Promise<Entries> => Object.entries(unzip(await source('python-docx.docx')));

  test('a part stored twice: the last one wins', async () => {
    const entries = await parts();
    const doc = entries.find(([n]) => n === DOC)![1] as string;
    const result = repair(zipOf([...entries, [DOC, doc.replace('Plain', 'Newer')]]));
    expect(result.fixed.map((f) => f.rule)).toContain('duplicate-part');
    expect(result.fixed.find((f) => f.rule === 'duplicate-part')!.fix!.lossless).toBe(false);
    expect(unzip(result.output!)[DOC]).toContain('Newer');
  });

  test('backslashes in part names', async () => {
    const result = repair(zipOf((await parts()).map(([n, d]): Entries[number] => [n.replaceAll('/', '\\'), d])));
    expect(result.fixed.map((f) => f.rule)).toContain('part-name-separators');
    expect(result.status).toBe('repaired');
    expect(Object.keys(unzip(result.output!))).toContain(DOC);
  });

  test('a package zipped inside a folder', async () => {
    const result = repair(zipOf((await parts()).map(([n, d]): Entries[number] => [`my report/${n}`, d])));
    expect(result.fixed.map((f) => f.rule)).toEqual(['nested-package']);
    expect(Object.keys(unzip(result.output!)).sort()).toEqual((await parts()).map(([n]) => n).sort());
  });

  test('part names that start with a slash', async () => {
    const result = repair(zipOf((await parts()).map(([n, d]): Entries[number] => [`/${n}`, d])));
    expect(result.fixed.map((f) => f.rule)).toContain('part-name-separators');
    expect(Object.keys(unzip(result.output!))).toContain(DOC);
  });

  test.each(['../../evil.xml', '/etc/passwd', 'C:\\evil.exe', 'word/../../x.xml', 'word/\u0000.xml'])('the unsafe name %j is dropped', async (name) => {
    const result = repair(zipOf([...(await parts()), [name, '<x/>']]));
    expect(result.fixed.map((f) => f.rule)).toContain('unsafe-part-name');
    expect(Object.keys(unzip(result.output!)).sort()).toEqual((await parts()).map(([n]) => n).sort());
  });
});

describe('files beyond repair', () => {
  test.each([
    ['not a ZIP archive', Buffer.from('hello'), 'not-a-zip'],
    ['a ZIP archive of something else', zipOf({ 'readme.txt': 'hi' }), 'not-an-office-file'],
    ['an OpenDocument file', zipOf({ mimetype: 'application/vnd.oasis.opendocument.text', 'content.xml': '<a/>' }), 'not-an-office-file'],
  ])('%s', (_n, bytes, rule) => {
    const report = diagnose(bytes);
    expect(report).toMatchObject({ ok: false, readable: false, format: null });
    expect(report.findings.map((f) => f.rule)).toEqual([rule]);
    expect(repair(bytes)).toMatchObject({ status: 'unrepairable', output: null });
  });

  test('a main part that is not XML', async () => {
    const bytes = damage(await source('python-docx.docx'), (f) => { f[DOC] = 'nothing here'; });
    expect(diagnose(bytes)).toMatchObject({ ok: false });
    expect(repair(bytes)).toMatchObject({ status: 'unrepairable', output: null });
  });

  test('part names like __proto__ are just names', async () => {
    const entries: [string, string | Uint8Array][] = Object.entries(unzip(await source('python-docx.docx')));
    expect(diagnose(zipOf([...entries, ['__proto__', 'x'], ['constructor', 'x']])).readable).toBe(true);
    expect(({} as Record<string, unknown>).x).toBeUndefined();
  });
});

describe('options', () => {
  test('losslessOnly leaves lossy repairs undone and says so', async () => {
    const bytes = damage(await source('exceljs.xlsx'), (f) => {
      swap(f, SHEET, '</mergeCells>', '<mergeCell ref="G2:H3"/></mergeCells>');
      swap(f, 'xl/styles.xml', 'rgb="FF1F4E79"', 'rgb="#1F4E79"');
    });
    const result = repair(bytes, { losslessOnly: true });
    expect(result.status).toBe('partial');
    expect(result.fixed.map((f) => f.rule)).toEqual(['invalid-color']);
    expect(result.remaining.map((f) => f.rule)).toContain('overlapping-merge');
  });

  test('findings are capped, not lost', async () => {
    const bytes = damage(await source('python-docx.docx'), (f) => swap(f, DOC, '<w:sectPr', `${'<w:p><w:pPr><w:jc w:val="middle"/></w:pPr></w:p>'.repeat(300)}<w:sectPr`));
    const report = diagnose(bytes, { maxFindings: 50 });
    expect(report.findings).toHaveLength(50);
    expect(report.omitted).toBeGreaterThanOrEqual(250);
    const result = repair(bytes, { maxFindings: 50 });
    expect(result.status).toBe('repaired');
    expect(unzip(result.output!)[DOC]).not.toContain('middle');
  });

  test('a signed document is announced', async () => {
    const bytes = damage(await source('python-docx.docx'), (f) => {
      f['_xmlsignatures/sig1.xml'] = '<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>';
      swap(f, DOC, 'Plain, ', 'R&D, ');
    });
    expect(repair(bytes).notes.join(' ')).toMatch(/signature/i);
  });
});
