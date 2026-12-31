import { SCHEMA } from './schema.js';

export const NS = {
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  x: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
} as const;

/** The prefixes Office itself writes, and what they stand for. */
export const KNOWN_PREFIXES: ReadonlyMap<string, string> = new Map([
  ...Object.entries(SCHEMA.ns).filter(([prefix, uri]) => prefix !== '' && prefix !== 'x' && prefix !== 'xml' && Boolean(uri)),
  ['mc', NS.mc],
  ['r', NS.r],
  ['v', 'urn:schemas-microsoft-com:vml'],
  ['o', 'urn:schemas-microsoft-com:office:office'],
  ['w10', 'urn:schemas-microsoft-com:office:word'],
  ['wne', 'http://schemas.microsoft.com/office/word/2006/wordml'],
  ['wp14', 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing'],
  ['x14ac', 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac'],
  ['xr', 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision'],
  ['xr2', 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2'],
  ['xr3', 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision3'],
  ['xsi', 'http://www.w3.org/2001/XMLSchema-instance'],
  ['dc', 'http://purl.org/dc/elements/1.1/'],
  ['dcterms', 'http://purl.org/dc/terms/'],
  ['cp', 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'],
  ['vt', 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'],
]);
