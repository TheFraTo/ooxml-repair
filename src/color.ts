/** CSS colour names, in the order of the hex values below. */
const NAMES =
  'aliceblue antiquewhite aqua aquamarine azure beige bisque black blanchedalmond blue blueviolet brown burlywood cadetblue chartreuse ' +
  'chocolate coral cornflowerblue cornsilk crimson cyan darkblue darkcyan darkgoldenrod darkgray darkgreen darkgrey darkkhaki darkmagenta ' +
  'darkolivegreen darkorange darkorchid darkred darksalmon darkseagreen darkslateblue darkslategray darkslategrey darkturquoise darkviolet ' +
  'deeppink deepskyblue dimgray dimgrey dodgerblue firebrick floralwhite forestgreen fuchsia gainsboro ghostwhite gold goldenrod gray green ' +
  'greenyellow grey honeydew hotpink indianred indigo ivory khaki lavender lavenderblush lawngreen lemonchiffon lightblue lightcoral lightcyan ' +
  'lightgoldenrodyellow lightgray lightgreen lightgrey lightpink lightsalmon lightseagreen lightskyblue lightslategray lightslategrey ' +
  'lightsteelblue lightyellow lime limegreen linen magenta maroon mediumaquamarine mediumblue mediumorchid mediumpurple mediumseagreen ' +
  'mediumslateblue mediumspringgreen mediumturquoise mediumvioletred midnightblue mintcream mistyrose moccasin navajowhite navy oldlace olive ' +
  'olivedrab orange orangered orchid palegoldenrod palegreen paleturquoise palevioletred papayawhip peachpuff peru pink plum powderblue purple ' +
  'rebeccapurple red rosybrown royalblue saddlebrown salmon sandybrown seagreen seashell sienna silver skyblue slateblue slategray slategrey ' +
  'snow springgreen steelblue tan teal thistle tomato turquoise violet wheat white whitesmoke yellow yellowgreen';
const VALUES =
  'F0F8FF FAEBD7 00FFFF 7FFFD4 F0FFFF F5F5DC FFE4C4 000000 FFEBCD 0000FF 8A2BE2 A52A2A DEB887 5F9EA0 7FFF00 ' +
  'D2691E FF7F50 6495ED FFF8DC DC143C 00FFFF 00008B 008B8B B8860B A9A9A9 006400 A9A9A9 BDB76B 8B008B ' +
  '556B2F FF8C00 9932CC 8B0000 E9967A 8FBC8F 483D8B 2F4F4F 2F4F4F 00CED1 9400D3 ' +
  'FF1493 00BFFF 696969 696969 1E90FF B22222 FFFAF0 228B22 FF00FF DCDCDC F8F8FF FFD700 DAA520 808080 008000 ' +
  'ADFF2F 808080 F0FFF0 FF69B4 CD5C5C 4B0082 FFFFF0 F0E68C E6E6FA FFF0F5 7CFC00 FFFACD ADD8E6 F08080 E0FFFF ' +
  'FAFAD2 D3D3D3 90EE90 D3D3D3 FFB6C1 FFA07A 20B2AA 87CEFA 778899 778899 ' +
  'B0C4DE FFFFE0 00FF00 32CD32 FAF0E6 FF00FF 800000 66CDAA 0000CD BA55D3 9370DB 3CB371 ' +
  '7B68EE 00FA9A 48D1CC C71585 191970 F5FFFA FFE4E1 FFE4B5 FFDEAD 000080 FDF5E6 808000 ' +
  '6B8E23 FFA500 FF4500 DA70D6 EEE8AA 98FB98 AFEEEE DB7093 FFEFD5 FFDAB9 CD853F FFC0CB DDA0DD B0E0E6 800080 ' +
  '663399 FF0000 BC8F8F 4169E1 8B4513 FA8072 F4A460 2E8B57 FFF5EE A0522D C0C0C0 87CEEB 6A5ACD 708090 708090 ' +
  'FFFAFA 00FF7F 4682B4 D2B48C 008080 D8BFD8 FF6347 40E0D0 EE82EE F5DEB3 FFFFFF F5F5F5 FFFF00 9ACD32';
const values = VALUES.split(' ');
export const CSS_COLORS: ReadonlyMap<string, string> = new Map(NAMES.split(' ').map((name, i) => [name, values[i]!]));

export interface Color {
  /** RRGGBB, upper case. */
  hex: string;
  /** 0 to 1; undefined when the text gives none. */
  alpha?: number;
}

/** Understands the ways people and programs write colours outside Office. */
export function parseColor(text: string): Color | null {
  if (text.length > 100) return null;
  const value = text.trim().toLowerCase();
  const named = CSS_COLORS.get(value);
  if (named) return { hex: named };
  const digits = /^(?:#|0x)?([0-9a-f]{3,8})$/.exec(value)?.[1];
  if (digits) {
    const double = (s: string): string => s.replace(/./g, '$&$&');
    const full = digits.length === 3 || digits.length === 4 ? double(digits) : digits;
    if (full.length === 6) return { hex: full.toUpperCase() };
    if (full.length === 8) return { hex: full.slice(0, 6).toUpperCase(), alpha: parseInt(full.slice(6), 16) / 255 };
    return null;
  }
  const rgb = /^rgba?\(\s*(\d{1,3})\s*[, ]\s*(\d{1,3})\s*[, ]\s*(\d{1,3})\s*(?:[,/]\s*(\d*\.?\d+)(%?)\s*)?\)$/.exec(value);
  if (!rgb) return null;
  const channels = rgb.slice(1, 4).map(Number);
  if (channels.some((n) => n > 255)) return null;
  const color: Color = { hex: channels.map((n) => n.toString(16).padStart(2, '0')).join('').toUpperCase() };
  if (rgb[4] !== undefined) color.alpha = Math.min(1, Number(rgb[4]) / (rgb[5] ? 100 : 1));
  return color;
}

const HIGHLIGHTS: Record<string, string> = {
  black: '000000', blue: '0000FF', cyan: '00FFFF', green: '00FF00', magenta: 'FF00FF', red: 'FF0000', yellow: 'FFFF00', white: 'FFFFFF',
  darkBlue: '000080', darkCyan: '008080', darkGreen: '008000', darkMagenta: '800080', darkRed: '800000', darkYellow: '808000',
  darkGray: '808080', lightGray: 'C0C0C0',
};

/** Word highlights with sixteen fixed colours only. */
export function nearestHighlight(hex: string): { name: string; exact: boolean } {
  const rgb = (h: string): number[] => [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16));
  const wanted = rgb(hex);
  let best = { name: 'yellow', distance: Infinity };
  for (const [name, value] of Object.entries(HIGHLIGHTS)) {
    const distance = rgb(value).reduce((sum, v, i) => sum + (v - wanted[i]!) ** 2, 0);
    if (distance < best.distance) best = { name, distance };
  }
  return { name: best.name, exact: best.distance === 0 };
}
