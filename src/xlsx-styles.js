import JSZip from 'jszip';

// Standard Office 2013+ fallback theme palette in Excel theme index order:
// 0:lt1, 1:dk1, 2:lt2, 3:dk2, 4..9:accent1..6, 10:hlink, 11:folHlink
const DEFAULT_THEME_COLORS = [
  '#FFFFFF',
  '#000000',
  '#E7E6E6',
  '#44546A',
  '#4472C4',
  '#ED7D31',
  '#A5A5A5',
  '#FFC000',
  '#5B9BD5',
  '#70AD47',
  '#0563C1',
  '#954F72',
];

// Standard OOXML indexed color palette (indices 0..63)
const DEFAULT_INDEXED_COLORS = [
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
  '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080',
  '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF',
  '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF',
  '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99',
  '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696',
  '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333',
];

const THEME_SCHEME_ORDER = [
  'lt1', 'dk1', 'lt2', 'dk2',
  'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
  'hlink', 'folHlink',
];

function parseXml(xmlText) {
  if (!xmlText) return null;
  const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
  if (doc.querySelector('parsererror')) return null;
  return doc;
}

function childrenByLocal(parent, localName) {
  if (!parent) return [];
  const out = [];
  for (let node = parent.firstElementChild; node; node = node.nextElementSibling) {
    if (node.localName === localName) out.push(node);
  }
  return out;
}

function childByLocal(parent, localName) {
  if (!parent) return null;
  for (let node = parent.firstElementChild; node; node = node.nextElementSibling) {
    if (node.localName === localName) return node;
  }
  return null;
}

function findFirstByLocal(root, localName) {
  if (!root) return null;
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) return all[i];
  }
  return null;
}

function parseBoolFlag(el) {
  if (!el) return false;
  const v = el.getAttribute('val');
  if (v === null) return true;
  return v !== '0' && v.toLowerCase() !== 'false' && v.toLowerCase() !== 'none';
}

function normalizeHex6(raw) {
  if (!raw) return null;
  const clean = String(raw).trim().replace(/^#/, '');
  if (clean.length === 8) {
    const alpha = clean.slice(0, 2).toUpperCase();
    if (alpha === '00') return null;
    return `#${clean.slice(2).toUpperCase()}`;
  }
  if (clean.length === 6) {
    return `#${clean.toUpperCase()}`;
  }
  return null;
}

function applyTint(hex, tint) {
  if (!hex || typeof tint !== 'number' || Number.isNaN(tint) || tint === 0) return hex;
  const r0 = parseInt(hex.slice(1, 3), 16) / 255;
  const g0 = parseInt(hex.slice(3, 5), 16) / 255;
  const b0 = parseInt(hex.slice(5, 7), 16) / 255;

  const max = Math.max(r0, g0, b0);
  const min = Math.min(r0, g0, b0);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;

  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r0) h = (g0 - b0) / d + (g0 < b0 ? 6 : 0);
    else if (max === g0) h = (b0 - r0) / d + 2;
    else h = (r0 - g0) / d + 4;
    h /= 6;
  }

  if (tint < 0) {
    l = l * (1 + tint);
  } else {
    l = l * (1 - tint) + tint;
  }
  l = Math.max(0, Math.min(1, l));

  let r, g, b;
  if (s === 0) {
    r = g = b = l;
  } else {
    const hue2rgb = (p, q, t) => {
      let tt = t;
      if (tt < 0) tt += 1;
      if (tt > 1) tt -= 1;
      if (tt < 1 / 6) return p + (q - p) * 6 * tt;
      if (tt < 1 / 2) return q;
      if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
      return p;
    };
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    r = hue2rgb(p, q, h + 1 / 3);
    g = hue2rgb(p, q, h);
    b = hue2rgb(p, q, h - 1 / 3);
  }

  const toHex = (n) => Math.round(Math.max(0, Math.min(255, n * 255))).toString(16).padStart(2, '0');
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`.toUpperCase();
}

function resolveColor(colorEl, themeColors, indexedColors) {
  if (!colorEl) return null;
  if (colorEl.getAttribute('auto') === '1') return null;

  let baseHex = null;
  const rgb = colorEl.getAttribute('rgb');
  const themeAttr = colorEl.getAttribute('theme');
  const indexedAttr = colorEl.getAttribute('indexed');

  if (rgb) {
    baseHex = normalizeHex6(rgb);
  } else if (themeAttr !== null && themeAttr !== '') {
    const idx = Number(themeAttr);
    if (Number.isInteger(idx) && idx >= 0 && idx < themeColors.length) {
      baseHex = themeColors[idx];
    }
  } else if (indexedAttr !== null && indexedAttr !== '') {
    const idx = Number(indexedAttr);
    if (Number.isInteger(idx) && idx >= 0 && idx < indexedColors.length) {
      baseHex = indexedColors[idx];
    }
  }

  if (!baseHex) return null;
  const tintAttr = colorEl.getAttribute('tint');
  if (tintAttr !== null && tintAttr !== '') {
    const tint = Number(tintAttr);
    if (!Number.isNaN(tint) && tint !== 0) {
      return applyTint(baseHex, tint);
    }
  }
  return baseHex;
}

function parseThemeColors(themeXml) {
  const palette = [...DEFAULT_THEME_COLORS];
  const doc = parseXml(themeXml);
  if (!doc) return palette;
  const clrScheme = findFirstByLocal(doc, 'clrScheme');
  if (!clrScheme) return palette;

  THEME_SCHEME_ORDER.forEach((slotName, idx) => {
    const slotEl = childByLocal(clrScheme, slotName);
    if (!slotEl) return;
    const srgb = childByLocal(slotEl, 'srgbClr');
    if (srgb) {
      const hex = normalizeHex6(srgb.getAttribute('val'));
      if (hex) palette[idx] = hex;
      return;
    }
    const sys = childByLocal(slotEl, 'sysClr');
    if (sys) {
      const last = normalizeHex6(sys.getAttribute('lastClr'));
      if (last) {
        palette[idx] = last;
      } else {
        const val = (sys.getAttribute('val') || '').toLowerCase();
        if (val === 'window') palette[idx] = '#FFFFFF';
        else if (val === 'windowtext') palette[idx] = '#000000';
      }
    }
  });
  return palette;
}

function parseFontElement(fontEl, themeColors, indexedColors) {
  if (!fontEl) return {};
  const nameEl = childByLocal(fontEl, 'name') || childByLocal(fontEl, 'rFont');
  const szEl = childByLocal(fontEl, 'sz');
  const colorEl = childByLocal(fontEl, 'color');
  const bEl = childByLocal(fontEl, 'b');
  const iEl = childByLocal(fontEl, 'i');
  const uEl = childByLocal(fontEl, 'u');
  const strikeEl = childByLocal(fontEl, 'strike');

  const font = {};
  if (nameEl?.getAttribute('val')) font.name = nameEl.getAttribute('val');
  if (szEl?.getAttribute('val')) {
    const sz = Number(szEl.getAttribute('val'));
    if (!Number.isNaN(sz) && sz > 0) font.sizePt = sz;
  }
  const color = resolveColor(colorEl, themeColors, indexedColors);
  if (color) font.color = color;
  if (parseBoolFlag(bEl)) font.bold = true;
  if (parseBoolFlag(iEl)) font.italic = true;
  if (parseBoolFlag(uEl)) font.underline = true;
  if (parseBoolFlag(strikeEl)) font.strike = true;
  return font;
}

function mapBorderStyleToCss(styleName, color) {
  if (!styleName || styleName === 'none') return null;
  const col = color || '#333333';
  switch (styleName) {
    case 'hair':
      return `1px dotted ${col}`;
    case 'thin':
      return `1px solid ${col}`;
    case 'medium':
      return `2px solid ${col}`;
    case 'thick':
      return `3px solid ${col}`;
    case 'double':
      return `3px double ${col}`;
    case 'dotted':
      return `1px dotted ${col}`;
    case 'dashed':
    case 'dashDot':
    case 'dashDotDot':
    case 'slantDashDot':
      return `1px dashed ${col}`;
    case 'mediumDashed':
    case 'mediumDashDot':
    case 'mediumDashDotDot':
      return `2px dashed ${col}`;
    default:
      return `1px solid ${col}`;
  }
}

function parseStylesXml(stylesXml, themeColors) {
  const result = {
    fonts: [],
    fills: [],
    borders: [],
    xfs: [],
    indexedColors: [...DEFAULT_INDEXED_COLORS],
  };
  const doc = parseXml(stylesXml);
  if (!doc) return result;

  // Custom indexedColors override
  const colorsEl = findFirstByLocal(doc, 'colors');
  const indexedColorsEl = childByLocal(colorsEl, 'indexedColors');
  if (indexedColorsEl) {
    const rgbEls = childrenByLocal(indexedColorsEl, 'rgbColor');
    rgbEls.forEach((el, idx) => {
      const hex = normalizeHex6(el.getAttribute('rgb'));
      if (hex) result.indexedColors[idx] = hex;
    });
  }

  // Fonts
  const fontsEl = findFirstByLocal(doc, 'fonts');
  for (const fontEl of childrenByLocal(fontsEl, 'font')) {
    result.fonts.push(parseFontElement(fontEl, themeColors, result.indexedColors));
  }

  // Fills
  const fillsEl = findFirstByLocal(doc, 'fills');
  for (const fillEl of childrenByLocal(fillsEl, 'fill')) {
    const patternFill = childByLocal(fillEl, 'patternFill');
    const gradientFill = childByLocal(fillEl, 'gradientFill');
    if (patternFill) {
      const pType = patternFill.getAttribute('patternType') || 'none';
      if (pType === 'none') {
        result.fills.push(null);
      } else if (pType === 'solid') {
        const fg = resolveColor(childByLocal(patternFill, 'fgColor'), themeColors, result.indexedColors);
        const bg = resolveColor(childByLocal(patternFill, 'bgColor'), themeColors, result.indexedColors);
        result.fills.push(fg || bg ? { background: fg || bg } : null);
      } else if (pType === 'gray125') {
        result.fills.push({ background: '#ECEEEF' });
      } else if (pType === 'gray0625') {
        result.fills.push({ background: '#F4F5F7' });
      } else {
        const fg = resolveColor(childByLocal(patternFill, 'fgColor'), themeColors, result.indexedColors);
        const bg = resolveColor(childByLocal(patternFill, 'bgColor'), themeColors, result.indexedColors);
        result.fills.push(bg || fg ? { background: bg || fg } : null);
      }
    } else if (gradientFill) {
      const stops = childrenByLocal(gradientFill, 'stop')
        .map((st) => ({
          pos: Number(st.getAttribute('position') || 0),
          color: resolveColor(childByLocal(st, 'color'), themeColors, result.indexedColors),
        }))
        .filter((s) => s.color)
        .sort((a, b) => a.pos - b.pos);
      if (stops.length >= 2) {
        const deg = Number(gradientFill.getAttribute('degree') || 90);
        const stopsCss = stops.map((s) => `${s.color} ${Math.round(s.pos * 100)}%`).join(', ');
        result.fills.push({ backgroundImage: `linear-gradient(${deg}deg, ${stopsCss})` });
      } else if (stops.length === 1) {
        result.fills.push({ background: stops[0].color });
      } else {
        result.fills.push(null);
      }
    } else {
      result.fills.push(null);
    }
  }

  // Borders
  const bordersEl = findFirstByLocal(doc, 'borders');
  for (const borderEl of childrenByLocal(bordersEl, 'border')) {
    const b = {};
    for (const side of ['left', 'right', 'top', 'bottom']) {
      const sideEl = childByLocal(borderEl, side);
      if (!sideEl) continue;
      const st = sideEl.getAttribute('style');
      if (!st || st === 'none') continue;
      const col = resolveColor(childByLocal(sideEl, 'color'), themeColors, result.indexedColors);
      const css = mapBorderStyleToCss(st, col);
      if (css) b[side] = css;
    }
    result.borders.push(b);
  }

  // cellXfs
  const cellXfsEl = findFirstByLocal(doc, 'cellXfs');
  for (const xfEl of childrenByLocal(cellXfsEl, 'xf')) {
    const fontId = Number(xfEl.getAttribute('fontId') || 0);
    const fillId = Number(xfEl.getAttribute('fillId') || 0);
    const borderId = Number(xfEl.getAttribute('borderId') || 0);
    const applyFont = xfEl.getAttribute('applyFont') !== '0';
    const applyFill = xfEl.getAttribute('applyFill') !== '0';
    const applyBorder = xfEl.getAttribute('applyBorder') !== '0';

    const alignEl = childByLocal(xfEl, 'alignment');
    let alignment = null;
    if (alignEl) {
      alignment = {
        horizontal: alignEl.getAttribute('horizontal') || null,
        vertical: alignEl.getAttribute('vertical') || null,
        wrapText: alignEl.getAttribute('wrapText') === '1' || alignEl.getAttribute('wrapText') === 'true',
        indent: Number(alignEl.getAttribute('indent') || 0),
        shrinkToFit: alignEl.getAttribute('shrinkToFit') === '1',
      };
    }

    result.xfs.push({
      font: applyFont ? (result.fonts[fontId] || null) : null,
      fill: applyFill ? (result.fills[fillId] || null) : null,
      border: applyBorder ? (result.borders[borderId] || null) : null,
      alignment,
    });
  }

  return result;
}

function parseSharedStringsRich(sstXml, themeColors, indexedColors) {
  const richMap = new Map();
  const doc = parseXml(sstXml);
  if (!doc) return richMap;
  const sst = doc.documentElement;
  const items = childrenByLocal(sst, 'si');
  for (let i = 0; i < items.length; i++) {
    const si = items[i];
    const rEls = childrenByLocal(si, 'r');
    if (!rEls.length) continue;
    const runs = [];
    let hasRunStyle = false;
    for (const rEl of rEls) {
      const tEl = childByLocal(rEl, 't');
      const text = tEl ? tEl.textContent || '' : '';
      const rPr = childByLocal(rEl, 'rPr');
      const font = rPr ? parseFontElement(rPr, themeColors, indexedColors) : null;
      if (font && Object.keys(font).length > 0) hasRunStyle = true;
      runs.push({ text, font });
    }
    if (hasRunStyle && runs.length > 0) {
      richMap.set(i, runs);
    }
  }
  return richMap;
}

function parseCellRef(ref) {
  if (!ref) return null;
  const m = /^([A-Z]+)(\d+)$/i.exec(ref);
  if (!m) return null;
  const letters = m[1].toUpperCase();
  let c = 0;
  for (let i = 0; i < letters.length; i++) {
    c = c * 26 + (letters.charCodeAt(i) - 64);
  }
  return { r: Number(m[2]) - 1, c: c - 1 };
}

function normalizeZipPath(baseDir, target) {
  if (!target) return '';
  if (target.startsWith('/')) return target.slice(1);
  const parts = `${baseDir}/${target}`.split('/');
  const out = [];
  for (const p of parts) {
    if (!p || p === '.') continue;
    if (p === '..') out.pop();
    else out.push(p);
  }
  return out.join('/');
}

function resolveWorkbookSheetTargets(workbookXml, relsXml) {
  const targets = new Map(); // sheetName -> zipPath
  const wbDoc = parseXml(workbookXml);
  const relsDoc = parseXml(relsXml);
  if (!wbDoc || !relsDoc) return targets;

  const ridToTarget = new Map();
  for (const rel of childrenByLocal(relsDoc.documentElement, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    if (id && target) {
      ridToTarget.set(id, normalizeZipPath('xl', target));
    }
  }

  const sheetsEl = findFirstByLocal(wbDoc, 'sheets');
  for (const sheetEl of childrenByLocal(sheetsEl, 'sheet')) {
    const name = sheetEl.getAttribute('name');
    const rid =
      sheetEl.getAttribute('r:id') ||
      sheetEl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') ||
      sheetEl.getAttribute('id');
    if (name && rid && ridToTarget.has(rid)) {
      targets.set(name, ridToTarget.get(rid));
    }
  }
  return targets;
}

function parseWorksheetStyle(sheetXml, richStrings) {
  const doc = parseXml(sheetXml);
  if (!doc) return null;

  const sheetView = findFirstByLocal(doc, 'sheetView');
  const showGridLines = sheetView?.getAttribute('showGridLines') !== '0';

  const formatPr = findFirstByLocal(doc, 'sheetFormatPr');
  const defaultColWidthChars = Number(formatPr?.getAttribute('defaultColWidth') || 0);
  const defaultRowHeightPt = Number(formatPr?.getAttribute('defaultRowHeight') || 0);
  const defaultColWidthPx =
    defaultColWidthChars > 0
      ? Math.max(40, Math.min(360, Math.round(defaultColWidthChars * 7.8 + 10)))
      : 84;
  const defaultRowHeightPx =
    defaultRowHeightPt > 0 ? Math.max(18, Math.round(defaultRowHeightPt * 1.333)) : 22;

  const cols = new Map(); // 0-based col index -> { widthPx, hidden, styleId }
  const colsEl = findFirstByLocal(doc, 'cols');
  for (const colEl of childrenByLocal(colsEl, 'col')) {
    const min = Math.max(1, Number(colEl.getAttribute('min') || 1));
    const max = Math.min(200, Number(colEl.getAttribute('max') || min));
    const widthChars = Number(colEl.getAttribute('width') || 0);
    const hidden = colEl.getAttribute('hidden') === '1';
    const styleAttr = colEl.getAttribute('style');
    const styleId = styleAttr !== null && styleAttr !== '' ? Number(styleAttr) : null;
    const widthPx =
      widthChars > 0 ? Math.max(18, Math.min(680, Math.round(widthChars * 7.8 + 10))) : null;
    for (let c = min - 1; c <= max - 1; c++) {
      cols.set(c, { widthPx, hidden, styleId });
    }
  }

  const rows = new Map(); // 0-based row index -> { heightPx, hidden, styleId }
  const cellStyles = new Map(); // "r,c" -> xfIndex
  const cellRichText = new Map(); // "r,c" -> runs[]
  let maxStyledRow = -1;
  let maxStyledCol = -1;

  const sheetData = findFirstByLocal(doc, 'sheetData');
  for (const rowEl of childrenByLocal(sheetData, 'row')) {
    const rNum = Number(rowEl.getAttribute('r') || 0);
    if (rNum <= 0) continue;
    const r = rNum - 1;
    const ht = Number(rowEl.getAttribute('ht') || 0);
    const hidden = rowEl.getAttribute('hidden') === '1';
    const rowStyleAttr = rowEl.getAttribute('s');
    const customFormat = rowEl.getAttribute('customFormat') === '1';
    const rowStyleId =
      customFormat && rowStyleAttr !== null && rowStyleAttr !== '' ? Number(rowStyleAttr) : null;
    const heightPx = ht > 0 ? Math.max(14, Math.round(ht * 1.333)) : null;

    if (heightPx || hidden || rowStyleId !== null) {
      rows.set(r, { heightPx, hidden, styleId: rowStyleId });
    }

    for (const cEl of childrenByLocal(rowEl, 'c')) {
      const pos = parseCellRef(cEl.getAttribute('r'));
      if (!pos) continue;
      const key = `${pos.r},${pos.c}`;
      const sAttr = cEl.getAttribute('s');
      if (sAttr !== null && sAttr !== '') {
        const xfIdx = Number(sAttr);
        if (!Number.isNaN(xfIdx)) {
          cellStyles.set(key, xfIdx);
          if (xfIdx > 0) {
            if (pos.r > maxStyledRow) maxStyledRow = pos.r;
            if (pos.c > maxStyledCol) maxStyledCol = pos.c;
          }
        }
      }
      if (cEl.getAttribute('t') === 's' && richStrings.size > 0) {
        const vEl = childByLocal(cEl, 'v');
        if (vEl) {
          const idx = Number(vEl.textContent);
          if (richStrings.has(idx)) {
            cellRichText.set(key, richStrings.get(idx));
          }
        }
      }
    }
  }

  return {
    showGridLines,
    defaultColWidthPx,
    defaultRowHeightPx,
    cols,
    rows,
    cellStyles,
    cellRichText,
    maxStyledRow,
    maxStyledCol,
  };
}

export async function parseXlsxStyles(buffer) {
  if (!buffer) return null;
  try {
    const zip = await JSZip.loadAsync(buffer.slice(0));
    const wbFile = zip.file('xl/workbook.xml');
    const relsFile = zip.file('xl/_rels/workbook.xml.rels');
    if (!wbFile || !relsFile) return null;

    const [workbookXml, relsXml, themeXml, stylesXml, sstXml] = await Promise.all([
      wbFile.async('string'),
      relsFile.async('string'),
      zip.file('xl/theme/theme1.xml')?.async('string') || Promise.resolve(''),
      zip.file('xl/styles.xml')?.async('string') || Promise.resolve(''),
      zip.file('xl/sharedStrings.xml')?.async('string') || Promise.resolve(''),
    ]);

    const themeColors = parseThemeColors(themeXml);
    const styles = parseStylesXml(stylesXml, themeColors);
    const richStrings = parseSharedStringsRich(sstXml, themeColors, styles.indexedColors);
    const sheetTargets = resolveWorkbookSheetTargets(workbookXml, relsXml);

    const sheets = new Map();
    const entries = Array.from(sheetTargets.entries());
    await Promise.all(
      entries.map(async ([name, zipPath]) => {
        const f = zip.file(zipPath);
        if (!f) return;
        const xml = await f.async('string');
        const parsed = parseWorksheetStyle(xml, richStrings);
        if (parsed) sheets.set(name, parsed);
      })
    );

    return {
      baseFont: styles.fonts[0] || null,
      styles,
      sheets,
    };
  } catch {
    return null;
  }
}

function getEffectiveXf(wbStyles, sheetStyle, r, c) {
  if (!wbStyles || !sheetStyle) return null;
  const xfs = wbStyles.styles?.xfs || [];
  const key = `${r},${c}`;
  if (sheetStyle.cellStyles.has(key)) {
    return xfs[sheetStyle.cellStyles.get(key)] || null;
  }
  const rowInfo = sheetStyle.rows.get(r);
  if (rowInfo && rowInfo.styleId !== null) {
    return xfs[rowInfo.styleId] || null;
  }
  const colInfo = sheetStyle.cols.get(c);
  if (colInfo && colInfo.styleId !== null) {
    return xfs[colInfo.styleId] || null;
  }
  return null;
}

function formatFontFamily(name) {
  if (!name) return '';
  const safe = name.replace(/["']/g, '');
  return `"${safe}", "Microsoft YaHei", "PingFang SC", -apple-system, sans-serif`;
}

export function applyFontToElement(el, font) {
  if (!font) return;
  if (font.name) el.style.fontFamily = formatFontFamily(font.name);
  if (font.sizePt) el.style.fontSize = `${font.sizePt}pt`;
  if (font.color) el.style.color = font.color;
  if (font.bold) el.style.fontWeight = '700';
  if (font.italic) el.style.fontStyle = 'italic';
  const decos = [];
  if (font.underline) decos.push('underline');
  if (font.strike) decos.push('line-through');
  if (decos.length) el.style.textDecoration = decos.join(' ');
}

export function applyExcelCellStyle(td, wbStyles, sheetStyle, r, c, merge, isNumeric) {
  const xf = getEffectiveXf(wbStyles, sheetStyle, r, c);
  if (!xf) return false;

  let hasCustomStyle = false;

  // Fill
  if (xf.fill) {
    if (xf.fill.background) {
      td.style.backgroundColor = xf.fill.background;
      hasCustomStyle = true;
    }
    if (xf.fill.backgroundImage) {
      td.style.backgroundImage = xf.fill.backgroundImage;
      hasCustomStyle = true;
    }
  }

  // Font
  if (xf.font) {
    applyFontToElement(td, xf.font);
    if (Object.keys(xf.font).length > 0) hasCustomStyle = true;
  }

  // Borders (for merged cells, read outer edges from corresponding perimeter cells)
  const topBorder = xf.border?.top || null;
  const leftBorder = xf.border?.left || null;
  let rightBorder = xf.border?.right || null;
  let bottomBorder = xf.border?.bottom || null;

  if (merge) {
    if (merge.colspan > 1) {
      const rightXf = getEffectiveXf(wbStyles, sheetStyle, r, c + merge.colspan - 1);
      if (rightXf?.border?.right) rightBorder = rightXf.border.right;
    }
    if (merge.rowspan > 1) {
      const bottomXf = getEffectiveXf(wbStyles, sheetStyle, r + merge.rowspan - 1, c);
      if (bottomXf?.border?.bottom) bottomBorder = bottomXf.border.bottom;
    }
    if (merge.rowspan > 1 && merge.colspan > 1 && (!rightBorder || !bottomBorder)) {
      const cornerXf = getEffectiveXf(
        wbStyles,
        sheetStyle,
        r + merge.rowspan - 1,
        c + merge.colspan - 1
      );
      if (!rightBorder && cornerXf?.border?.right) rightBorder = cornerXf.border.right;
      if (!bottomBorder && cornerXf?.border?.bottom) bottomBorder = cornerXf.border.bottom;
    }
  }

  if (topBorder) {
    td.style.borderTop = topBorder;
    hasCustomStyle = true;
  }
  if (rightBorder) {
    td.style.borderRight = rightBorder;
    hasCustomStyle = true;
  }
  if (bottomBorder) {
    td.style.borderBottom = bottomBorder;
    hasCustomStyle = true;
  }
  if (leftBorder) {
    td.style.borderLeft = leftBorder;
    hasCustomStyle = true;
  }

  // Alignment
  const align = xf.alignment;
  if (align) {
    if (align.horizontal) {
      const h = align.horizontal;
      if (h === 'center' || h === 'centerContinuous') td.style.textAlign = 'center';
      else if (h === 'right') td.style.textAlign = 'right';
      else if (h === 'left') td.style.textAlign = 'left';
      else if (h === 'justify' || h === 'distributed') td.style.textAlign = 'justify';
    } else if (isNumeric) {
      td.style.textAlign = 'right';
    }

    if (align.vertical) {
      if (align.vertical === 'top') td.style.verticalAlign = 'top';
      else if (align.vertical === 'center') td.style.verticalAlign = 'middle';
      else if (align.vertical === 'bottom') td.style.verticalAlign = 'bottom';
    } else {
      td.style.verticalAlign = 'middle';
    }

    if (align.wrapText) {
      td.style.whiteSpace = 'pre-wrap';
      td.style.wordBreak = 'break-word';
    }

    if (align.indent > 0) {
      const pad = 8 + Math.min(align.indent, 10) * 12;
      if (align.horizontal === 'right') {
        td.style.paddingRight = `${pad}px`;
      } else {
        td.style.paddingLeft = `${pad}px`;
      }
    }
  } else {
    td.style.verticalAlign = 'middle';
  }

  return hasCustomStyle;
}

export function renderRichTextToCell(td, runs) {
  td.textContent = '';
  for (const run of runs) {
    const span = document.createElement('span');
    span.textContent = run.text;
    if (run.font) applyFontToElement(span, run.font);
    td.appendChild(span);
  }
}
