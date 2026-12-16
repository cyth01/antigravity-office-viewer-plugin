import JSZip from 'jszip';

const MATHML_NS = 'http://www.w3.org/1998/Math/MathML';
const OMML_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const IMAGE_MIME_BY_EXT = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.bmp': 'image/bmp',
  '.tif': 'image/tiff',
  '.tiff': 'image/tiff',
  '.ico': 'image/x-icon',
};

export function mimeForImagePath(filePath) {
  const lower = String(filePath || '').toLowerCase();
  const dot = lower.lastIndexOf('.');
  return (dot >= 0 && IMAGE_MIME_BY_EXT[lower.slice(dot)]) || 'image/png';
}

function getLocalName(node) {
  if (!node || node.nodeType !== 1) return '';
  if (node.localName) return node.localName;
  const raw = node.tagName || node.nodeName || '';
  const idx = raw.indexOf(':');
  return idx >= 0 ? raw.slice(idx + 1) : raw;
}

function childElements(node) {
  const out = [];
  if (!node || !node.childNodes) return out;
  for (let i = 0; i < node.childNodes.length; i++) {
    const ch = node.childNodes[i];
    if (ch && ch.nodeType === 1) out.push(ch);
  }
  return out;
}

function findChild(node, name) {
  for (const ch of childElements(node)) {
    if (getLocalName(ch) === name) return ch;
  }
  return null;
}

function findChildren(node, name) {
  return childElements(node).filter((ch) => getLocalName(ch) === name);
}

function getAttr(el, localAttrName) {
  if (!el || !el.attributes) return null;
  for (let i = 0; i < el.attributes.length; i++) {
    const attr = el.attributes[i];
    const name =
      attr.localName ||
      (attr.name.includes(':') ? attr.name.split(':').pop() : attr.name);
    if (name === localAttrName) return attr.value;
  }
  return null;
}

const ACCENT_MAP = new Map([
  ['\u0302', '\u02C6'],
  ['^', '\u02C6'],
  ['\u0304', '\u00AF'],
  ['\u0305', '\u00AF'],
  ['\u203E', '\u00AF'],
  ['\u0303', '\u02DC'],
  ['~', '\u02DC'],
  ['\u0307', '\u02D9'],
  ['\u0308', '\u00A8'],
  ['\u20DB', '\u20DB'],
  ['\u0301', '\u00B4'],
  ['\u0300', '`'],
  ['\u030C', '\u02C7'],
  ['\u0306', '\u02D8'],
  ['\u20D7', '\u2192'],
  ['\u20D6', '\u2190'],
  ['\u20E1', '\u2194'],
  ['\u20D0', '\u21BC'],
  ['\u20D1', '\u21C0'],
]);

const OPERATOR_RE =
  /^[+\-−±∓×·⋅÷/*=≠≈≡≃≅∼∝<>≤≥≪≫∈∉∋⊂⊃⊆⊇⊄∪∩∧∨¬⇒⇐⇔→←↔↦⟹⟸⟺∀∃∄∅∞∂∇∑∏∐∫∬∭∮∯√∛∜⊕⊗⊙∘∙∗†‡‖∥⊥∠△▽□◇•…⋯⋮⋱()\[\]{}|‖,;:!?'′″‴°]+$/;

const LARGE_OP_CHARS = new Set(['∑', '∏', '∐', '∫', '∬', '∭', '∮', '⋃', '⋂', '⋁', '⋀', '⨁', '⨂']);
const DEFAULT_UNDOVR_OPS = new Set(['∑', '∏', '∐', '⋃', '⋂', '⋁', '⋀', '⨁', '⨂']);

const DOUBLE_STRUCK = {
  A: '𝔸', B: '𝔹', C: 'ℂ', D: '𝔻', E: '𝔼', F: '𝔽', G: '𝔾', H: 'ℍ', I: '𝕀', J: '𝕁', K: '𝕂', L: '𝕃', M: '𝕄',
  N: 'ℕ', O: '𝕆', P: 'ℙ', Q: 'ℚ', R: 'ℝ', S: '𝕊', T: '𝕋', U: '𝕌', V: '𝕍', W: '𝕎', X: '𝕏', Y: '𝕐', Z: 'ℤ',
  a: '𝕒', b: '𝕓', c: '𝕔', d: '𝕕', e: '𝕖', f: '𝕗', g: '𝕘', h: '𝕙', i: '𝕚', j: '𝕛', k: '𝕜', l: '𝕝', m: '𝕞',
  n: '𝕟', o: '𝕠', p: '𝕡', q: '𝕢', r: '𝕣', s: '𝕤', t: '𝕥', u: '𝕦', v: '𝕧', w: '𝕨', x: '𝕩', y: '𝕪', z: '𝕫',
};

const SCRIPT_MAP = {
  A: '𝒜', B: 'ℬ', C: '𝒞', D: '𝒟', E: 'ℰ', F: 'ℱ', G: '𝒢', H: 'ℋ', I: 'ℐ', J: '𝒥', K: '𝒦', L: 'ℒ', M: 'ℳ',
  N: '𝒩', O: '𝒪', P: '𝒫', Q: '𝒬', R: 'ℛ', S: '𝒮', T: '𝒯', U: '𝒰', V: '𝒱', W: '𝒲', X: '𝒳', Y: '𝒴', Z: '𝒵',
  a: '𝒶', b: '𝒷', c: '𝒸', d: '𝒹', e: 'ℯ', f: '𝒻', g: 'ℊ', h: '𝒽', i: '𝒾', j: '𝒿', k: '𝓀', l: '𝓁', m: '𝓂',
  n: '𝓃', o: 'ℴ', p: '𝓅', q: '𝓆', r: '𝓇', s: '𝓈', t: '𝓉', u: '𝓊', v: '𝓋', w: '𝓌', x: '𝓍', y: '𝓎', z: '𝓏',
};

const FRAKTUR_MAP = {
  A: '𝔄', B: '𝔅', C: 'ℭ', D: '𝔇', E: '𝔈', F: '𝔉', G: '𝔊', H: 'ℌ', I: 'ℑ', J: '𝔍', K: '𝔎', L: '𝔏', M: '𝔐',
  N: '𝔑', O: '𝔒', P: '𝔓', Q: '𝔔', R: 'ℜ', S: '𝔖', T: '𝔗', U: '𝔘', V: '𝔙', W: '𝔚', X: '𝔛', Y: '𝔜', Z: 'ℨ',
};

function isTruthyProp(el, defaultWhenPresent = true) {
  if (!el) return false;
  const val = getAttr(el, 'val');
  if (val === null) return defaultWhenPresent;
  const norm = val.toLowerCase();
  return norm === '1' || norm === 'on' || norm === 'true';
}

function mapAlphabet(text, map) {
  let out = '';
  for (const ch of text) out += map[ch] || ch;
  return out;
}

function createMml(doc, tag, attrs, children) {
  const el = doc.createElementNS(MATHML_NS, tag);
  if (attrs) {
    for (const [k, v] of Object.entries(attrs)) {
      if (v !== undefined && v !== null) el.setAttribute(k, String(v));
    }
  }
  if (children) {
    for (const ch of children) {
      if (ch === null || ch === undefined) continue;
      if (typeof ch === 'string') el.appendChild(doc.createTextNode(ch));
      else el.appendChild(ch);
    }
  }
  return el;
}

function wrapMrow(doc, nodes) {
  if (!nodes || nodes.length === 0) return createMml(doc, 'mrow');
  if (nodes.length === 1) return nodes[0];
  return createMml(doc, 'mrow', null, nodes);
}

function parseMathRunProps(rNode) {
  const props = { nor: false, sty: null, scr: null, wBold: false, wItalic: false };
  for (const ch of childElements(rNode)) {
    if (getLocalName(ch) !== 'rPr') continue;
    const ns = ch.namespaceURI || '';
    const isMathRPr =
      ns === OMML_NS ||
      ch.prefix === 'm' ||
      findChild(ch, 'sty') ||
      findChild(ch, 'nor') ||
      findChild(ch, 'scr');
    if (isMathRPr) {
      for (const p of childElements(ch)) {
        const pln = getLocalName(p);
        if (pln === 'nor') props.nor = isTruthyProp(p, true);
        else if (pln === 'sty') props.sty = getAttr(p, 'val');
        else if (pln === 'scr') props.scr = getAttr(p, 'val');
      }
    } else {
      for (const p of childElements(ch)) {
        const pln = getLocalName(p);
        if (pln === 'b') props.wBold = isTruthyProp(p, true);
        else if (pln === 'i') props.wItalic = isTruthyProp(p, true);
      }
    }
  }
  return props;
}

function convertMathRun(doc, rNode) {
  const props = parseMathRunProps(rNode);
  const textParts = [];
  for (const ch of childElements(rNode)) {
    const ln = getLocalName(ch);
    if (ln === 't') textParts.push(ch.textContent || '');
    else if (ln === 'tab') textParts.push('\u2003');
    else if (ln === 'br') textParts.push(' ');
  }
  let raw = textParts.join('');
  if (!raw) return null;

  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    if (raw.includes('\u2009') || raw.includes('\u200A')) return createMml(doc, 'mspace', { width: '0.167em' });
    if (raw.includes('\u2002') || raw.includes('\u2003')) return createMml(doc, 'mspace', { width: '0.5em' });
    return createMml(doc, 'mspace', { width: '0.25em' });
  }

  if (props.scr === 'double-struck') raw = mapAlphabet(raw, DOUBLE_STRUCK);
  else if (props.scr === 'script') raw = mapAlphabet(raw, SCRIPT_MAP);
  else if (props.scr === 'fraktur') raw = mapAlphabet(raw, FRAKTUR_MAP);

  const styles = [];
  const isBold = props.sty === 'b' || props.sty === 'bi' || props.wBold;
  const isPlain = props.sty === 'p' || props.nor;
  const isBoldItalic = props.sty === 'bi';

  if (isBold) styles.push('font-weight:700');
  if (props.scr === 'sans-serif') styles.push('font-family:var(--font-sans,system-ui,sans-serif)');
  else if (props.scr === 'monospace') styles.push('font-family:ui-monospace,SFMono-Regular,Menlo,monospace');

  const hasCjk = /[\u3000-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF]/.test(raw);
  const hasInternalSpace = /\s/.test(trimmed);

  if (props.nor || hasCjk || (hasInternalSpace && !OPERATOR_RE.test(trimmed))) {
    const attrs = {};
    if (styles.length) attrs.style = styles.join(';');
    return createMml(doc, 'mtext', attrs, [raw.replace(/^ | $/g, '\u00A0')]);
  }

  if (/^[0-9]+(\.[0-9]+)?$/.test(trimmed)) {
    const attrs = {};
    if (styles.length) attrs.style = styles.join(';');
    return createMml(doc, 'mn', attrs, [trimmed]);
  }

  if (OPERATOR_RE.test(trimmed)) {
    const opText = trimmed === '-' ? '\u2212' : trimmed;
    const attrs = {};
    if (LARGE_OP_CHARS.has(opText)) attrs.largeop = 'true';
    if (/^[()\[\]{}|]$/.test(opText)) attrs.stretchy = 'false';
    if (styles.length) attrs.style = styles.join(';');
    return createMml(doc, 'mo', attrs, [opText]);
  }

  const attrs = {};
  if (isPlain || (isBold && !isBoldItalic && !props.wItalic)) {
    attrs.mathvariant = 'normal';
    styles.push('font-style:normal');
  } else if (trimmed.length > 1) {
    const knownFuncs = new Set([
      'sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan',
      'sinh', 'cosh', 'tanh', 'ln', 'log', 'exp', 'lim', 'min', 'max', 'arg',
      'det', 'dim', 'gcd', 'ker', 'sup', 'inf', 'Pr', 'Re', 'Im', 'mod', 'sgn',
      'var', 'cov', 'std', 'DFT', 'IDFT', 'FFT', 'IFFT', 'MSE', 'PSNR', 'SNR',
    ]);
    if (knownFuncs.has(trimmed)) {
      attrs.mathvariant = 'normal';
      styles.push('font-style:normal');
    } else {
      styles.push('font-style:italic');
    }
  }
  if (styles.length) attrs.style = styles.join(';');
  return createMml(doc, 'mi', attrs, [trimmed]);
}

function convertChildren(doc, container) {
  const out = [];
  if (!container) return out;
  for (const ch of childElements(container)) {
    const converted = convertMathNode(doc, ch);
    if (!converted) continue;
    if (Array.isArray(converted)) out.push(...converted);
    else out.push(converted);
  }
  return out;
}

function convertFraction(doc, fNode) {
  const fPr = findChild(fNode, 'fPr');
  const typeEl = fPr ? findChild(fPr, 'type') : null;
  const fType = typeEl ? getAttr(typeEl, 'val') : 'bar';
  const num = wrapMrow(doc, convertChildren(doc, findChild(fNode, 'num')));
  const den = wrapMrow(doc, convertChildren(doc, findChild(fNode, 'den')));
  if (fType === 'lin') {
    return createMml(doc, 'mrow', null, [num, createMml(doc, 'mo', null, ['/']), den]);
  }
  const attrs = {};
  if (fType === 'noBar') attrs.linethickness = '0';
  return createMml(doc, 'mfrac', attrs, [num, den]);
}

function convertRadical(doc, radNode) {
  const radPr = findChild(radNode, 'radPr');
  const degHideEl = radPr ? findChild(radPr, 'degHide') : null;
  const hideDeg = isTruthyProp(degHideEl, true);
  const degNodes = convertChildren(doc, findChild(radNode, 'deg'));
  const baseNodes = convertChildren(doc, findChild(radNode, 'e'));
  if (hideDeg || degNodes.length === 0) {
    return createMml(doc, 'msqrt', null, baseNodes.length ? baseNodes : [createMml(doc, 'mrow')]);
  }
  return createMml(doc, 'mroot', null, [wrapMrow(doc, baseNodes), wrapMrow(doc, degNodes)]);
}

function convertNary(doc, naryNode) {
  const naryPr = findChild(naryNode, 'naryPr');
  const chrEl = naryPr ? findChild(naryPr, 'chr') : null;
  const limLocEl = naryPr ? findChild(naryPr, 'limLoc') : null;
  const subHideEl = naryPr ? findChild(naryPr, 'subHide') : null;
  const supHideEl = naryPr ? findChild(naryPr, 'supHide') : null;

  const opChar = (chrEl && getAttr(chrEl, 'val')) || '\u222B';
  const limLoc =
    (limLocEl && getAttr(limLocEl, 'val')) ||
    (DEFAULT_UNDOVR_OPS.has(opChar) ? 'undOvr' : 'subSup');
  const subHide = isTruthyProp(subHideEl, true);
  const supHide = isTruthyProp(supHideEl, true);

  const subNodes = subHide ? [] : convertChildren(doc, findChild(naryNode, 'sub'));
  const supNodes = supHide ? [] : convertChildren(doc, findChild(naryNode, 'sup'));
  const baseNodes = convertChildren(doc, findChild(naryNode, 'e'));

  const useUnderOver = limLoc === 'undOvr';
  const opEl = createMml(doc, 'mo', { largeop: 'true', movablelimits: useUnderOver ? 'true' : 'false' }, [opChar]);

  let naryHead;
  if (subNodes.length && supNodes.length) {
    naryHead = createMml(doc, useUnderOver ? 'munderover' : 'msubsup', null, [
      opEl,
      wrapMrow(doc, subNodes),
      wrapMrow(doc, supNodes),
    ]);
  } else if (subNodes.length) {
    naryHead = createMml(doc, useUnderOver ? 'munder' : 'msub', null, [opEl, wrapMrow(doc, subNodes)]);
  } else if (supNodes.length) {
    naryHead = createMml(doc, useUnderOver ? 'mover' : 'msup', null, [opEl, wrapMrow(doc, supNodes)]);
  } else {
    naryHead = opEl;
  }

  return createMml(doc, 'mrow', null, [naryHead, ...baseNodes]);
}

function convertDelimiter(doc, dNode) {
  const dPr = findChild(dNode, 'dPr');
  const begEl = dPr ? findChild(dPr, 'begChr') : null;
  const endEl = dPr ? findChild(dPr, 'endChr') : null;
  const sepEl = dPr ? findChild(dPr, 'sepChr') : null;

  const begChr = begEl ? getAttr(begEl, 'val') ?? '' : '(';
  const endChr = endEl ? getAttr(endEl, 'val') ?? '' : ')';
  const sepChr = sepEl ? getAttr(sepEl, 'val') ?? '' : '|';

  const eNodes = findChildren(dNode, 'e');
  const children = [];
  if (begChr) children.push(createMml(doc, 'mo', { stretchy: 'true', fence: 'true' }, [begChr]));
  eNodes.forEach((eEl, idx) => {
    if (idx > 0 && sepChr) {
      children.push(createMml(doc, 'mo', { stretchy: 'true', separator: 'true' }, [sepChr]));
    }
    children.push(...convertChildren(doc, eEl));
  });
  if (endChr) children.push(createMml(doc, 'mo', { stretchy: 'true', fence: 'true' }, [endChr]));
  return createMml(doc, 'mrow', null, children);
}

function convertAccent(doc, accNode) {
  const accPr = findChild(accNode, 'accPr');
  const chrEl = accPr ? findChild(accPr, 'chr') : null;
  const rawChr = (chrEl && getAttr(chrEl, 'val')) || '\u0302';
  const mappedChr = ACCENT_MAP.get(rawChr) || rawChr;
  const base = wrapMrow(doc, convertChildren(doc, findChild(accNode, 'e')));
  return createMml(doc, 'mover', { accent: 'true' }, [base, createMml(doc, 'mo', { stretchy: 'true' }, [mappedChr])]);
}

function convertBar(doc, barNode) {
  const barPr = findChild(barNode, 'barPr');
  const posEl = barPr ? findChild(barPr, 'pos') : null;
  const pos = (posEl && getAttr(posEl, 'val')) || 'top';
  const base = wrapMrow(doc, convertChildren(doc, findChild(barNode, 'e')));
  const op = createMml(doc, 'mo', { stretchy: 'true' }, ['\u00AF']);
  return pos === 'bot'
    ? createMml(doc, 'munder', { accentunder: 'true' }, [base, op])
    : createMml(doc, 'mover', { accent: 'true' }, [base, op]);
}

function convertGroupChr(doc, gNode) {
  const pr = findChild(gNode, 'groupChrPr');
  const chrEl = pr ? findChild(pr, 'chr') : null;
  const posEl = pr ? findChild(pr, 'pos') : null;
  const chr = (chrEl && getAttr(chrEl, 'val')) || '\u23DF';
  const pos = (posEl && getAttr(posEl, 'val')) || 'bot';
  const base = wrapMrow(doc, convertChildren(doc, findChild(gNode, 'e')));
  const op = createMml(doc, 'mo', { stretchy: 'true' }, [chr]);
  return createMml(doc, pos === 'top' ? 'mover' : 'munder', null, [base, op]);
}

function convertMatrix(doc, mNode) {
  const rows = [];
  for (const mr of findChildren(mNode, 'mr')) {
    const cells = findChildren(mr, 'e').map((eEl) => createMml(doc, 'mtd', null, convertChildren(doc, eEl)));
    rows.push(createMml(doc, 'mtr', null, cells));
  }
  return createMml(doc, 'mtable', null, rows);
}

function convertEqArr(doc, eqNode) {
  const rows = [];
  for (const eEl of findChildren(eqNode, 'e')) {
    rows.push(createMml(doc, 'mtr', null, [createMml(doc, 'mtd', null, convertChildren(doc, eEl))]));
  }
  return createMml(doc, 'mtable', { columnalign: 'left' }, rows);
}

function convertMathNode(doc, node) {
  const ln = getLocalName(node);
  switch (ln) {
    case 'r': return convertMathRun(doc, node);
    case 'f': return convertFraction(doc, node);
    case 'sSub':
      return createMml(doc, 'msub', null, [
        wrapMrow(doc, convertChildren(doc, findChild(node, 'e'))),
        wrapMrow(doc, convertChildren(doc, findChild(node, 'sub'))),
      ]);
    case 'sSup':
      return createMml(doc, 'msup', null, [
        wrapMrow(doc, convertChildren(doc, findChild(node, 'e'))),
        wrapMrow(doc, convertChildren(doc, findChild(node, 'sup'))),
      ]);
    case 'sSubSup':
      return createMml(doc, 'msubsup', null, [
        wrapMrow(doc, convertChildren(doc, findChild(node, 'e'))),
        wrapMrow(doc, convertChildren(doc, findChild(node, 'sub'))),
        wrapMrow(doc, convertChildren(doc, findChild(node, 'sup'))),
      ]);
    case 'sPre':
      return createMml(doc, 'mmultiscripts', null, [
        wrapMrow(doc, convertChildren(doc, findChild(node, 'e'))),
        createMml(doc, 'mprescripts'),
        wrapMrow(doc, convertChildren(doc, findChild(node, 'sub'))),
        wrapMrow(doc, convertChildren(doc, findChild(node, 'sup'))),
      ]);
    case 'rad': return convertRadical(doc, node);
    case 'nary': return convertNary(doc, node);
    case 'd': return convertDelimiter(doc, node);
    case 'acc': return convertAccent(doc, node);
    case 'bar': return convertBar(doc, node);
    case 'limLow':
      return createMml(doc, 'munder', null, [
        wrapMrow(doc, convertChildren(doc, findChild(node, 'e'))),
        wrapMrow(doc, convertChildren(doc, findChild(node, 'lim'))),
      ]);
    case 'limUpp':
      return createMml(doc, 'mover', null, [
        wrapMrow(doc, convertChildren(doc, findChild(node, 'e'))),
        wrapMrow(doc, convertChildren(doc, findChild(node, 'lim'))),
      ]);
    case 'func':
      return createMml(doc, 'mrow', null, [
        wrapMrow(doc, convertChildren(doc, findChild(node, 'fName'))),
        createMml(doc, 'mo', null, ['\u2061']),
        wrapMrow(doc, convertChildren(doc, findChild(node, 'e'))),
      ]);
    case 'm': return convertMatrix(doc, node);
    case 'eqArr': return convertEqArr(doc, node);
    case 'groupChr': return convertGroupChr(doc, node);
    case 'box': return wrapMrow(doc, convertChildren(doc, findChild(node, 'e')));
    case 'borderBox':
      return createMml(
        doc,
        'mrow',
        { style: 'border:1px solid currentColor;padding:0.12em 0.28em;display:inline-block' },
        convertChildren(doc, findChild(node, 'e'))
      );
    case 'phant': {
      const pr = findChild(node, 'phantPr');
      const showEl = pr ? findChild(pr, 'show') : null;
      const show = showEl ? isTruthyProp(showEl, true) : false;
      const inner = convertChildren(doc, findChild(node, 'e'));
      return show ? wrapMrow(doc, inner) : createMml(doc, 'mphantom', null, inner);
    }
    case 'oMath':
    case 'e':
    case 'num':
    case 'den':
    case 'sub':
    case 'sup':
    case 'deg':
    case 'lim':
    case 'fName':
      return convertChildren(doc, node);
    case 'oMathParaPr': case 'rPr': case 'fPr': case 'radPr': case 'naryPr':
    case 'dPr': case 'accPr': case 'barPr': case 'mPr': case 'eqArrPr':
    case 'groupChrPr': case 'sSubPr': case 'sSupPr': case 'sSubSupPr': case 'sPrePr':
    case 'limLowPr': case 'limUppPr': case 'funcPr': case 'boxPr': case 'borderBoxPr':
    case 'phantPr': case 'ctrlPr': case 'argPr':
      return null;
    default:
      return convertChildren(doc, node);
  }
}

export function convertOmmlNodeToMathML(targetDoc, ommlNode) {
  const ln = getLocalName(ommlNode);
  if (ln === 'oMathPara') {
    const pr = findChild(ommlNode, 'oMathParaPr');
    const jcEl = pr ? findChild(pr, 'jc') : null;
    const align = (jcEl && getAttr(jcEl, 'val')) || 'center';
    const oMaths = findChildren(ommlNode, 'oMath');
    if (oMaths.length <= 1) {
      const inner = oMaths.length === 1 ? convertChildren(targetDoc, oMaths[0]) : convertChildren(targetDoc, ommlNode);
      const mathEl = createMml(targetDoc, 'math', { xmlns: MATHML_NS, display: 'block' }, inner);
      return { element: mathEl, display: 'block', align };
    }
    const wrap = targetDoc.createElement('div');
    wrap.className = 'omml-para-stack';
    for (const om of oMaths) {
      wrap.appendChild(createMml(targetDoc, 'math', { xmlns: MATHML_NS, display: 'block' }, convertChildren(targetDoc, om)));
    }
    return { element: wrap, display: 'block', align };
  }
  const mathEl = createMml(targetDoc, 'math', { xmlns: MATHML_NS, display: 'inline' }, convertChildren(targetDoc, ommlNode));
  return { element: mathEl, display: 'inline', align: null };
}

const BLOCK_CONTAINERS = new Set(['body', 'tc', 'txbxContent', 'hdr', 'ftr', 'footnote', 'endnote']);

function makeNonce() {
  return Math.random().toString(36).slice(2, 8) + Math.random().toString(36).slice(2, 8);
}

function makeWordRun(xmlDoc, tokenText, wrapInParagraph = false) {
  const r = xmlDoc.createElementNS(WORD_NS, 'w:r');
  const t = xmlDoc.createElementNS(WORD_NS, 'w:t');
  t.setAttribute('xml:space', 'preserve');
  t.textContent = tokenText;
  r.appendChild(t);
  if (!wrapInParagraph) return r;
  const p = xmlDoc.createElementNS(WORD_NS, 'w:p');
  p.appendChild(r);
  return p;
}

export async function preprocessDocxOmml(arrayBuffer, targetDoc = document) {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const nonce = makeNonce();
  const mathMap = new Map();
  let nextId = 0;
  let totalOmathCount = 0;
  let modifiedAny = false;

  const xmlPartNames = Object.keys(zip.files).filter((name) => {
    if (zip.files[name].dir) return false;
    return /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(name);
  });

  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  for (const partName of xmlPartNames) {
    const rawXml = await zip.file(partName).async('string');
    if (!rawXml.includes('oMath')) continue;
    const cleanXml = rawXml.replace(/^\uFEFF/, '').replace(/^\s*<\?xml[^?]*\?>\s*/i, '');
    const xmlDoc = parser.parseFromString(cleanXml, 'application/xml');
    if (xmlDoc.getElementsByTagName('parsererror').length > 0) continue;

    const targets = [];
    function walk(node) {
      if (!node || node.nodeType !== 1) return;
      const ln = getLocalName(node);
      if (ln === 'oMathPara') {
        targets.push({ node, isPara: true });
        return;
      }
      if (ln === 'oMath') {
        targets.push({ node, isPara: false });
        return;
      }
      const children = node.childNodes;
      for (let i = 0; i < children.length; i++) {
        if (children[i].nodeType === 1) walk(children[i]);
      }
    }
    walk(xmlDoc.documentElement);
    if (!targets.length) continue;

    for (const { node, isPara } of targets) {
      const parent = node.parentNode;
      if (!parent) continue;
      const token = `\u27E6OMML_${nonce}_${nextId++}\u27E7`;
      const converted = convertOmmlNodeToMathML(targetDoc, node);
      let countHere = 1;
      if (isPara) {
        let nested = 0;
        for (let i = 0; i < node.childNodes.length; i++) {
          if (getLocalName(node.childNodes[i]) === 'oMath') nested++;
        }
        countHere = Math.max(1, nested);
      }
      totalOmathCount += countHere;
      mathMap.set(token, converted);
      const needsParagraph = BLOCK_CONTAINERS.has(getLocalName(parent));
      parent.replaceChild(makeWordRun(xmlDoc, token, needsParagraph), node);
      modifiedAny = true;
    }
    zip.file(partName, serializer.serializeToString(xmlDoc));
  }

  let patchedData = arrayBuffer;
  if (modifiedAny) {
    patchedData = await zip.generateAsync({ type: 'uint8array', compression: 'STORE' });
  }
  return { patchedData, mathMap, nonce, totalOmathCount };
}

export function hydrateOmmlPlaceholders(rootEl, targetDoc, mathMap, nonce) {
  if (!mathMap || mathMap.size === 0) return 0;
  const tokenRe = new RegExp(`\\u27E6OMML_${nonce}_\\d+\\u27E7`, 'g');
  const textNodes = [];
  const walker = targetDoc.createTreeWalker(rootEl, 4 /* SHOW_TEXT */);
  let cur;
  while ((cur = walker.nextNode())) {
    if (cur.nodeValue && cur.nodeValue.includes(`\u27E6OMML_${nonce}_`)) {
      textNodes.push(cur);
    }
  }

  let replacedCount = 0;
  for (const textNode of textNodes) {
    const text = textNode.nodeValue || '';
    tokenRe.lastIndex = 0;
    let lastIdx = 0;
    let match;
    const frag = targetDoc.createDocumentFragment();
    let matchedAny = false;

    while ((match = tokenRe.exec(text)) !== null) {
      const entry = mathMap.get(match[0]);
      if (!entry) continue;
      matchedAny = true;
      if (match.index > lastIdx) {
        frag.appendChild(targetDoc.createTextNode(text.slice(lastIdx, match.index)));
      }
      const wrap = targetDoc.createElement('span');
      wrap.className = entry.display === 'block' ? 'omml-block-math' : 'omml-inline-math';
      if (entry.display === 'block') {
        wrap.style.textAlign = entry.align === 'left' || entry.align === 'right' ? entry.align : 'center';
      }
      wrap.appendChild(entry.element.cloneNode(true));
      frag.appendChild(wrap);
      replacedCount++;
      lastIdx = match.index + match[0].length;
    }

    if (matchedAny) {
      if (lastIdx < text.length) {
        frag.appendChild(targetDoc.createTextNode(text.slice(lastIdx)));
      }
      textNode.parentNode?.replaceChild(frag, textNode);
    }
  }
  return replacedCount;
}

export function sanitizeDocxDom(rootEl) {
  for (const el of rootEl.querySelectorAll('script, iframe, object, embed, base, meta')) {
    el.remove();
  }
  for (const el of rootEl.querySelectorAll('*')) {
    if (!el.attributes) continue;
    for (let i = el.attributes.length - 1; i >= 0; i--) {
      if (el.attributes[i].name.toLowerCase().startsWith('on')) {
        el.removeAttribute(el.attributes[i].name);
      }
    }
  }
  for (const link of rootEl.querySelectorAll('a[href]')) {
    const href = (link.getAttribute('href') || '').trim();
    if (!href) {
      link.removeAttribute('href');
      continue;
    }
    if (href.startsWith('#')) continue;
    if (!/^(https?:|mailto:)/i.test(href)) {
      link.removeAttribute('href');
      continue;
    }
    link.setAttribute('rel', 'noopener noreferrer');
    link.setAttribute('target', '_blank');
  }
}

export function chunkDocxArticles(rootEl, targetDoc = document, targetChunkNodes = 20) {
  const articles = rootEl.querySelectorAll('section.docx > article');
  for (const article of articles) {
    const children = Array.from(article.children);
    if (children.length <= targetChunkNodes + 4) continue;
    const frag = targetDoc.createDocumentFragment();
    let batch = [];
    const flush = () => {
      if (!batch.length) return;
      const chunk = targetDoc.createElement('div');
      chunk.className = 'docx-chunk';
      for (const n of batch) chunk.appendChild(n);
      frag.appendChild(chunk);
      batch = [];
    };
    for (const el of children) {
      const cls = typeof el.className === 'string' ? el.className : '';
      const tag = el.tagName ? el.tagName.toLowerCase() : '';
      const isHeading = /^h[1-6]$/.test(tag) || /\b(heading|title)/i.test(cls);
      const isListItem = cls.includes('docx-num-');
      if (
        (batch.length >= Math.floor(targetChunkNodes * 0.7) && isHeading) ||
        (batch.length >= targetChunkNodes && !isListItem) ||
        batch.length >= targetChunkNodes * 2
      ) {
        flush();
      }
      batch.push(el);
    }
    flush();
    article.appendChild(frag);
  }
}

export function extractWordOutlineAndStats(container) {
  const headings = [];
  const seen = new Set();
  const candidates = container.querySelectorAll(
    "h1, h2, h3, h4, p[class*='heading'], p[class*='Heading'], p[class*='title'], p[class*='Title'], p"
  );
  let idx = 0;
  for (const el of candidates) {
    if (el.closest('table, header, footer')) continue;
    const text = (el.textContent || '').replace(/\s+/g, ' ').trim();
    if (!text || text.length > 100) continue;
    const tag = el.tagName.toLowerCase();
    const cls = typeof el.className === 'string' ? el.className : '';
    let level = 0;
    const m = `${tag} ${cls}`.match(/h(?:eading)?[-_\s]?([1-4])/i);
    if (m) {
      level = Number(m[1]);
    } else if (/title/i.test(cls)) {
      level = 1;
    } else if (tag === 'p') {
      const isZhHeading = /^(第[一二三四五六七八九十百零\d]+[章节部分条款]|[一二三四五六七八九十]+、|\d+\.\d*\s+\S)/.test(text);
      const hasStrong = Boolean(el.querySelector('strong, b'));
      if (isZhHeading && (hasStrong || text.length <= 42)) {
        level = text.startsWith('第') ? 1 : 2;
      }
    }
    if (!level) continue;
    const dedupKey = `${level}:${text}`;
    if (seen.has(dedupKey)) continue;
    seen.add(dedupKey);
    const id = `ov-heading-${idx++}`;
    el.setAttribute('data-outline-id', id);
    headings.push({ id, level, text, element: el });
    if (headings.length >= 120) break;
  }

  const pages = container.querySelectorAll('section.docx').length || 1;
  const rawText = container.innerText || container.textContent || '';
  const cjkCount = (rawText.match(/[\u4e00-\u9fff\u3400-\u4dbf]/g) || []).length;
  const latinWords = (rawText.replace(/[\u4e00-\u9fff\u3400-\u4dbf]/g, ' ').match(/[A-Za-z0-9_'-]+/g) || []).length;
  const wordsApprox = cjkCount + latinWords;
  return { headings, pages, wordsApprox };
}
