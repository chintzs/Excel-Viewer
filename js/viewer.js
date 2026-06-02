'use strict';

/* ── State ──────────────────────────────────────────────────────────── */
const state = {
  workbook:        null,
  rawBuffer:       null,
  zipEntries:      null,
  themeColors:     [],
  styles:          null,        // parsed from xl/styles.xml
  sheetFilePaths:  {},          // SheetName → 'xl/worksheets/sheetN.xml'
  sheetStyleMaps:  {},          // SheetName → {addr: styleIdx}
  filters:         {},          // colIdx → Set<string> of allowed values (absent = no filter)
  colValues:       {},          // colIdx → Set<string> of unique values in current sheet
  autoFilter:      null,        // { row, minCol, maxCol } from sheet's <autoFilter> element
  currentSheet:    null,
  selectedCell:    null,
  searchMatches:   [],
  searchIndex:     -1,
  zoom:            100,
};

/* ── DOM refs ───────────────────────────────────────────────────────── */
const $ = id => document.getElementById(id);
const splash       = $('splash');
const viewer       = $('viewer');
const dropZone     = $('drop-zone');
const fileInput    = $('file-input');
const excelTable   = $('excel-table');
const tabBar       = $('tab-bar');
const nameBox      = $('name-box');
const formulaValue = $('formula-value');
const searchInput  = $('search-input');
const searchCount  = $('search-count');
const loading      = $('loading');
const fileName     = $('file-name');
const fileInfo     = $('file-info');
const statusCell   = $('status-cell');
const statusDims   = $('status-dims');
const statusZoom   = $('status-zoom');

/* ══════════════════════════════════════════════════════════════════════
   ZIP  (browser-native DecompressionStream, no external libs)
   ══════════════════════════════════════════════════════════════════════ */
function parseZipEntries(buf) {
  const dv = new DataView(buf), dec = new TextDecoder();
  let eocd = -1;
  for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 65558); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) return new Map();
  const cdOff = dv.getUint32(eocd + 16, true), n = dv.getUint16(eocd + 10, true);
  const map = new Map();
  let p = cdOff;
  for (let i = 0; i < n; i++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true), compSz = dv.getUint32(p + 20, true);
    const uncompSz = dv.getUint32(p + 24, true), nl = dv.getUint16(p + 28, true);
    const el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
    const off = dv.getUint32(p + 42, true);
    map.set(dec.decode(new Uint8Array(buf, p + 46, nl)), { method, compSz, uncompSz, off });
    p += 46 + nl + el + cl;
  }
  return map;
}

async function readZipData(entry) {
  const dv = new DataView(state.rawBuffer), p = entry.off;
  if (dv.getUint32(p, true) !== 0x04034b50) return null;
  const nl = dv.getUint16(p + 26, true), el = dv.getUint16(p + 28, true);
  const start = p + 30 + nl + el;
  const comp = new Uint8Array(state.rawBuffer, start, entry.compSz);
  if (entry.method === 0) return comp.slice();
  if (entry.method !== 8) return null;
  const ds = new DecompressionStream('deflate-raw');
  const w = ds.writable.getWriter(), r = ds.readable.getReader();
  w.write(comp); w.close();
  const chunks = []; let len = 0;
  for (;;) { const { done, value } = await r.read(); if (done) break; chunks.push(value); len += value.length; }
  const out = new Uint8Array(len); let off = 0;
  for (const c of chunks) { out.set(c, off); off += c.length; }
  return out;
}

async function zipText(path) {
  const e = state.zipEntries.get(path); if (!e) return null;
  const d = await readZipData(e); return d ? new TextDecoder().decode(d) : null;
}
async function zipBin(path) {
  const e = state.zipEntries.get(path); if (!e) return null;
  return readZipData(e);
}

/* ══════════════════════════════════════════════════════════════════════
   THEME COLORS
   ══════════════════════════════════════════════════════════════════════ */
const THEME_SLOTS = ['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];

async function extractThemeColors() {
  const xml = await zipText('xl/theme/theme1.xml');
  if (!xml) return [];
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  return THEME_SLOTS.map(slot => {
    const all = doc.getElementsByTagName('*');
    for (let i = 0; i < all.length; i++) {
      if (all[i].localName !== slot) continue;
      for (let j = 0; j < all[i].children.length; j++) {
        const ln = all[i].children[j].localName;
        if (ln === 'srgbClr') return '#' + all[i].children[j].getAttribute('val');
        if (ln === 'sysClr')  return '#' + (all[i].children[j].getAttribute('lastClr') || '000000');
      }
    }
    return '#000000';
  });
}

function applyTint(hex, tint) {
  if (!tint) return hex;
  const ri = parseInt(hex.slice(1,3),16)/255, gi = parseInt(hex.slice(3,5),16)/255, bi = parseInt(hex.slice(5,7),16)/255;
  const max = Math.max(ri,gi,bi), min = Math.min(ri,gi,bi);
  let h = 0, s = 0, l = (max+min)/2;
  if (max !== min) {
    const d = max-min; s = l > 0.5 ? d/(2-max-min) : d/(max+min);
    switch(max) { case ri: h=((gi-bi)/d+(gi<bi?6:0))/6; break; case gi: h=((bi-ri)/d+2)/6; break; case bi: h=((ri-gi)/d+4)/6; break; }
  }
  const newL = Math.max(0,Math.min(1, tint>=0 ? l+(1-l)*tint : l*(1+tint)));
  const hue2rgb=(p,q,t)=>{if(t<0)t+=1;if(t>1)t-=1;if(t<1/6)return p+(q-p)*6*t;if(t<1/2)return q;if(t<2/3)return p+(q-p)*(2/3-t)*6;return p;};
  let nr,ng,nb;
  if (s===0){nr=ng=nb=newL;}else{const q=newL<0.5?newL*(1+s):newL+s-newL*s,pp=2*newL-q;nr=hue2rgb(pp,q,h+1/3);ng=hue2rgb(pp,q,h);nb=hue2rgb(pp,q,h-1/3);}
  const h2=x=>Math.round(x*255).toString(16).padStart(2,'0');
  return '#'+h2(nr)+h2(ng)+h2(nb);
}

/* ══════════════════════════════════════════════════════════════════════
   COLOR  (fixed indexed palette — indices 8-15 repeat 0-7 per OOXML spec)
   ══════════════════════════════════════════════════════════════════════ */
const INDEXED_PALETTE = [
  '#000000','#FFFFFF','#FF0000','#00FF00','#0000FF','#FFFF00','#FF00FF','#00FFFF', // 0-7
  '#000000','#FFFFFF','#FF0000','#00FF00','#0000FF','#FFFF00','#FF00FF','#00FFFF', // 8-15 (repeat)
  '#800000','#008000','#000080','#808000','#800080','#008080','#C0C0C0','#808080', // 16-23
  '#9999FF','#993366','#FFFFCC','#CCFFFF','#660066','#FF8080','#0066CC','#CCCCFF', // 24-31
  '#000080','#FF00FF','#FFFF00','#00FFFF','#800080','#800000','#008080','#0000FF', // 32-39
  '#00CCFF','#CCFFFF','#CCFFCC','#FFFF99','#99CCFF','#FF99CC','#CC99FF','#FFCC99', // 40-47
  '#3366FF','#33CCCC','#99CC00','#FFCC00','#FF9900','#FF6600','#666699','#969696', // 48-55
  '#003366','#339966','#003300','#333300','#993300','#993366','#333399','#333333', // 56-63
];

function resolveColor(c) {
  if (!c) return null;
  if (c.rgb) { const h = c.rgb.length === 8 ? c.rgb.slice(2) : c.rgb; return '#' + h; }
  if (c.theme != null) { const base = state.themeColors[c.theme]; return base ? (c.tint ? applyTint(base, c.tint) : base) : null; }
  if (c.indexed != null && c.indexed !== 64 && c.indexed !== 65) return INDEXED_PALETTE[c.indexed] || null;
  return null;
}

/* ══════════════════════════════════════════════════════════════════════
   STYLES  — parse xl/styles.xml ourselves (SheetJS returns cell.s as
   a numeric index, not a resolved object, so we do the lookup ourselves)
   ══════════════════════════════════════════════════════════════════════ */
function parseColorAttr(el) {
  if (!el) return null;
  const rgb = el.getAttribute('rgb'), idx = el.getAttribute('indexed'),
        theme = el.getAttribute('theme'), tint = el.getAttribute('tint');
  if (rgb)   return { rgb };
  if (idx !== null) return { indexed: parseInt(idx) };
  if (theme !== null) return { theme: parseInt(theme), tint: tint ? parseFloat(tint) : 0 };
  return null;
}

function childByLocal(el, name) {
  for (let i = 0; i < el.children.length; i++) if (el.children[i].localName === name) return el.children[i];
  return null;
}
function childrenByLocal(el, name) {
  return Array.from(el.children).filter(c => c.localName === name);
}
function docSection(doc, name) {
  const all = doc.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) if (all[i].localName === name) return all[i];
  return null;
}

async function parseStyles() {
  const xml = await zipText('xl/styles.xml');
  if (!xml) return { cellXfs: [] };
  const doc = new DOMParser().parseFromString(xml, 'application/xml');

  // Fonts
  const fontSec = docSection(doc, 'fonts');
  const fonts = fontSec ? Array.from(fontSec.children).map(f => ({
    name:  childByLocal(f,'name')?.getAttribute('val') || null,
    sz:    parseFloat(childByLocal(f,'sz')?.getAttribute('val') || '11'),
    bold:  !!childByLocal(f,'b'),
    italic:!!childByLocal(f,'i'),
    underline: !!childByLocal(f,'u'),
    strike:!!childByLocal(f,'strike'),
    color: parseColorAttr(childByLocal(f,'color')),
  })) : [];

  // Fills
  const fillSec = docSection(doc, 'fills');
  const fills = fillSec ? Array.from(fillSec.children).map(f => {
    const pf = childByLocal(f, 'patternFill');
    if (!pf) return { patternType: 'none' };
    return { patternType: pf.getAttribute('patternType') || 'none',
             fgColor: parseColorAttr(childByLocal(pf,'fgColor')),
             bgColor: parseColorAttr(childByLocal(pf,'bgColor')) };
  }) : [];

  // Borders
  const parseEdge = el => {
    if (!el) return null;
    const style = el.getAttribute('style'); if (!style) return null;
    return { style, color: parseColorAttr(childByLocal(el,'color')) };
  };
  const borderSec = docSection(doc, 'borders');
  const borders = borderSec ? Array.from(borderSec.children).map(b => ({
    top:    parseEdge(childByLocal(b,'top')),
    bottom: parseEdge(childByLocal(b,'bottom')),
    left:   parseEdge(childByLocal(b,'left')),
    right:  parseEdge(childByLocal(b,'right')),
  })) : [];

  // Helper: extract an <alignment> element — returns null if the element has no
  // meaningful attributes (empty <alignment/> should fall through to parent inheritance)
  const parseAl = el => {
    if (!el) return null;
    const h = el.getAttribute('horizontal') || null;
    const v = el.getAttribute('vertical')   || null;
    const w = el.getAttribute('wrapText') === '1';
    const ind = parseInt(el.getAttribute('indent') || '0');
    if (!h && !v && !w && !ind) return null; // empty element — let parent provide alignment
    return { horizontal: h, vertical: v, wrapText: w, indent: ind };
  };

  // cellStyleXfs — named base styles (e.g. "Normal", "Heading 1").
  // cellXfs entries inherit alignment from these via their xfId when
  // they don't carry their own <alignment> child or have applyAlignment="0".
  const styleXfSec = docSection(doc, 'cellStyleXfs');
  const styleAlignments = styleXfSec
    ? Array.from(styleXfSec.children).map(xf => parseAl(childByLocal(xf, 'alignment')))
    : [];

  // CellXfs — the actual style index table
  const xfSec = docSection(doc, 'cellXfs');
  const cellXfs = xfSec ? Array.from(xfSec.children).map(xf => {
    const fontId   = parseInt(xf.getAttribute('fontId')   || '0');
    const fillId   = parseInt(xf.getAttribute('fillId')   || '0');
    const borderId = parseInt(xf.getAttribute('borderId') || '0');
    const xfId     = parseInt(xf.getAttribute('xfId')     || '0');
    const alEl     = childByLocal(xf, 'alignment');
    const applyAlign = xf.getAttribute('applyAlignment');
    // Use this XF's alignment if: element exists AND applyAlignment is not explicitly "0"
    // Otherwise fall back to the parent named style's alignment
    const localAl = (alEl && applyAlign !== '0') ? parseAl(alEl) : null;
    const alignment = localAl ?? (styleAlignments[xfId] ?? null);
    return {
      font:   fonts[fontId]   || null,
      fill:   fills[fillId]   || null,
      border: borders[borderId] || null,
      alignment,
      numFmtId: parseInt(xf.getAttribute('numFmtId') || '0'),
    };
  }) : [];

  return { fonts, fills, borders, cellXfs };
}

// Parse the raw sheet XML to get per-cell and per-row style indices
async function parseSheetStyleIndices(sheetPath) {
  if (!sheetPath) return { cellStyles: {}, rowStyles: {} };
  const xml = await zipText(sheetPath);
  if (!xml) return { cellStyles: {}, rowStyles: {} };
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const cellStyles = {}, rowStyles = {};

  // Row-level default styles: <row r="1" s="5" customFormat="1">
  let rows = doc.getElementsByTagNameNS(NS, 'row');
  if (!rows || !rows.length) rows = doc.getElementsByTagName('row');
  for (let i = 0; i < rows.length; i++) {
    const rNum = rows[i].getAttribute('r'), s = rows[i].getAttribute('s');
    if (rNum && s !== null && rows[i].getAttribute('customFormat') === '1')
      rowStyles[parseInt(rNum) - 1] = parseInt(s); // convert to 0-based row index
  }

  // Cell-level styles: <c r="B2" s="12">
  let cells = doc.getElementsByTagNameNS(NS, 'c');
  if (!cells || !cells.length) cells = doc.getElementsByTagName('c');
  for (let i = 0; i < cells.length; i++) {
    const ref = cells[i].getAttribute('r'), s = cells[i].getAttribute('s');
    if (ref && s !== null) cellStyles[ref] = parseInt(s);
  }
  return { cellStyles, rowStyles };
}

// Read the <autoFilter ref="..."> element to find where Excel put filter dropdowns
async function parseAutoFilter(sheetPath) {
  if (!sheetPath) return null;
  const xml = await zipText(sheetPath);
  if (!xml) return null;
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const af = doc.getElementsByTagNameNS(NS, 'autoFilter')[0] || doc.getElementsByTagName('autoFilter')[0];
  if (!af) return null;
  const ref = af.getAttribute('ref');
  if (!ref) return null;
  const range = XLSX.utils.decode_range(ref);
  return { row: range.s.r, maxRow: range.e.r, minCol: range.s.c, maxCol: range.e.c };
}

/* ══════════════════════════════════════════════════════════════════════
   STYLE → CSS
   ══════════════════════════════════════════════════════════════════════ */
const BORDER_CSS = {
  thin:'1px solid',hair:'1px solid',medium:'2px solid',thick:'3px solid',
  double:'3px double',dashed:'1px dashed',dotted:'1px dotted',
  dashDot:'1px dashed',dashDotDot:'1px dashed',mediumDashed:'2px dashed',
  mediumDashDot:'2px dashed',slantDashDot:'1px dashed',
};

function edgeCss(e) {
  if (!e?.style) return '';
  return (BORDER_CSS[e.style] || '1px solid') + ' ' + (resolveColor(e.color) || '#666');
}

function buildStyleFromXF(styleIdx, cell) {
  const xf = state.styles?.cellXfs?.[styleIdx];
  if (!xf) return {};
  const css = {};

  // Fill
  const fill = xf.fill;
  if (fill && fill.patternType !== 'none' && fill.patternType !== 'gray125') {
    const bg = resolveColor(fill.fgColor) || resolveColor(fill.bgColor);
    if (bg) css.backgroundColor = bg;
  }

  // Font
  const font = xf.font;
  if (font) {
    if (font.bold)      css.fontWeight = 'bold';
    if (font.italic)    css.fontStyle  = 'italic';
    const d = [font.underline && 'underline', font.strike && 'line-through'].filter(Boolean).join(' ');
    if (d) css.textDecoration = d;
    if (font.sz)   css.fontSize   = Math.round(font.sz * 96 / 72) + 'px';
    if (font.name) css.fontFamily = `"${font.name}",Calibri,sans-serif`;
    const fc = resolveColor(font.color); if (fc) css.color = fc;
  }

  // Alignment
  const al = xf.alignment;
  if (al) {
    const hm = {center:'center',right:'right',left:'left',fill:'left',
                justify:'justify',centerContinuous:'center',distributed:'justify'};
    const vm = {top:'top',center:'middle',bottom:'bottom',justify:'top',distributed:'middle'};
    if (al.horizontal && hm[al.horizontal]) css.textAlign     = hm[al.horizontal];
    if (al.vertical   && vm[al.vertical])   css.verticalAlign  = vm[al.vertical];
    if (al.wrapText) css.whiteSpace  = 'pre-wrap';
    if (al.indent)   css.paddingLeft = (al.indent * 8) + 'px';
  }
  // General alignment fallback by type
  if (!css.textAlign && cell) {
    if (cell.t === 'n' || cell.t === 'd') css.textAlign = 'right';
    else if (cell.t === 'b')              css.textAlign = 'center';
  }

  // Borders
  const b = xf.border;
  if (b) {
    const t=edgeCss(b.top),bo=edgeCss(b.bottom),l=edgeCss(b.left),r=edgeCss(b.right);
    if (t)  css.borderTop    = t;
    if (bo) css.borderBottom = bo;
    if (l)  css.borderLeft   = l;
    if (r)  css.borderRight  = r;
  }

  return css;
}

function cssStr(obj) {
  return Object.entries(obj).map(([k,v])=>k.replace(/([A-Z])/g,m=>'-'+m.toLowerCase())+':'+v).join(';');
}

/* ══════════════════════════════════════════════════════════════════════
   SHEET FILE PATHS  (workbook.xml → per-sheet paths)
   ══════════════════════════════════════════════════════════════════════ */
const RELO_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function getRId(el) {
  // Try namespace-aware, then fallback to iterating attributes
  let v = el.getAttributeNS(RELO_NS, 'id');
  if (v) return v;
  for (let i = 0; i < el.attributes.length; i++) {
    if (el.attributes[i].localName === 'id') return el.attributes[i].value;
  }
  return null;
}
function getREmbed(el) {
  let v = el.getAttributeNS(RELO_NS, 'embed');
  if (v) return v;
  for (let i = 0; i < el.attributes.length; i++) {
    if (el.attributes[i].localName === 'embed') return el.attributes[i].value;
  }
  return null;
}

async function buildSheetFilePaths() {
  const [wbXml, relXml] = await Promise.all([zipText('xl/workbook.xml'), zipText('xl/_rels/workbook.xml.rels')]);
  if (!wbXml || !relXml) return;
  const wbDoc = new DOMParser().parseFromString(wbXml, 'application/xml');
  const relDoc = new DOMParser().parseFromString(relXml, 'application/xml');
  const rIdMap = {};
  Array.from(relDoc.getElementsByTagName('Relationship')).forEach(r => { rIdMap[r.getAttribute('Id')] = r.getAttribute('Target'); });
  Array.from(wbDoc.getElementsByTagName('sheet')).forEach(s => {
    const name = s.getAttribute('name'), rId = getRId(s);
    if (name && rId && rIdMap[rId]) state.sheetFilePaths[name] = 'xl/' + rIdMap[rId];
  });
}

/* ══════════════════════════════════════════════════════════════════════
   IMAGE EXTRACTION
   ══════════════════════════════════════════════════════════════════════ */
const MIME = {jpg:'image/jpeg',jpeg:'image/jpeg',png:'image/png',gif:'image/gif',bmp:'image/bmp',webp:'image/webp'};
const EMU = 9525; // EMU per pixel at 96 DPI

function calcCellPositions(ws) {
  const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
  const cols = ws['!cols'] || [], rows = ws['!rows'] || [];
  const colX = {}, rowY = {};
  let x = 40;
  for (let c = 0; c <= range.e.c + 1; c++) {
    colX[c] = x;
    const ci = cols[c];
    x += ci && ci.wch ? Math.round(ci.wch*7) : ci && ci.wpx ? ci.wpx : 64;
  }
  let y = 25;
  for (let r = 0; r <= range.e.r + 1; r++) {
    rowY[r] = y;
    const ri = rows[r];
    y += ri && ri.hpx ? ri.hpx : 20;
  }
  return { colX, rowY };
}

async function renderImages(sheetName, ws) {
  document.querySelectorAll('.sheet-image').forEach(el => { if (el.src?.startsWith('blob:')) URL.revokeObjectURL(el.src); el.remove(); });
  const sheetPath = state.sheetFilePaths[sheetName];
  if (!sheetPath) return;

  const parts = sheetPath.split('/'), fn = parts.pop();
  const relsText = await zipText(parts.join('/') + '/_rels/' + fn + '.rels');
  if (!relsText) return;

  const relsDoc = new DOMParser().parseFromString(relsText, 'application/xml');
  let drawTarget = null;
  Array.from(relsDoc.getElementsByTagName('Relationship')).forEach(r => {
    if (!drawTarget && (r.getAttribute('Type') || '').endsWith('/drawing')) drawTarget = r.getAttribute('Target');
  });
  if (!drawTarget) return;

  const drawFile = drawTarget.split('/').pop();
  const [drawXml, drawRelsXml] = await Promise.all([
    zipText('xl/drawings/' + drawFile),
    zipText('xl/drawings/_rels/' + drawFile + '.rels'),
  ]);
  if (!drawXml) return;

  const imgMap = {};
  if (drawRelsXml) {
    Array.from(new DOMParser().parseFromString(drawRelsXml,'application/xml').getElementsByTagName('Relationship')).forEach(r => {
      if ((r.getAttribute('Type')||'').endsWith('/image'))
        imgMap[r.getAttribute('Id')] = 'xl/media/' + r.getAttribute('Target').split('/').pop();
    });
  }

  const drawDoc = new DOMParser().parseFromString(drawXml, 'application/xml');
  const all = Array.from(drawDoc.getElementsByTagName('*'));
  const { colX, rowY } = calcCellPositions(ws);
  const wrapper = document.getElementById('sheet-wrapper');

  for (const anchor of all.filter(e => e.localName==='twoCellAnchor'||e.localName==='oneCellAnchor')) {
    const blip = all.find(e => e.localName==='blip' && anchor.contains(e));
    if (!blip) continue;
    const rId = getREmbed(blip);
    if (!rId || !imgMap[rId]) continue;

    const ext = imgMap[rId].split('.').pop().toLowerCase();
    const mime = MIME[ext]; if (!mime) continue;

    const ci = (el,n)=>{const c=Array.from(el.children).find(x=>x.localName===n);return c?parseInt(c.textContent)||0:0;};
    const fromEl = Array.from(anchor.children).find(c=>c.localName==='from');
    const toEl   = Array.from(anchor.children).find(c=>c.localName==='to');
    if (!fromEl) continue;

    const fx = (colX[ci(fromEl,'col')]||40) + Math.round(ci(fromEl,'colOff')/EMU);
    const fy = (rowY[ci(fromEl,'row')]||25) + Math.round(ci(fromEl,'rowOff')/EMU);
    let w = 120, h = 80;
    if (toEl) {
      w = ((colX[ci(toEl,'col')]||fx) + Math.round(ci(toEl,'colOff')/EMU)) - fx;
      h = ((rowY[ci(toEl,'row')]||fy) + Math.round(ci(toEl,'rowOff')/EMU)) - fy;
    }

    const data = await zipBin(imgMap[rId]); if (!data) continue;
    const img = document.createElement('img');
    img.className = 'sheet-image';
    img.src = URL.createObjectURL(new Blob([data], {type: mime}));
    img.style.cssText = `position:absolute;left:${fx}px;top:${fy}px;width:${Math.max(1,w)}px;height:${Math.max(1,h)}px;z-index:6;pointer-events:none;object-fit:contain;`;
    wrapper.appendChild(img);
  }
}

/* ══════════════════════════════════════════════════════════════════════
   FILE LOADING
   ══════════════════════════════════════════════════════════════════════ */
async function loadFile(file) {
  if (!file) return;
  const ext = file.name.split('.').pop().toLowerCase();
  if (!['xlsx','xls','xlsm','xlsb','ods','csv'].includes(ext)) { showToast('Unsupported file type.'); return; }
  loading.classList.add('show');
  try {
    state.rawBuffer = await file.arrayBuffer();
    state.zipEntries = parseZipEntries(state.rawBuffer);
    state.sheetFilePaths = {};
    state.sheetStyleMaps = {};

    const [themeColors, parsedStyles] = await Promise.all([
      extractThemeColors(),
      parseStyles(),
      buildSheetFilePaths(),
    ]);
    state.themeColors = themeColors;
    state.styles = parsedStyles;

    const wb = XLSX.read(state.rawBuffer, { type:'array', cellFormula:true, cellNF:true, cellDates:true });
    state.workbook = wb;
    fileName.textContent = file.name;
    fileInfo.innerHTML = `<span>${wb.SheetNames.length} sheet${wb.SheetNames.length>1?'s':''}</span><span>${(file.size/1024).toFixed(1)} KB</span>`;

    buildTabs(wb.SheetNames);
    await switchSheet(wb.SheetNames[0]);
    splash.style.display = 'none';
    viewer.style.display = 'flex';
  } catch(err) {
    showToast('Failed to parse: ' + err.message); console.error(err);
  } finally {
    loading.classList.remove('show');
  }
}

/* ══════════════════════════════════════════════════════════════════════
   TABS
   ══════════════════════════════════════════════════════════════════════ */
const TAB_COLORS = ['#217346','#1565c0','#7b1fa2','#c62828','#e65100','#2e7d32','#00695c','#ad1457'];

function buildTabs(names) {
  tabBar.innerHTML = '';
  names.forEach((name, i) => {
    const tab = document.createElement('div');
    tab.className = 'sheet-tab' + (i===0?' active':'');
    const dot = document.createElement('span');
    dot.className = 'tab-dot'; dot.style.background = TAB_COLORS[i % TAB_COLORS.length];
    tab.append(dot, document.createTextNode(name)); tab.title = name;
    tab.addEventListener('click', () => {
      document.querySelectorAll('.sheet-tab').forEach(t=>t.classList.remove('active')); tab.classList.add('active');
      switchSheet(name);
    });
    tabBar.appendChild(tab);
  });
}

/* ══════════════════════════════════════════════════════════════════════
   SHEET RENDERING
   ══════════════════════════════════════════════════════════════════════ */
async function switchSheet(name) {
  state.currentSheet = name; state.selectedCell = null;
  state.searchMatches = []; state.searchIndex = -1;
  state.filters = {}; state.colValues = {}; state.autoFilter = null;
  closeFilterDropdown();
  searchInput.value = ''; searchCount.textContent = '';
  nameBox.textContent = ''; formulaValue.textContent = '';

  const sheetPath = state.sheetFilePaths[name];
  if (sheetPath) {
    const [styleMap, autoFilter] = await Promise.all([
      state.sheetStyleMaps[name] ? Promise.resolve(state.sheetStyleMaps[name]) : parseSheetStyleIndices(sheetPath),
      parseAutoFilter(sheetPath),
    ]);
    state.sheetStyleMaps[name] = styleMap;
    state.autoFilter = autoFilter;
  }

  const ws = state.workbook.Sheets[name];
  renderSheet(ws, name);
  renderImages(name, ws); // async, non-blocking
}

function colLetter(n) { let s=''; for(;n>=0;n=Math.floor(n/26)-1) s=String.fromCharCode(65+(n%26))+s; return s; }
function esc(s)   { return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function escA(s)  { return s.replace(/"/g,'&quot;').replace(/'/g,'&#39;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }

function fmtCell(cell) {
  if (!cell || cell.v === undefined || cell.v === null) return '';
  if (cell.t === 'n') { if (cell.z) try { return XLSX.SSF.format(cell.z, cell.v); } catch(_){} return String(cell.v); }
  if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
  if (cell.t === 'd') return cell.v instanceof Date ? cell.v.toLocaleDateString() : String(cell.v);
  return String(cell.v);
}

function renderSheet(ws, sheetName) {
  excelTable.innerHTML = '';
  if (!ws || !ws['!ref']) { excelTable.innerHTML='<tr><td style="padding:16px;color:#999">Empty sheet</td></tr>'; return; }

  const range = XLSX.utils.decode_range(ws['!ref']);
  const minR=range.s.r, maxR=range.e.r, minC=range.s.c, maxC=range.e.c;
  const mergeMap={}, skipMap={};
  (ws['!merges']||[]).forEach(m=>{
    mergeMap[`${m.s.r}_${m.s.c}`]={rowspan:m.e.r-m.s.r+1,colspan:m.e.c-m.s.c+1};
    for(let r=m.s.r;r<=m.e.r;r++) for(let c=m.s.c;c<=m.e.c;c++) if(r!==m.s.r||c!==m.s.c) skipMap[`${r}_${c}`]=1;
  });

  const colInfo=ws['!cols']||[], rowInfo=ws['!rows']||[];
  const colW = c => { const ci=colInfo[c]; return ci&&ci.wch?Math.round(ci.wch*7):ci&&ci.wpx?ci.wpx:64; };
  const styleData = state.sheetStyleMaps[sheetName] || {};
  const styleMap = styleData.cellStyles || styleData; // cellStyles map: addr → idx
  const rowStyleMap = styleData.rowStyles || {};       // row default styles: rowIdx → idx

  state.colValues = {};
  const p = ['<thead><tr><th class="row-header corner-header"></th>'];
  for (let c=minC;c<=maxC;c++) { const w=colW(c)+'px'; p.push(`<th data-col="${c}" style="width:${w};min-width:${w};max-width:${w}">${colLetter(c)}<div class="col-resize-handle"></div></th>`); }
  p.push('</tr></thead><tbody>');

  for (let r=minR;r<=maxR;r++) {
    const ri=rowInfo[r], rh=ri&&ri.hpx?` style="height:${ri.hpx}px"`:'';
    p.push(`<tr${rh}><td class="row-header">${r+1}<div class="row-resize-handle"></div></td>`);
    for (let c=minC;c<=maxC;c++) {
      if (skipMap[`${r}_${c}`]) continue;
      const addr = XLSX.utils.encode_cell({r,c});
      const cell = ws[addr];
      const merge = mergeMap[`${r}_${c}`];
      const rs = merge&&merge.rowspan>1?` rowspan="${merge.rowspan}"`:'';
      const cs = merge&&merge.colspan>1?` colspan="${merge.colspan}"`:'';

      // Priority: explicit cell s= in raw XML → SheetJS cell.s (if non-zero) → row default → 0
      const cellSIdx = styleMap[addr];
      const sIdx = cellSIdx != null ? cellSIdx
        : (cell?.s > 0 ? cell.s : (rowStyleMap[r] ?? 0));
      const cssObj = buildStyleFromXF(sIdx, cell);

      // Merged cells: supplement right border from the top-right edge cell,
      // and bottom border from the bottom-left edge cell (those cells are skipped
      // in rendering so their borders would otherwise be lost)
      if (merge) {
        if (merge.colspan > 1) {
          const rAddr = XLSX.utils.encode_cell({r, c: c + merge.colspan - 1});
          const rXF = state.styles?.cellXfs?.[styleMap[rAddr] ?? (ws[rAddr]?.s ?? 0)];
          if (rXF?.border?.right) cssObj.borderRight = edgeCss(rXF.border.right);
        }
        if (merge.rowspan > 1) {
          const bAddr = XLSX.utils.encode_cell({r: r + merge.rowspan - 1, c});
          const bXF = state.styles?.cellXfs?.[styleMap[bAddr] ?? (ws[bAddr]?.s ?? 0)];
          if (bXF?.border?.bottom) cssObj.borderBottom = edgeCss(bXF.border.bottom);
        }
      }

      let dispRaw = '', raw = '';
      if (cell) {
        dispRaw = cell.w != null ? String(cell.w) : (cell.v !== undefined ? fmtCell(cell) : '');
        raw = cell.f ? '='+cell.f : (cell.v !== undefined ? String(cell.v) : '');
      }
      const af = state.autoFilter;
      // Only collect values from rows that are inside the autoFilter data range (not the header row)
      if (af && r > af.row && r <= af.maxRow && c >= af.minCol && c <= af.maxCol) {
        if (!state.colValues[c]) state.colValues[c] = new Set();
        state.colValues[c].add(dispRaw);
      }
      const hasFilterBtn = af && r === af.row && c >= af.minCol && c <= af.maxCol;
      const filterBtn = hasFilterBtn ? '<button class="col-filter-btn" tabindex="-1">&#9660;</button>' : '';
      const cellStyle = cssStr(cssObj);
      const fullStyle = hasFilterBtn ? [cellStyle, 'overflow:visible'].filter(Boolean).join(';') : cellStyle;
      const sa = fullStyle ? ` style="${fullStyle}"` : '';
      p.push(`<td data-r="${r}" data-c="${c}" data-raw="${escA(raw)}" data-val="${escA(dispRaw)}"${rs}${cs}${sa}>${dispRaw ? esc(dispRaw) : ''}${filterBtn}</td>`);
    }
    p.push('</tr>');
  }
  p.push('</tbody>');
  excelTable.innerHTML = p.join('');
  statusDims.textContent = `${maxR-minR+1} rows × ${maxC-minC+1} cols`;
}

/* ══════════════════════════════════════════════════════════════════════
   CELL SELECTION & FORMULA BAR
   ══════════════════════════════════════════════════════════════════════ */
function selectCell(td) {
  if (!td) return;
  if (state.selectedCell) state.selectedCell.classList.remove('selected');
  td.classList.add('selected');
  state.selectedCell = td;
  const r = parseInt(td.dataset.r), c = parseInt(td.dataset.c);
  nameBox.textContent = colLetter(c) + (r+1);
  const ws = state.workbook.Sheets[state.currentSheet];
  const cell = ws[XLSX.utils.encode_cell({r,c})];
  const val = cell ? (cell.f ? '='+cell.f : (cell.w !== undefined ? cell.w : (cell.v !== undefined ? String(cell.v) : ''))) : '';
  formulaValue.textContent = val;
  statusCell.textContent = `${colLetter(c)}${r+1}${val ? ': '+val : ''}`;
}

excelTable.addEventListener('click', e => {
  const btn = e.target.closest('.col-filter-btn');
  if (btn) {
    e.stopPropagation();
    const td = btn.closest('td[data-c]');
    if (!td) return;
    const col = parseInt(td.dataset.c);
    if (_filterCol === col && filterDropdown.classList.contains('show')) { closeFilterDropdown(); }
    else { openFilterDropdown(col, td); }
    return;
  }
  const td = e.target.closest('td[data-r]'); if (td) selectCell(td);
});

function navigateCell(dr, dc) {
  if (!state.selectedCell) return;
  let r = parseInt(state.selectedCell.dataset.r), c = parseInt(state.selectedCell.dataset.c);
  for (let i = 0; i < 100; i++) {
    r += dr; c += dc;
    if (r < 0 || c < 0) return;
    const next = excelTable.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
    if (next) { selectCell(next); next.scrollIntoView({block:'nearest',inline:'nearest'}); return; }
  }
}

/* ══════════════════════════════════════════════════════════════════════
   SEARCH
   ══════════════════════════════════════════════════════════════════════ */
function doSearch(q) {
  excelTable.querySelectorAll('.search-hit').forEach(el=>el.classList.remove('search-hit','search-current'));
  state.searchMatches=[]; state.searchIndex=-1;
  if (!q.trim()) { searchCount.textContent=''; return; }
  const ql = q.toLowerCase();
  excelTable.querySelectorAll('td[data-r]').forEach(td => {
    if (td.textContent.toLowerCase().includes(ql)) { td.classList.add('search-hit'); state.searchMatches.push(td); }
  });
  if (state.searchMatches.length) { state.searchIndex=0; hlCurrent(); } else searchCount.textContent='No results';
}
function hlCurrent() {
  state.searchMatches.forEach(el=>el.classList.remove('search-current'));
  if (!state.searchMatches.length) return;
  const el=state.searchMatches[state.searchIndex];
  el.classList.add('search-current'); el.scrollIntoView({block:'nearest',inline:'nearest'});
  searchCount.textContent=`${state.searchIndex+1} / ${state.searchMatches.length}`;
}
$('search-btn').addEventListener('click',()=>{
  if (!state.searchMatches.length){doSearch(searchInput.value);return;}
  state.searchIndex=(state.searchIndex+1)%state.searchMatches.length; hlCurrent();
});
searchInput.addEventListener('keydown',e=>{
  if(e.key==='Enter'){if(!state.searchMatches.length){doSearch(searchInput.value);return;}
    state.searchIndex=(state.searchIndex+(e.shiftKey?-1:1)+state.searchMatches.length)%state.searchMatches.length;hlCurrent();}
  if(e.key==='Escape'){searchInput.value='';doSearch('');}
});
searchInput.addEventListener('input',()=>doSearch(searchInput.value));

/* ══════════════════════════════════════════════════════════════════════
   TOOLBAR / ZOOM
   ══════════════════════════════════════════════════════════════════════ */
$('btn-open').addEventListener('click',()=>fileInput.click());
function applyZoom(){
  document.getElementById('sheet-wrapper').style.transform=`scale(${state.zoom/100})`;
  document.getElementById('sheet-wrapper').style.transformOrigin='top left';
  statusZoom.textContent=`${state.zoom}%`; $('btn-zoom-reset').textContent=`${state.zoom}%`;
}
$('btn-zoom-in').addEventListener('click',()=>{state.zoom=Math.min(state.zoom+10,200);applyZoom();});
$('btn-zoom-out').addEventListener('click',()=>{state.zoom=Math.max(state.zoom-10,50);applyZoom();});
$('btn-zoom-reset').addEventListener('click',()=>{state.zoom=100;applyZoom();});
$('btn-fit').addEventListener('click',()=>{
  const con=$('sheet-container'),wr=document.getElementById('sheet-wrapper');
  state.zoom=Math.round(Math.min(con.clientWidth/wr.scrollWidth,con.clientHeight/wr.scrollHeight,1)*100);applyZoom();
});

/* ══════════════════════════════════════════════════════════════════════
   DROP / FILE INPUT
   ══════════════════════════════════════════════════════════════════════ */
dropZone.addEventListener('click',()=>fileInput.click());
dropZone.addEventListener('dragover',e=>{e.preventDefault();dropZone.classList.add('dragover');});
dropZone.addEventListener('dragleave',()=>dropZone.classList.remove('dragover'));
dropZone.addEventListener('drop',e=>{e.preventDefault();dropZone.classList.remove('dragover');if(e.dataTransfer.files[0])loadFile(e.dataTransfer.files[0]);});
fileInput.addEventListener('change',e=>{if(e.target.files[0])loadFile(e.target.files[0]);});
document.addEventListener('dragover',e=>e.preventDefault());
document.addEventListener('drop',e=>{e.preventDefault();if(e.dataTransfer.files[0])loadFile(e.dataTransfer.files[0]);});

/* ══════════════════════════════════════════════════════════════════════
   KEYBOARD
   ══════════════════════════════════════════════════════════════════════ */
let toastTimer;
function showToast(msg){const t=$('toast');t.textContent=msg;t.classList.add('show');clearTimeout(toastTimer);toastTimer=setTimeout(()=>t.classList.remove('show'),3500);}

document.addEventListener('keydown', e => {
  const ctrl = e.ctrlKey || e.metaKey;
  // Arrow navigation — only when not typing in search
  if (['ArrowUp','ArrowDown','ArrowLeft','ArrowRight'].includes(e.key) && document.activeElement !== searchInput) {
    if (state.selectedCell) {
      e.preventDefault();
      const dirs={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1]};
      navigateCell(...dirs[e.key]);
    }
    return;
  }
  if (ctrl && e.key==='o'){e.preventDefault();fileInput.click();}
  if (ctrl && e.key==='f'){e.preventDefault();searchInput.focus();searchInput.select();}
  if (ctrl && e.key==='='){e.preventDefault();$('btn-zoom-in').click();}
  if (ctrl && e.key==='-'){e.preventDefault();$('btn-zoom-out').click();}
  if (ctrl && e.key==='0'){e.preventDefault();$('btn-zoom-reset').click();}
  if (e.key === 'Escape') closeFilterDropdown();
});

/* ══════════════════════════════════════════════════════════════════════
   COLUMN / ROW RESIZE  (drag to resize, double-click to auto-fit)
   ══════════════════════════════════════════════════════════════════════ */
const _mc = document.createElement('canvas');
const _mctx = _mc.getContext('2d');

function setColWidth(colIdx, px) {
  const th = excelTable.querySelector(`thead th[data-col="${colIdx}"]`);
  if (!th) return;
  const w = Math.max(20, Math.round(px)) + 'px';
  th.style.width = w; th.style.minWidth = w; th.style.maxWidth = w;
}

function setRowHeight(rowIdx, px) {
  const tr = excelTable.querySelector(`td[data-r="${rowIdx}"]`)?.closest('tr');
  if (!tr) return;
  tr.style.height = Math.max(8, Math.round(px)) + 'px';
}

function autoFitCol(colIdx) {
  const PAD = 12;
  let maxW = 24;
  excelTable.querySelectorAll(`td[data-c="${colIdx}"]`).forEach(td => {
    if (td.closest('tr')?.hidden) return;
    const val = td.dataset.val;
    if (!val) return;
    _mctx.font = getComputedStyle(td).font;
    maxW = Math.max(maxW, _mctx.measureText(val).width + PAD);
  });
  setColWidth(colIdx, Math.ceil(maxW));
}

function autoFitRow(rowIdx) {
  const tr = excelTable.querySelector(`td[data-r="${rowIdx}"]`)?.closest('tr');
  if (!tr) return;
  tr.style.height = '';  // remove explicit height, let content determine it
}

let _rsState = null;

excelTable.addEventListener('dblclick', e => {
  const colH = e.target.closest('.col-resize-handle');
  if (colH) {
    const th = colH.closest('th[data-col]');
    if (th) autoFitCol(parseInt(th.dataset.col));
    e.preventDefault(); return;
  }
  const rowH = e.target.closest('.row-resize-handle');
  if (rowH) {
    const firstTd = rowH.closest('tr')?.querySelector('td[data-r]');
    if (firstTd) autoFitRow(parseInt(firstTd.dataset.r));
    e.preventDefault();
  }
});

document.addEventListener('mousedown', e => {
  const colH = e.target.closest('.col-resize-handle');
  const rowH = !colH && e.target.closest('.row-resize-handle');
  if (colH) {
    const th = colH.closest('th[data-col]');
    if (!th) return;
    _rsState = { type:'col', colIdx: parseInt(th.dataset.col), startX: e.clientX, startW: th.getBoundingClientRect().width };
    document.body.classList.add('resizing-col');
    e.preventDefault();
  } else if (rowH) {
    const tr = rowH.closest('tr');
    const firstTd = tr?.querySelector('td[data-r]');
    if (!firstTd) return;
    _rsState = { type:'row', rowIdx: parseInt(firstTd.dataset.r), startY: e.clientY, startH: tr.getBoundingClientRect().height };
    document.body.classList.add('resizing-row');
    e.preventDefault();
  }
});

document.addEventListener('mousemove', e => {
  if (!_rsState) return;
  if (_rsState.type === 'col') setColWidth(_rsState.colIdx, _rsState.startW + e.clientX - _rsState.startX);
  else setRowHeight(_rsState.rowIdx, _rsState.startH + e.clientY - _rsState.startY);
});

document.addEventListener('mouseup', () => {
  if (!_rsState) return;
  document.body.classList.remove('resizing-col', 'resizing-row');
  _rsState = null;
});

/* ══════════════════════════════════════════════════════════════════════
   COLUMN FILTERS
   ══════════════════════════════════════════════════════════════════════ */
let _filterCol = -1;
let _filterAllValues = [];

const filterDropdown = document.createElement('div');
filterDropdown.id = 'filter-dropdown';
filterDropdown.innerHTML = `
  <div id="filter-search-wrap"><input type="text" id="filter-search-input" placeholder="Search values…" autocomplete="off"></div>
  <div id="filter-items"></div>
  <div id="filter-footer">
    <button class="toolbar-btn" id="filter-btn-clear">Clear</button>
    <button class="toolbar-btn primary" id="filter-btn-ok">OK</button>
  </div>`;
document.body.appendChild(filterDropdown);

function openFilterDropdown(colIdx, thEl) {
  _filterCol = colIdx;
  _filterAllValues = Array.from(state.colValues[colIdx] || []).sort((a, b) => {
    if (a === '' && b !== '') return 1;
    if (b === '' && a !== '') return -1;
    return String(a).localeCompare(String(b));
  });
  populateFilterList('');
  document.getElementById('filter-search-input').value = '';
  const rect = thEl.getBoundingClientRect(), ddW = 230;
  let left = rect.left;
  if (left + ddW > window.innerWidth - 8) left = window.innerWidth - ddW - 8;
  const spaceBelow = window.innerHeight - rect.bottom;
  const top = spaceBelow >= 200 ? rect.bottom + 1 : Math.max(4, rect.top - Math.min(340, 340));
  filterDropdown.style.left = left + 'px';
  filterDropdown.style.top = top + 'px';
  filterDropdown.classList.add('show');
  setTimeout(() => document.getElementById('filter-search-input').focus(), 0);
}

function populateFilterList(search) {
  const active = state.filters[_filterCol] ?? null;
  const itemsEl = document.getElementById('filter-items');
  itemsEl.innerHTML = '';
  const vals = search
    ? _filterAllValues.filter(v => (v || '(Blanks)').toLowerCase().includes(search.toLowerCase()))
    : _filterAllValues;

  // "Select All" row
  const allRow = document.createElement('div');
  allRow.className = 'filter-item filter-all-item';
  const allChk = document.createElement('input');
  allChk.type = 'checkbox'; allChk.id = 'fchk_all';
  const allLbl = document.createElement('label');
  allLbl.htmlFor = 'fchk_all'; allLbl.textContent = '(Select All)';
  allRow.appendChild(allChk); allRow.appendChild(allLbl);
  itemsEl.appendChild(allRow);

  vals.forEach((val, i) => {
    const row = document.createElement('div');
    row.className = 'filter-item';
    const chk = document.createElement('input');
    chk.type = 'checkbox'; chk.id = `fchk_${i}`; chk.value = val;
    chk.checked = active === null || active.has(val);
    const lbl = document.createElement('label');
    lbl.htmlFor = `fchk_${i}`;
    lbl.textContent = val === '' ? '(Blanks)' : val;
    row.appendChild(chk); row.appendChild(lbl);
    itemsEl.appendChild(row);
  });

  function syncAll() {
    const chks = itemsEl.querySelectorAll('.filter-item:not(.filter-all-item) input');
    const n = chks.length, k = Array.from(chks).filter(c => c.checked).length;
    allChk.checked = k === n; allChk.indeterminate = k > 0 && k < n;
  }
  syncAll();
  allChk.addEventListener('change', () => {
    itemsEl.querySelectorAll('.filter-item:not(.filter-all-item) input').forEach(c => { c.checked = allChk.checked; });
    allChk.indeterminate = false;
  });
  itemsEl.querySelectorAll('.filter-item:not(.filter-all-item) input').forEach(c => c.addEventListener('change', syncAll));
}

function closeFilterDropdown() {
  filterDropdown.classList.remove('show');
  _filterCol = -1;
}

function applyFilters() {
  const tbody = excelTable.tBodies[0];
  if (!tbody) return;
  const active = Object.entries(state.filters).map(([k,v])=>[parseInt(k),v]).filter(([,v])=>v!=null);
  const af = state.autoFilter;
  for (const tr of tbody.rows) {
    const firstTd = tr.querySelector('td[data-r]');
    const trRow = firstTd ? parseInt(firstTd.dataset.r) : -1;
    // Rows outside the filter range (including the header row) are always visible
    if (!af || trRow === af.row || trRow < af.row || trRow > af.maxRow) { tr.hidden = false; continue; }
    if (!active.length) { tr.hidden = false; continue; }
    let show = true;
    for (const [c, allowed] of active) {
      const td = tr.querySelector(`td[data-c="${c}"]`);
      if (!td) continue;
      if (!allowed.has(td.dataset.val ?? '')) { show = false; break; }
    }
    tr.hidden = !show;
  }
  // Update active indicator on the autoFilter header cells
  if (state.autoFilter) {
    const { row, minCol, maxCol } = state.autoFilter;
    for (let c = minCol; c <= maxCol; c++) {
      const td = excelTable.querySelector(`td[data-r="${row}"][data-c="${c}"]`);
      if (td) td.classList.toggle('filter-active', state.filters[c] != null);
    }
  }
}

document.getElementById('filter-btn-ok').addEventListener('click', () => {
  if (_filterCol < 0) return;
  const chks = document.querySelectorAll('#filter-items .filter-item:not(.filter-all-item) input');
  const checked = Array.from(chks).filter(c => c.checked);
  if (checked.length === chks.length || chks.length === 0) { delete state.filters[_filterCol]; }
  else { state.filters[_filterCol] = new Set(checked.map(c => c.value)); }
  applyFilters();
  closeFilterDropdown();
});

document.getElementById('filter-btn-clear').addEventListener('click', () => {
  if (_filterCol >= 0) { delete state.filters[_filterCol]; applyFilters(); }
  closeFilterDropdown();
});

document.getElementById('filter-search-input').addEventListener('input', e => populateFilterList(e.target.value));

document.addEventListener('mousedown', e => {
  if (filterDropdown.classList.contains('show') &&
      !filterDropdown.contains(e.target) &&
      !e.target.closest('.col-filter-btn')) {
    closeFilterDropdown();
  }
});
