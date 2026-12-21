import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';

const $ = id => document.getElementById(id);
const fileInput = $('pptFile'), fileInfo = $('fileInfo'), convertBtn = $('convertBtn'), status = $('status');
let selectedFile = null;
let lastReport = null;
const xmlParser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: '@_', trimValues: false, parseTagValue: false, processEntities: true, preserveOrder: true });
const A = (node, key, fallback = '') => node?.attrs?.[key] ?? fallback;
const children = (node, name) => (node?.children || []).filter(n => n.name === name);
const child = (node, name) => children(node, name)[0];
const descendants = (node, name) => {
  const found = [];
  for (const n of node?.children || []) { if (n.name === name) found.push(n); found.push(...descendants(n, name)); }
  return found;
};
function fromOrdered(input) {
  const convert = item => {
    const key = Object.keys(item).find(k => k !== ':@');
    if (!key) return null;
    const value = item[key];
    if (key === '#text' || key === '#cdata') return { name: key, text: String(value), attrs: {}, children: [] };
    const attrs = {};
    for (const [k, v] of Object.entries(item[':@'] || {})) attrs[k.replace(/^@_/, '')] = v;
    return { name: key, attrs, children: Array.isArray(value) ? value.map(convert).filter(Boolean) : [] };
  };
  return input.map(convert).filter(n => n && !n.name.startsWith('?'))[0] || null;
}
async function readXML(zip, path) {
  const file = zip.file(path);
  if (!file) return null;
  const root = fromOrdered(xmlParser.parse(await file.async('text')));
  if (root?.name === '?xml') return root.children.find(n => !n.name.startsWith('?')) || root;
  return root;
}
function normalizePath(base, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const p of target.split('/')) {
    if (p === '..') parts.pop(); else if (p && p !== '.') parts.push(p);
  }
  return parts.join('/');
}
function relsPath(path) { const i = path.lastIndexOf('/'); return `${path.slice(0, i)}/_rels/${path.slice(i + 1)}.rels`; }
async function relationships(zip, path) {
  const root = await readXML(zip, relsPath(path));
  return new Map(children(root, 'Relationship').map(r => [A(r, 'Id'), { path: normalizePath(path, A(r, 'Target')), type: A(r, 'Type'), external: A(r, 'TargetMode') === 'External' }]));
}
function rgb(node) {
  if (!node) return null;
  const s = child(node, 'a:srgbClr');
  if (s && /^[a-f\d]{6}$/i.test(A(s, 'val'))) return '#' + A(s, 'val').toUpperCase();
  const sys = child(node, 'a:sysClr');
  if (sys && /^[a-f\d]{6}$/i.test(A(sys, 'lastClr'))) return '#' + A(sys, 'lastClr').toUpperCase();
  return null;
}
function color(fill, theme) {
  if (!fill) return null;
  const direct = rgb(fill);
  if (direct) return direct;
  const scheme = child(fill, 'a:schemeClr');
  if (!scheme) return null;
  const key = A(scheme, 'val');
  const base = theme[key];
  if (!base) return null;
  // Theme brightness/tint transformations require separate color math; report them as approximations.
  return base;
}
async function getTheme(zip, slidePath, slideRels, warnings, slideNo) {
  const layoutRel = [...slideRels.values()].find(r => r.type.endsWith('/slideLayout') && !r.external);
  const layoutPath = layoutRel?.path;
  const layoutRels = layoutPath ? await relationships(zip, layoutPath) : new Map();
  const masterRel = [...layoutRels.values()].find(r => r.type.endsWith('/slideMaster') && !r.external);
  const masterPath = masterRel?.path;
  const masterRels = masterPath ? await relationships(zip, masterPath) : new Map();
  const themeRel = [...masterRels.values()].find(r => r.type.endsWith('/theme') && !r.external);
  const root = await readXML(zip, themeRel?.path || 'ppt/theme/theme1.xml');
  const scheme = descendants(root, 'a:clrScheme')[0];
  const theme = {};
  for (const n of scheme?.children || []) {
    const key = n.name.replace(/^a:/, '');
    theme[key] = rgb(n);
  }
  const map = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
  for (const [k, v] of Object.entries(map)) theme[k] = theme[v];
  if (!root) warnings.push({ slide: slideNo, issue: 'Theme not found; some colors may be missing' });
  return theme;
}
function runsFromParagraph(p, theme, warnings, slideNo) {
  const props = child(p, 'a:pPr');
  const level = Math.min(8, Math.max(0, Number(A(props, 'lvl', 0)) || 0));
  const runs = [];
  for (const n of p.children) {
    if (n.name === 'a:r' || n.name === 'a:fld') {
      const textNode = child(n, 'a:t');
      const text = (textNode?.children || []).filter(x => x.name === '#text').map(x => x.text).join('').replace(/\u0000/g, '').replace(/\u000b/g, '\n');
      const rPr = child(n, 'a:rPr');
      const fill = child(rPr, 'a:solidFill');
      const shade = color(fill, theme);
      if (descendants(fill, 'a:schemeClr').some(x => x.children.some(y => /a:(lumMod|lumOff|tint|shade|alpha)/.test(y.name)))) {
        warnings.push({ slide: slideNo, issue: 'Theme color transformation approximated' });
      }
      if (text) runs.push({ text, color: shade });
    } else if (n.name === 'a:br') runs.push({ text: '\n', color: null });
    else if (n.name === 'a:tab') runs.push({ text: '\t', color: null });
  }
  return { level, runs, text: runs.map(r => r.text).join('') };
}
function paragraphs(body, theme, warnings, slideNo) {
  return children(body, 'a:p').map(p => runsFromParagraph(p, theme, warnings, slideNo)).filter(p => p.text.trim());
}
function shapeName(n) { return A(descendants(n, 'p:cNvPr')[0], 'name', 'Unnamed shape'); }
function shapePos(n, parent) {
  const xfrm = descendants(n, 'a:xfrm')[0] || child(n, 'p:xfrm');
  const off = child(xfrm, 'a:off');
  return { x: parent.x + (Number(A(off, 'x', 0)) || 0), y: parent.y + (Number(A(off, 'y', 0)) || 0) };
}
function collect(tree, theme, warnings, slideNo, parent = { x: 0, y: 0 }) {
  const items = [];
  for (const n of tree?.children || []) {
    if (n.name === 'p:sp') {
      const ps = paragraphs(child(n, 'p:txBody'), theme, warnings, slideNo);
      if (ps.length) {
        const ph = descendants(n, 'p:ph')[0];
        items.push({ kind: 'text', name: shapeName(n), ...shapePos(n, parent), title: ['title', 'ctrTitle'].includes(A(ph, 'type')), paragraphs: ps });
      }
    } else if (n.name === 'p:graphicFrame') {
      const tbl = descendants(n, 'a:tbl')[0];
      if (tbl) {
        const rows = children(tbl, 'a:tr').map(row => children(row, 'a:tc').map(cell => paragraphs(child(cell, 'a:txBody'), theme, warnings, slideNo)));
        items.push({ kind: 'table', name: shapeName(n), ...shapePos(n, parent), rows });
        if (descendants(tbl, 'a:gridSpan').length || descendants(tbl, 'a:vMerge').length) warnings.push({ slide: slideNo, shape: shapeName(n), issue: 'Merged table cells may need review' });
      } else warnings.push({ slide: slideNo, shape: shapeName(n), issue: 'Chart/SmartArt/other graphic frame omitted' });
    } else if (n.name === 'p:grpSp') {
      // Group child coordinates can be scaled and translated; this is an approximation.
      warnings.push({ slide: slideNo, shape: shapeName(n), issue: 'Grouped shape reading position approximated' });
      items.push(...collect(n, theme, warnings, slideNo, shapePos(n, parent)));
    } else if (n.name === 'p:pic') warnings.push({ slide: slideNo, shape: shapeName(n), issue: 'Picture omitted; OCR not supported' });
    else if (n.name === 'p:cxnSp') {
      if (descendants(n, 'a:t').length) warnings.push({ slide: slideNo, shape: shapeName(n), issue: 'Connector text not extracted' });
    }
  }
  return items;
}
function orderItems(items, width) {
  const byPos = (a, b) => a.y - b.y || a.x - b.x;
  const titles = items.filter(i => i.title).sort(byPos);
  const rest = items.filter(i => !i.title);
  const mid = width / 2;
  const left = rest.filter(i => i.x < mid * 0.85);
  const right = rest.filter(i => i.x > mid * 1.05);
  const center = rest.filter(i => !left.includes(i) && !right.includes(i));
  const twoColumn = left.length >= 2 && right.length >= 2 && !center.length;
  return { items: titles.concat(twoColumn ? left.sort(byPos).concat(right.sort(byPos)) : rest.sort(byPos)), twoColumn };
}
async function extractPPTX(file) {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const presentationPath = 'ppt/presentation.xml';
  const presentation = await readXML(zip, presentationPath);
  if (!presentation) throw new Error('找不到 ppt/presentation.xml');
  const rels = await relationships(zip, presentationPath);
  const ids = descendants(presentation, 'p:sldId');
  const size = descendants(presentation, 'p:sldSz')[0];
  const width = Number(A(size, 'cx', 12192000)) || 12192000;
  const warnings = [], slides = [];
  for (let i = 0; i < ids.length; i++) {
    const id = A(ids[i], 'r:id');
    const relation = rels.get(id);
    if (!relation || relation.external) throw new Error(`幻灯片 ${i + 1} 的关系文件无效`);
    const slidePath = relation.path;
    const root = await readXML(zip, slidePath);
    if (!root) { warnings.push({ slide: i + 1, issue: 'Slide XML missing' }); continue; }
    const slideRels = await relationships(zip, slidePath);
    const theme = await getTheme(zip, slidePath, slideRels, warnings, i + 1);
    const tree = descendants(root, 'p:spTree')[0];
    const ordered = orderItems(collect(tree, theme, warnings, i + 1), width);
    if (ordered.twoColumn) warnings.push({ slide: i + 1, issue: 'Two-column reading order inferred' });
    slides.push({ number: i + 1, items: ordered.items });
  }
  return { slides, warnings, stats: {
    slides: slides.length,
    paragraphs: slides.reduce((s, slide) => s + slide.items.reduce((n, item) => n + (item.paragraphs?.length || 0), 0), 0),
    tables: slides.reduce((s, slide) => s + slide.items.filter(i => i.kind === 'table').length, 0)
  } };
}
function element(tag, text, parent, className) {
  const n = document.createElement(tag);
  if (className) n.className = className;
  if (text !== undefined) n.textContent = text;
  parent.appendChild(n);
  return n;
}
function addRuns(parent, runs) {
  for (const run of runs) {
    const span = element('span', run.text, parent);
    span.style.whiteSpace = 'pre-wrap';
    if (run.color) span.style.color = run.color;
  }
}
function addParagraph(parent, p) {
  const node = element('p', undefined, parent);
  node.style.margin = '3px 0';
  node.style.marginLeft = `${p.level * 14}px`;
  node.style.lineHeight = '1.25';
  addRuns(node, p.runs);
  return node;
}
// Match major Chinese chapter headings, not ordinary sentences or slide boundaries.
function isMajorChapter(text) {
  const t = String(text || '').trim();
  return t.length <= 90 && /^(?:[一二三四五六七八九十百]+[、．.]|第[一二三四五六七八九十百]+[章节篇][：:、\s]?)/u.test(t);
}
function decorateChapter(node, paragraph) {
  node.classList.add('major-chapter');
  // Use the chapter's original run color when available; otherwise a neutral gray.
  const originalColor = paragraph.runs.find(r => r.text.trim() && r.color)?.color;
  node.style.setProperty('--chapter-rule-color', originalColor || '#999');
}
function showResult(data) {
  let root = $('result');
  if (!root) { root = element('div', undefined, document.body); root.id = 'result'; }
  root.replaceChildren();
  root.style.cssText = 'max-width:850px;margin:20px auto;padding:16px;font-family:-apple-system,"PingFang SC",Arial,sans-serif;font-size:14px;color:#111;overflow-wrap:anywhere';
  for (const slide of data.slides) {
    const section = element('section', undefined, root);
    section.style.cssText = 'border-bottom:1px solid #ddd;padding:12px 0';
    element('h2', `第 ${slide.number} 张幻灯片`, section);
    for (const item of slide.items) {
      if (item.kind === 'table') {
        const table = element('table', undefined, section);
        table.style.cssText = 'border-collapse:collapse;width:100%;margin:8px 0;table-layout:fixed';
        for (const row of item.rows) {
          const tr = element('tr', undefined, table);
          for (const cell of row) {
            const td = element('td', undefined, tr);
            td.style.cssText = 'border:1px solid #999;padding:5px;vertical-align:top;overflow-wrap:anywhere';
            for (const p of cell) addParagraph(td, p);
          }
        }
      } else {
        item.paragraphs.forEach((p, i) => {
          if (item.title && i === 0) {
            const h = element('h3', undefined, section);
            h.style.margin = '8px 0 4px';
            addRuns(h, p.runs);
            if (isMajorChapter(p.text)) decorateChapter(h, p);
          } else {
            const para = addParagraph(section, p);
            if (isMajorChapter(p.text) && p.level === 0) decorateChapter(para, p);
          }
        });
      }
    }
  }
}
function downloadReport(data) {
  const report = { input: selectedFile?.name, stats: data.stats, warnings: data.warnings,
    limitations: ['PPTX only', 'Image OCR not supported', 'Chart/SmartArt content not extracted', 'Theme transformations and inherited formatting incomplete', 'Grouped shape positions approximated', 'PDF export not implemented'] };
  const url = URL.createObjectURL(new Blob([JSON.stringify(report, null, 2)], { type: 'application/json' }));
  const a = document.createElement('a');
  a.href = url; a.download = 'ppt_optimizer_report.json'; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
}
fileInput.addEventListener('change', () => {
  selectedFile = fileInput.files?.[0] || null;
  const valid = !!selectedFile && selectedFile.name.toLowerCase().endsWith('.pptx');
  fileInfo.textContent = !selectedFile ? '尚未选择文件' : !valid ? '请选择 PPTX 文件' : `文件：${selectedFile.name}，大小：${(selectedFile.size / 1024).toFixed(1)} KB`;
  convertBtn.disabled = !valid;
  status.textContent = valid ? '文件已准备好' : '';
  $('reportBtn')?.remove();
  $('result')?.replaceChildren();
  if ($('printBtn')) $('printBtn').disabled = true;
});
convertBtn.addEventListener('click', async () => {
  if (!selectedFile) return;
  convertBtn.disabled = true;
  status.textContent = '正在解析 PPTX...';
  try {
    const data = await extractPPTX(selectedFile);
    lastReport = data;
    showResult(data);
    if ($('printBtn')) $('printBtn').disabled = false;
    status.textContent = `解析完成：${data.stats.slides} 张幻灯片，${data.stats.paragraphs} 个正文段落，${data.stats.tables} 个表格，${data.warnings.length} 条警告。`;
    $('reportBtn')?.remove();
    const btn = element('button', '下载解析报告', status.parentElement || document.body);
    btn.id = 'reportBtn';
    btn.addEventListener('click', () => downloadReport(lastReport));
  } catch (error) {
    console.error(error);
    status.textContent = '解析失败：' + error.message;
  } finally { convertBtn.disabled = false; }
});


// Print-ready A4 PDF through the browser's native print-to-PDF workflow.
// No network requests or third-party PDF rendering service are used.
const printStyle = document.createElement('style');
printStyle.textContent = `
  #result .major-chapter { border-top: 1px solid var(--chapter-rule-color, #999); padding-top: 5px; margin-top: 9px !important; font-weight: 600; }
  @media print {
    @page { size: A4 portrait; margin: var(--print-margin, 15mm); }
    html, body { margin: 0 !important; padding: 0 !important; background: white !important; }
    body > :not(#result) { display: none !important; }
    #result { display: block !important; max-width: none !important; margin: 0 !important;
      padding: 0 !important; font-family: -apple-system, "PingFang SC", "Noto Sans CJK SC", Arial, sans-serif !important;
      font-size: var(--print-font, 10pt) !important; line-height: 1.14 !important;
      color: #111 !important; overflow-wrap: anywhere !important; }
    #result, #result * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    #result section { border: 0 !important; padding: 0 !important; margin: 0 0 3pt !important;
      break-before: auto !important; break-after: auto !important; break-inside: auto !important; }
    #result h2 { font-size: 8pt !important; color: #777 !important; margin: 0 0 3pt !important; font-weight: normal !important; }
    #result h3 { font-size: 14pt !important; margin: 5pt 0 2pt !important; break-after: avoid !important; }
    #result p { margin-top: 0 !important; margin-bottom: 2pt !important; line-height: 1.14 !important; }
    #result table { width: 100% !important; border-collapse: collapse !important; margin: 3pt 0 4pt !important; }
    #result td { border: 0.5pt solid #999 !important; padding: 2pt 3pt !important; }
    #result .major-chapter { border-top: 0.6pt solid var(--chapter-rule-color, #999) !important; padding-top: 3pt !important; margin-top: 6pt !important; font-size: 14pt !important; break-after: avoid !important; }
    #result tr { break-inside: avoid !important; }
    #result td p { margin: 0 0 1pt !important; }
    body:not(.show-slide-numbers) #result section > h2 { display: none !important; }
  }
`;
document.head.appendChild(printStyle);
const printPanel = document.createElement('div');
printPanel.id = 'printPanel';
printPanel.style.cssText = 'margin:16px 0;padding:12px;border:1px solid #ddd;border-radius:8px;display:flex;gap:12px;flex-wrap:wrap;align-items:center';
printPanel.innerHTML = `
  <label>正文字号 (pt) <input id="printFont" type="number" min="7" max="16" step="1" value="10" style="width:55px"></label>
  <label>页边距 (mm) <input id="printMargin" type="number" min="5" max="30" step="1" value="15" style="width:55px"></label>
  <label><input id="printSlideNumbers" type="checkbox"> 显示原幻灯片编号</label>
  <button type="button" id="printBtn" disabled>打印 / 保存为 PDF</button>
`;
status.after(printPanel);
$('printBtn').addEventListener('click', () => {
  if (!lastReport || !$('result')?.children.length) return;
  const font = Number($('printFont').value), margin = Number($('printMargin').value);
  if (!Number.isFinite(font) || font < 7 || font > 16 || !Number.isFinite(margin) || margin < 5 || margin > 30) {
    status.textContent = '请输入有效设置：字号 7–16 pt，页边距 5–30 mm。';
    return;
  }
  document.documentElement.style.setProperty('--print-font', `${font}pt`);
  document.documentElement.style.setProperty('--print-margin', `${margin}mm`);
  document.body.classList.toggle('show-slide-numbers', $('printSlideNumbers').checked);
  window.print();
});
