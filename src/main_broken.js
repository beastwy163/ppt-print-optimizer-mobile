import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';

const fileInput = document.getElementById('pptFile');
const fileInfo = document.getElementById('fileInfo');
const convertBtn = document.getElementById('convertBtn');
const status = document.getElementById('status');

let selectedFile = null;

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  removeNSPrefix: false,
  parseAttributeValue: false,
  trimValues: false,
  isArray: (name) => [
    'p:sp',
    'p:graphicFrame',
    'p:grpSp',
    'p:pic',
    'p:cxnSp',
    'a:p',
    'a:r',
    'a:fld',
    'a:tr',
    'a:tc',
    'p:sldId',
    'Relationship'
  ].includes(name)
});

function arr(value) {
  if (value === undefined || value === null) return [];
  return Array.isArray(value) ? value : [value];
}

function attr(obj, name, fallback = '') {
  return obj?.[`@_${name}`] ?? fallback;
}

function textValue(value) {
  if (value === undefined || value === null) return '';

  if (typeof value === 'string' || typeof value === 'number') {
    return String(value);
  }

  return String(value['#text'] ?? '');
}

function clean(value) {
  return String(value ?? '')
    .replace(/\u0000/g, '')
    .replace(/\u000b/g, '\n');
}

function escapeHTML(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function clamp(value, min, max) {
  return Math.max(min, Math.min(max, value));
}

function parseColorNode(node, theme) {
  if (!node) return null;

  const rgb = node['a:srgbClr'];

  if (rgb) {
    const value = attr(rgb, 'val');

    if (/^[0-9a-fA-F]{6}$/.test(value)) {
      return `#${value.toUpperCase()}`;
    }
  }

  const scheme = node['a:schemeClr'];

  if (scheme) {
    const name = attr(scheme, 'val');
    const mapped = theme[name];

    if (mapped) return mapped;
  }

  const system = node['a:sysClr'];

  if (system) {
    const value = attr(system, 'lastClr');

    if (/^[0-9a-fA-F]{6}$/.test(value)) {
      return `#${value.toUpperCase()}`;
    }
  }

  return null;
}

function getRunColor(properties, theme) {
  if (!properties) return null;

  return parseColorNode(
    properties['a:solidFill'],
    theme
  );
}

function parseTheme(xml) {
  const result = {};

  if (!xml) return result;

  const theme = xml['a:theme'];
  const elements = theme?.['a:themeElements'];
  const scheme = elements?.['a:clrScheme'];

  if (!scheme) return result;

  const names = [
    'dk1', 'lt1', 'dk2', 'lt2',
    'accent1', 'accent2', 'accent3',
    'accent4', 'accent5', 'accent6',
    'hlink', 'folHlink'
  ];

  for (const name of names) {
    const color = parseColorNode(
      scheme[`a:${name}`],
      {}
    );

    if (color) result[name] = color;
  }

  result.tx1 = result.dk1;
  result.bg1 = result.lt1;
  result.tx2 = result.dk2;
  result.bg2 = result.lt2;

  return result;
}

function parseParagraph(paragraph, theme) {
  const properties = paragraph['a:pPr'] || {};

  const level = clamp(
    Number(attr(properties, 'lvl', 0)) || 0,
    0,
    8
  );

  const runs = [];

  // fast-xml-parser does not guarantee interleaved
  // a:r / a:fld / a:br ordering in object mode.
  // This version handles common text runs.
  for (const run of arr(paragraph['a:r'])) {
    const text = clean(textValue(run['a:t']));

    if (!text) continue;

    runs.push({
      text,
      color: getRunColor(run['a:rPr'], theme)
    });
  }

  for (const field of arr(paragraph['a:fld'])) {
    const text = clean(textValue(field['a:t']));

    if (!text) continue;

    runs.push({
      text,
      color: getRunColor(field['a:rPr'], theme)
    });
  }

  // Some PPTX paragraphs contain only a single text node.
  if (!runs.length && paragraph['a:t'] !== undefined) {
    runs.push({
      text: clean(textValue(paragraph['a:t'])),
      color: null
    });
  }

  const text = runs.map(run => run.text).join('');

  return {
    text,
    level,
    runs
  };
}

function parseTextBody(body, theme) {
  if (!body) return [];

  return arr(body['a:p'])
    .map(p => parseParagraph(p, theme))
    .filter(p => p.text.trim().length > 0);
}

function getPosition(shape, parent = { x: 0, y: 0 }) {
  const xfrm =
    shape['p:spPr']?.['a:xfrm'] ||
    shape['p:xfrm'] ||
    shape['p:grpSpPr']?.['a:xfrm'] ||
    {};

  const off = xfrm['a:off'] || {};

  return {
    x: parent.x + (Number(attr(off, 'x', 0)) || 0),
    y: parent.y + (Number(attr(off, 'y', 0)) || 0)
  };
}

function getShapeName(shape) {
  const nv =
    shape['p:nvSpPr']?.['p:cNvPr'] ||
    shape['p:nvGraphicFramePr']?.['p:cNvPr'] ||
    shape['p:nvPicPr']?.['p:cNvPr'] ||
    shape['p:nvGrpSpPr']?.['p:cNvPr'];

  return attr(nv, 'name', 'Unnamed shape');
}

function isTitle(shape) {
  const ph = shape['p:nvSpPr']
    ?.['p:nvPr']
    ?.['p:ph'];

  const type = attr(ph, 'type');

  return type === 'title' || type === 'ctrTitle';
}

function parseTable(frame, theme, position) {
  const table = frame['a:graphic']
    ?.['a:graphicData']
    ?.['a:tbl'];

  if (!table) return null;

  const rows = arr(table['a:tr']).map(row => {
    return arr(row['a:tc']).map(cell => {
      const paragraphs = parseTextBody(
        cell['a:txBody'],
        theme
      );

      return {
        text: paragraphs.map(p => p.text).join('\n'),
        paragraphs
      };
    });
  });

  return {
    kind: 'table',
    x: position.x,
    y: position.y,
    name: getShapeName(frame),
    rows
  };
}

function walkShapes(
  tree,
  theme,
  warnings,
  slideNumber,
  offset = { x: 0, y: 0 }
) {
  const items = [];

  if (!tree) return items;

  for (const shape of arr(tree['p:sp'])) {
    const position = getPosition(shape, offset);

    const paragraphs = parseTextBody(
      shape['p:txBody'],
      theme
    );

    if (paragraphs.length) {
      items.push({
        kind: 'text',
        x: position.x,
        y: position.y,
        title: isTitle(shape),
        paragraphs,
        name: getShapeName(shape)
      });
    }
  }

  for (const frame of arr(tree['p:graphicFrame'])) {
    const position = getPosition(frame, offset);

    const table = parseTable(
      frame,
      theme,
      position
    );

    if (table) {
      items.push(table);
    } else {
      warnings.push({
        slide: slideNumber,
        shape: getShapeName(frame),
        issue: 'Graphic frame not extracted'
      });
    }
  }

  for (const group of arr(tree['p:grpSp'])) {
    const position = getPosition(group, offset);

    items.push(
      ...walkShapes(
        group,
        theme,
        warnings,
        slideNumber,
        position
      )
    );
  }

  for (const picture of arr(tree['p:pic'])) {
    warnings.push({
      slide: slideNumber,
      shape: getShapeName(picture),
      issue: 'Image omitted; OCR not supported'
    });
  }

  return items;
}

function orderItems(items, slideWidth) {
  const titles = items
    .filter(item => item.title)
    .sort((a, b) => a.y - b.y || a.x - b.x);

  const rest = items.filter(item => !item.title);

  const mid = slideWidth / 2;

  const left = rest.filter(item => item.x < mid * 0.85);
  const right = rest.filter(item => item.x > mid * 1.05);

  const center = rest.filter(
    item => !left.includes(item) && !right.includes(item)
  );

  if (
    left.length >= 2 &&
    right.length >= 2 &&
    center.length === 0
  ) {
    return {
      items: [
        ...titles,
        ...left.sort((a, b) => a.y - b.y || a.x - b.x),
        ...right.sort((a, b) => a.y - b.y || a.x - b.x)
      ],
      twoColumn: true
    };
  }

  return {
    items: [
      ...titles,
      ...rest.sort((a, b) => a.y - b.y || a.x - b.x)
    ],
    twoColumn: false
  };
}

function renderRuns(runs) {
  return runs.map(run => {
    const text = escapeHTML(run.text)
      .replace(/\n/g, '<br>');

    if (run.color) {
      return `<span style="color:${run.color}">${text}</span>`;
    }

    return `<span>${text}</span>`;
  }).join('');
}

function renderParagraph(paragraph) {
  const indent = paragraph.level * 14;

  return `
    <p style="
      margin:3px 0;
      margin-left:${indent}px;
      line-height:1.25;
    ">
      ${renderRuns(paragraph.runs)}
    </p>
  `;
}

function renderTable(item) {
  const rows = item.rows.map(row => {
    const cells = row.map(cell => {
      const content = cell.paragraphs
        .map(renderParagraph)
        .join('');

      return `<td>${content}</td>`;
    }).join('');

    return `<tr>${cells}</tr>`;
  }).join('');

  return `
    <table style="
      border-collapse:collapse;
      width:100%;
      margin:8px 0;
      table-layout:fixed;
    ">
      ${rows}
    </table>
  `;
}

function renderSlide(slide, index) {
  let html = `
    <section style="
      border-bottom:1px solid #ddd;
      padding:12px 0;
   import JSZip from 'jszip';

// 获取页面元素
const fileInput = document.getElementById('pptFile');
const fileInfo = document.getElementById('fileInfo');
const convertBtn = document.getElementById('convertBtn');
const status = document.getElementById('status');

// 当前选择的文件
let selectedFile = null;

// 监听文件选择
fileInput.addEventListener('change', () => {
    selectedFile = fileInput.files[0] || null;

    if (!selectedFile) {
        fileInfo.textContent = '尚未选择文件';
        convertBtn.disabled = true;
        return;
    }

    if (!selectedFile.name.toLowerCase().endsWith('.pptx')) {
        fileInfo.textContent = '请选择 PPTX 文件';
        convertBtn.disabled = true;
        return;
    }

    fileInfo.textContent =
        `文件：${selectedFile.name}
         大小：${(selectedFile.size / 1024).toFixed(1)} KB`;

    convertBtn.disabled = false;
    status.textContent = '文件已准备好';
});

// 提取 PPTX 内容
async function extractPPTX(file) {

    const arrayBuffer = await file.arrayBuffer();

    const zip = await JSZip.loadAsync(arrayBuffer);

    // 查找幻灯片 XML
    const slideFiles = Object.keys(zip.files)
        .filter(name =>
            /^ppt\/slides\/slide\d+\.xml$/.test(name)
        )
        .sort((a, b) => {
            const numA = parseInt(a.match(/slide(\d+)/)[1]);
            const numB = parseInt(b.match(/slide(\d+)/)[1]);
            return numA - numB;
        });

    const slides = [];

    for (const slideFile of slideFiles) {

        const xmlText = await zip.file(slideFile).async('text');

        const parser = new DOMParser();

        const xml = parser.parseFromString(
            xmlText,
            'application/xml'
        );

        const textNodes = xml.getElementsByTagName('a:t');

        const texts = [];

        for (const node of textNodes) {
            if (node.textContent.trim()) {
                texts.push(node.textContent);
            }
        }

        slides.push({
            slide: slideFile,
            texts: texts
        });
    }

    return slides;
}

// 开始转换
convertBtn.addEventListener('click', async () => {

    if (!selectedFile) return;

    convertBtn.disabled = true;

    status.textContent = '正在读取 PPTX...';

    try {

        const slides = await extractPPTX(selectedFile);

        let output = '';

        slides.forEach((slide, index) => {

            output += `\n第 ${index + 1} 张幻灯片\n`;

            slide.texts.forEach(text => {
                output += text + '\n';
            });

        });

        status.textContent =
            `提取成功！共 ${slides.length} 张幻灯片。`;

        // 显示提取结果
        let result = document.getElementById('result');

        if (!result) {
            result = document.createElement('pre');
            result.id = 'result';
            result.style.whiteSpace = 'pre-wrap';
            result.style.wordBreak = 'break-word';
            document.body.appendChild(result);
        }

        result.textContent = output;

    } catch (error) {

        console.error(error);

        status.textContent =
            '读取失败：' + error.message;

    } finally {

        convertBtn.disabled = false;

    }

});
