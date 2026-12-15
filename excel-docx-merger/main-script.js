/*!
 * Excel → DOCX Merger Library
 * v1.0.0
 *
 * Usage:
 *   <script src="excel-docx-merger-lib.js"></script>
 *   <script>
 *     await ExcelDocxMerger.run({
 *       xlsx: 'https://example.com/data.xlsx',   // or File, ArrayBuffer, array, sheets object
 *       docx: 'https://example.com/template.docx',
 *       sheet: 'Main',
 *       common: 'id',
 *       name: 'full_name',
 *       sort: 'last_name',
 *       repeating: true,
 *       crop: true,
 *       join: { mode: 'pagebreak' },             // or false, or { mode: 'newlines', count: 2 }
 *       onProgress: (cur, tot, msg) => {},
 *       onLog: (msg) => {},
 *     });
 *   </script>
 *
 * All options documented in the `run` function below.
 * Returns { docxFiles, joinedBlob, zipBlob, logs, downloaded }.
 */
(function (global) {
  'use strict';

  // =====================================================================
  // DEPENDENCY LOADING
  // =====================================================================
  const CDN = {
    xlsx:     'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js',
    jszip:    'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js',
    nunjucks: 'https://cdnjs.cloudflare.com/ajax/libs/nunjucks/3.2.4/nunjucks.min.js',
  };

  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const existing = document.querySelector(`script[data-merger-src="${src}"]`);
      if (existing) {
        if (existing.dataset.loaded === 'true') return resolve();
        existing.addEventListener('load',  () => resolve());
        existing.addEventListener('error', () => reject(new Error(`Failed to load ${src}`)));
        return;
      }
      const s = document.createElement('script');
      s.src = src;
      s.dataset.mergerSrc = src;
      s.onload  = () => { s.dataset.loaded = 'true'; resolve(); };
      s.onerror = () => reject(new Error(`Failed to load ${src}`));
      document.head.appendChild(s);
    });
  }

  let depsPromise = null;
  function ensureDeps() {
    if (depsPromise) return depsPromise;
    depsPromise = (async () => {
      if (typeof global.XLSX     === 'undefined') await loadScript(CDN.xlsx);
      if (typeof global.JSZip    === 'undefined') await loadScript(CDN.jszip);
      if (typeof global.nunjucks === 'undefined') await loadScript(CDN.nunjucks);
      if (typeof global.XLSX     === 'undefined') throw new Error('XLSX failed to load');
      if (typeof global.JSZip    === 'undefined') throw new Error('JSZip failed to load');
      if (typeof global.nunjucks === 'undefined') throw new Error('nunjucks failed to load');
    })();
    return depsPromise;
  }

  // =====================================================================
  // NUNJUCKS ENVIRONMENT
  // =====================================================================
  let _jinjaEnv = null;
  function getJinjaEnv() {
    if (_jinjaEnv) return _jinjaEnv;
    _jinjaEnv = new global.nunjucks.Environment(null, {
      autoescape: true,
      throwOnUndefined: false,
    });
    _jinjaEnv.addGlobal('get', (d, k) =>
      (d != null && d[k] !== undefined && d[k] !== null) ? d[k] : ''
    );
    return _jinjaEnv;
  }

  // =====================================================================
  // IMAGE HELPERS
  // =====================================================================
  const IMAGE_EXT_MIME = {
    png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
    gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp',
  };
  const MIME_EXT = {
    'image/png': 'png', 'image/jpeg': 'jpg', 'image/jpg': 'jpg',
    'image/gif': 'gif', 'image/bmp': 'bmp', 'image/webp': 'webp',
  };

  function extToMime(ext) { return IMAGE_EXT_MIME[String(ext).toLowerCase()] || 'image/png'; }
  function mimeToExt(mime) { return MIME_EXT[String(mime || '').toLowerCase().split(';')[0]] || 'png'; }

  function getImageDimensions(bytes) {
    const b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4E && b[3] === 0x47) {
      return {
        width:  (b[16] << 24) | (b[17] << 16) | (b[18] << 8) | b[19],
        height: (b[20] << 24) | (b[21] << 16) | (b[22] << 8) | b[23],
        ext: 'png',
      };
    }
    if (b.length > 10 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) {
      return { width: b[6] | (b[7] << 8), height: b[8] | (b[9] << 8), ext: 'gif' };
    }
    if (b.length > 4 && b[0] === 0xFF && b[1] === 0xD8) {
      let i = 2;
      while (i + 9 < b.length) {
        if (b[i] !== 0xFF) { i++; continue; }
        const marker = b[i + 1];
        if (marker === 0xD9 || marker === 0xDA) break;
        if (marker >= 0xC0 && marker <= 0xCF && marker !== 0xC4 && marker !== 0xC8 && marker !== 0xCC) {
          return {
            height: (b[i + 5] << 8) | b[i + 6],
            width:  (b[i + 7] << 8) | b[i + 8],
            ext: 'jpg',
          };
        }
        const segLen = (b[i + 2] << 8) | b[i + 3];
        if (segLen < 2) break;
        i += 2 + segLen;
      }
    }
    if (b.length > 30 && b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 &&
        b[8] === 0x57 && b[9] === 0x45 && b[10] === 0x42 && b[11] === 0x50) {
      const chunk = String.fromCharCode(b[12], b[13], b[14], b[15]);
      if (chunk === 'VP8 ') return { width: (b[26] | (b[27] << 8)) & 0x3FFF, height: (b[28] | (b[29] << 8)) & 0x3FFF, ext: 'webp' };
      if (chunk === 'VP8L') {
        const w = 1 + (((b[21] & 0x3F) << 8) | b[22]);
        const h = 1 + (((b[23] & 0x0F) << 10) | (b[24] << 2) | ((b[25] & 0xC0) >> 6));
        return { width: w, height: h, ext: 'webp' };
      }
      if (chunk === 'VP8X') {
        const w = 1 + (b[24] | (b[25] << 8) | (b[26] << 16));
        const h = 1 + (b[27] | (b[28] << 8) | (b[29] << 16));
        return { width: w, height: h, ext: 'webp' };
      }
    }
    return null;
  }

  async function fetchImage(src, cache) {
    if (cache.has(src)) return cache.get(src);
    let result;
    if (/^data:image\//i.test(src)) {
      const m = src.match(/^data:([^;]+);base64,(.+)$/i);
      if (!m) throw new Error('Invalid data URL');
      const bin = atob(m[2]);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      result = { bytes: bytes.buffer, ext: mimeToExt(m[1]) };
    } else {
      const resp = await fetch(src);
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const blob = await resp.blob();
      const bytes = await blob.arrayBuffer();
      let ext = (blob.type && blob.type.startsWith('image/'))
        ? mimeToExt(blob.type)
        : (src.split('?')[0].split('#')[0].split('.').pop() || 'png').toLowerCase();
      if (!IMAGE_EXT_MIME[ext]) ext = 'png';
      result = { bytes, ext };
    }
    cache.set(src, result);
    return result;
  }

  function findDrawings(xml) {
    const results = [];
    const re = /<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/g;
    let m;
    while ((m = re.exec(xml)) !== null) {
      const drawingXml = m[0];
      const docPrMatch = drawingXml.match(/<wp:docPr\b([^>]*)>/);
      const blipMatch  = drawingXml.match(/<a:blip\b[^>]*\br:embed="([^"]+)"/);
      if (!blipMatch) continue;
      const cxM = drawingXml.match(/<wp:extent\b[^>]*\bcx="(\d+)"/);
      const cyM = drawingXml.match(/<wp:extent\b[^>]*\bcy="(\d+)"/);
      let name = '', descr = '', id = '';
      if (docPrMatch) {
        const attrs = docPrMatch[1];
        const idM    = attrs.match(/\bid="([^"]+)"/);
        const nameM  = attrs.match(/\bname="([^"]+)"/);
        const descrM = attrs.match(/\bdescr="([^"]+)"/);
        id    = idM    ? idM[1] : '';
        name  = nameM  ? decodeXmlEntities(nameM[1])  : '';
        descr = descrM ? decodeXmlEntities(descrM[1]) : '';
      }
      results.push({
        xml: drawingXml, index: m.index, length: drawingXml.length,
        rId: blipMatch[1], name, descr, id,
        cx: cxM ? parseInt(cxM[1], 10) : 0,
        cy: cyM ? parseInt(cyM[1], 10) : 0,
      });
    }
    return results;
  }

  function addSrcRectToDrawing(drawingXml, l, t, r, b) {
    const srcRect = `<a:srcRect l="${l}" t="${t}" r="${r}" b="${b}"/>`;
    if (/<a:srcRect\b[^>]*\/>/.test(drawingXml))
      return drawingXml.replace(/<a:srcRect\b[^>]*\/>/, srcRect);
    if (/<a:blip\b[^>]*\/>/.test(drawingXml))
      return drawingXml.replace(/(<a:blip\b[^>]*\/>)/, `$1${srcRect}`);
    if (/<a:blip\b[^>]*>[\s\S]*?<\/a:blip>/.test(drawingXml))
      return drawingXml.replace(/(<a:blip\b[^>]*>[\s\S]*?<\/a:blip>)/, `$1${srcRect}`);
    return drawingXml;
  }

  function computeCrop(srcW, srcH, targetCx, targetCy) {
    if (!srcW || !srcH || !targetCx || !targetCy) return null;
    const srcAspect = srcW / srcH;
    const targetAspect = targetCx / targetCy;
    if (Math.abs(srcAspect - targetAspect) < 0.005) return null;
    let l = 0, t = 0, r = 0, b = 0;
    if (srcAspect > targetAspect) {
      const each = Math.round((1 - targetAspect / srcAspect) * 100000 / 2);
      l = r = each;
    } else {
      const each = Math.round((1 - srcAspect / targetAspect) * 100000 / 2);
      t = b = each;
    }
    return { l, t, r, b };
  }

  // =====================================================================
  // UTILITIES
  // =====================================================================
  function sanitizeFilename(filename, replacement) {
    if (replacement === undefined) replacement = '_';
    if (filename == null) filename = '';
    filename = String(filename);
    let s = filename.replace(/[<>:"/\\|?*\x00-\x1F]/g, replacement);
    s = s.replace(/^[ .]+|[ .]+$/g, '');
    const reserved = new Set([
      'CON', 'PRN', 'AUX', 'NUL',
      ...Array.from({ length: 9 }, (_, i) => `COM${i + 1}`),
      ...Array.from({ length: 9 }, (_, i) => `LPT${i + 1}`),
    ]);
    if (reserved.has(s.toUpperCase())) s += '_file';
    return s;
  }

  function sanitizeSheetName(name) {
    let s = String(name).replace(/[:\\/?*\[\]]/g, '_');
    s = s.replace(/^'+|'+$/g, '');
    if (s.length > 31) s = s.slice(0, 31);
    if (!s) s = 'Sheet';
    return s;
  }

  function escapeRegex(s) {
    return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }

  function decodeXmlEntities(s) {
    return String(s)
      .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&apos;/g, "'");
  }

  function restructureRow(row) {
    const nested = {};
    for (const [col, val] of Object.entries(row)) {
      const keys = col.split('.');
      let cur = nested;
      for (let i = 0; i < keys.length - 1; i++) {
        if (typeof cur[keys[i]] !== 'object' || cur[keys[i]] === null || Array.isArray(cur[keys[i]])) {
          cur[keys[i]] = {};
        }
        cur = cur[keys[i]];
      }
      cur[keys[keys.length - 1]] = val;
    }
    return nested;
  }

  function getNestedValue(d, dottedKey, defaultVal) {
    if (defaultVal === undefined) defaultVal = '';
    if (d != null && dottedKey in d) return d[dottedKey];
    const keys = dottedKey.split('.');
    for (const k of keys) {
      if (d == null) return defaultVal;
      d = d[k];
      if (d === undefined || d === null) return defaultVal;
    }
    return d;
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }

  function extractNameFromUrl(url, fallback) {
    try {
      const u = new URL(url, location.href);
      return decodeURIComponent(u.pathname.split('/').pop() || fallback);
    } catch (_) { return fallback; }
  }

  // =====================================================================
  // DATA LOADING (normalizes many input shapes to a sheets map)
  // =====================================================================
  function parseExcelBuffer(buf, filename) {
    const wb = global.XLSX.read(buf, { type: 'array', cellDates: true });
    const sheets = {};
    for (const name of wb.SheetNames) {
      sheets[name] = global.XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: '', raw: false });
    }
    if (filename && filename.toLowerCase().endsWith('.csv')) {
      const base = filename.replace(/\.csv$/i, '');
      const only = wb.SheetNames[0];
      if (only !== undefined && sheets[only]) {
        sheets[base] = sheets[only];
        delete sheets[only];
      }
    }
    return sheets;
  }

  async function normalizeXlsxInput(xlsx, sheetName) {
    // URL string
    if (typeof xlsx === 'string') {
      const resp = await fetch(xlsx);
      if (!resp.ok) throw new Error(`HTTP ${resp.status} fetching ${xlsx}`);
      const buf = await resp.arrayBuffer();
      return parseExcelBuffer(buf, extractNameFromUrl(xlsx, 'data.xlsx'));
    }
    // File / Blob / Response (has .arrayBuffer)
    if (xlsx && typeof xlsx.arrayBuffer === 'function') {
      const buf = await xlsx.arrayBuffer();
      return parseExcelBuffer(buf, xlsx.name || 'data.xlsx');
    }
    // ArrayBuffer
    if (xlsx instanceof ArrayBuffer) {
      return parseExcelBuffer(xlsx, 'data.xlsx');
    }
    // TypedArray
    if (ArrayBuffer.isView(xlsx)) {
      return parseExcelBuffer(
        xlsx.buffer.slice(xlsx.byteOffset, xlsx.byteOffset + xlsx.byteLength),
        'data.xlsx'
      );
    }
    // Array of objects → single sheet
    if (Array.isArray(xlsx)) {
      return { [sheetName || 'Sheet1']: xlsx };
    }
    // Object with .sheets wrapper
    if (xlsx && typeof xlsx === 'object' && xlsx.sheets && typeof xlsx.sheets === 'object' && !Array.isArray(xlsx.sheets)) {
      return xlsx.sheets;
    }
    // Plain sheets map: { sheetName: [rows...] }
    if (xlsx && typeof xlsx === 'object') {
      const keys = Object.keys(xlsx);
      if (keys.length > 0 && keys.every(k => Array.isArray(xlsx[k]))) {
        return xlsx;
      }
    }
    throw new Error('Unsupported xlsx input format (expected URL, File, ArrayBuffer, array of rows, or sheets map)');
  }

  async function normalizeDocxInput(docx) {
    if (typeof docx === 'string') {
      const resp = await fetch(docx);
      if (!resp.ok) throw new Error(`HTTP ${resp.status} fetching ${docx}`);
      return await resp.arrayBuffer();
    }
    if (docx && typeof docx.arrayBuffer === 'function') {
      return await docx.arrayBuffer();
    }
    if (docx instanceof ArrayBuffer) return docx;
    if (ArrayBuffer.isView(docx)) {
      return docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength);
    }
    throw new Error('Unsupported docx input format (expected URL, File, or ArrayBuffer)');
  }

  // =====================================================================
  // GROUPING + SORT
  // =====================================================================
  function getGroupedDataframes(data, primary, commonColumn) {
    const groupedData = {};
    const groups = [];

    for (const row of data[primary] || []) {
      const group = commonColumn == null ? '__all__' : String(row[commonColumn] ?? '');
      if (!groups.includes(group)) groups.push(group);
      const restructured = restructureRow(row);
      if (!groupedData[group]) groupedData[group] = [];
      groupedData[group].push(restructured);
    }

    for (const [sheetName, sheet] of Object.entries(data)) {
      if (sheetName === primary) continue;
      for (const row of sheet) {
        const group = commonColumn == null ? '__all__' : String(row[commonColumn] ?? '');
        if (!(group in groupedData)) continue;
        const restructured = restructureRow(row);
        for (const gRow of groupedData[group]) {
          if (!sheetName.includes('.')) {
            if (!gRow[sheetName]) gRow[sheetName] = [];
            gRow[sheetName].push(restructured);
          } else {
            const parts = sheetName.split('.');
            let targetPath = gRow, lastTargetPath = null, lastName = null;
            for (const targetName of parts) {
              if (!(targetName in targetPath)) targetPath[targetName] = {};
              lastTargetPath = targetPath;
              lastName = targetName;
              targetPath = targetPath[targetName];
            }
            if (!Array.isArray(lastTargetPath[lastName])) lastTargetPath[lastName] = [];
            lastTargetPath[lastName].push(restructured);
          }
        }
      }
    }

    const finalGrouped = [];
    for (const group of groups) for (const row of groupedData[group]) finalGrouped.push(row);
    return finalGrouped;
  }

  function sortGroupedData(groupedData, sortColumn) {
    if (!sortColumn) return groupedData;
    return [...groupedData].sort((a, b) => {
      const av = getNestedValue(a, sortColumn, '');
      const bv = getNestedValue(b, sortColumn, '');
      const an = parseFloat(av), bn = parseFloat(bv);
      const aNum = !isNaN(an) && String(av).trim() !== '';
      const bNum = !isNaN(bn) && String(bv).trim() !== '';
      if (aNum && bNum) return an - bn;
      return String(av).localeCompare(String(bv));
    });
  }

  // =====================================================================
  // DOCX TEMPLATE ANALYSIS
  // =====================================================================
  function parseTemplateFields(text) {
    const mainColumns = [];
    const loopSheets = {};
    const loopPathsOrder = [];

    const loopOpenRe  = /\{%-?\s*for\s+(\w+)\s+in\s+([\w.]+)(?:\s*\|[^%]*)?\s*-?%\}/g;
    const loopCloseRe = /\{%-?\s*endfor\s*-?%\}/g;

    const events = [];
    let m;
    while ((m = loopOpenRe.exec(text)) !== null) {
      events.push({ type: 'open', varName: m[1], path: m[2], start: m.index, end: m.index + m[0].length });
    }
    while ((m = loopCloseRe.exec(text)) !== null) {
      events.push({ type: 'close', start: m.index, end: m.index + m[0].length });
    }
    events.sort((a, b) => a.start - b.start);

    const stack = [];
    const loops = [];
    for (const ev of events) {
      if (ev.type === 'open') {
        stack.push({ ...ev, contentStart: ev.end, contentEnd: null });
      } else {
        const open = stack.pop();
        if (open) { open.contentEnd = ev.start; loops.push(open); }
      }
    }

    for (const loop of loops) {
      loop.isNestedData = loops.some(other =>
        other !== loop &&
        loop.start > other.contentStart &&
        loop.start < other.contentEnd &&
        (loop.path === other.varName || loop.path.startsWith(other.varName + '.'))
      );
    }

    const varRe = /\{\{-?\s*([\w.]+)(?:\s*\|[^}]*)?\s*-?\}\}/g;
    const vars = [];
    while ((m = varRe.exec(text)) !== null) vars.push({ path: m[1], start: m.index });

    for (const v of vars) {
      let innermost = null;
      for (const loop of loops) {
        if (v.start > loop.contentStart && v.start < loop.contentEnd) {
          if (!innermost || loop.contentStart > innermost.contentStart) innermost = loop;
        }
      }
      if (innermost) {
        if (v.path === innermost.varName) continue;
        if (v.path.startsWith(innermost.varName + '.')) {
          const field = v.path.slice(innermost.varName.length + 1);
          if (!loopSheets[innermost.path]) {
            loopSheets[innermost.path] = {
              varName: innermost.varName,
              columns: [],
              isNestedData: innermost.isNestedData,
            };
            loopPathsOrder.push(innermost.path);
          }
          if (!loopSheets[innermost.path].columns.includes(field)) {
            loopSheets[innermost.path].columns.push(field);
          }
        }
      } else {
        if (!mainColumns.includes(v.path)) mainColumns.push(v.path);
      }
    }

    for (const path of [...loopPathsOrder]) {
      if (loopSheets[path].isNestedData) {
        delete loopSheets[path];
        const idx = loopPathsOrder.indexOf(path);
        if (idx >= 0) loopPathsOrder.splice(idx, 1);
      }
    }
    return { mainColumns, loopSheets, loopPathsOrder, images: [] };
  }

  function pickImageColumnName(descr, name, existingCols, idx) {
    for (const candidate of [descr, name]) {
      if (!candidate) continue;
      const varMatch = candidate.match(/^\s*\{\{-?\s*([\w.]+)\s*(?:\|[^}]*)?\}\}\s*$/);
      let varName = varMatch ? varMatch[1] : candidate;
      if (/^(Picture|Image|Picture\s+\d+|Image\s+\d+)$/i.test(varName)) continue;
      if (/^[a-zA-Z_][\w.]*$/.test(varName)) return varName;
    }
    let n = idx + 1;
    while (existingCols.has(`image_${n}`)) n++;
    return `image_${n}`;
  }

  function hasSplitTags(textParts) {
    const combined = textParts.join('');
    const tagRegex = /\{\{[\s\S]*?\}\}|\{%[\s\S]*?%\}/g;
    let m;
    while ((m = tagRegex.exec(combined)) !== null) {
      const tag = m[0];
      if (!textParts.some(part => part.includes(tag))) return true;
    }
    return false;
  }

  function mergeSplitJinjaTags(xml) {
    return xml.replace(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g, (para) => {
      if (/<w:drawing\b|<w:pict\b|<w:object\b/.test(para)) return para;
      const textParts = [];
      para.replace(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g, (_, t) => { textParts.push(t); return ''; });
      const combined = textParts.join('');
      if (!/\{\{|\{%/.test(combined)) return para;
      if (textParts.length <= 1) return para;
      if (!hasSplitTags(textParts)) return para;
      const pPrMatch = para.match(/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/);
      const pPr = pPrMatch ? pPrMatch[0] : '';
      const rPrMatch = para.match(/<w:r\b[^>]*>\s*(<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>)/);
      const rPr = rPrMatch ? rPrMatch[1] : '';
      return `<w:p>${pPr}<w:r>${rPr}<w:t xml:space="preserve">${combined}</w:t></w:r></w:p>`;
    });
  }

  async function analyzeDocxTemplate(bytes) {
    const zip = await global.JSZip.loadAsync(bytes);
    const targets = [];
    for (const name of Object.keys(zip.files)) {
      if (/^word\/(document|header\d*|footer\d*)\.xml$/.test(name)) targets.push(name);
    }
    let allText = '';
    const rawImages = [];

    for (const name of targets) {
      let xml = await zip.file(name).async('string');
      xml = mergeSplitJinjaTags(xml);

      const paraRegex = /<w:p\b[^>]*>[\s\S]*?<\/w:p>|<w:p\b[^>]*\/>/g;
      const paras = xml.match(paraRegex) || [];
      for (const para of paras) {
        let text = '';
        const tRegex = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g;
        let tm;
        while ((tm = tRegex.exec(para)) !== null) text += tm[1];
        allText += text + '\n';
      }

      const partFilename = name.split('/').pop();
      const relsPath = `word/_rels/${partFilename}.rels`;
      let relsXml = zip.file(relsPath) ? await zip.file(relsPath).async('string') : '';
      const ridToMedia = {};
      if (relsXml) {
        relsXml.replace(/<Relationship\b([^>]*)\/>/g, (_, attrs) => {
          const idM    = attrs.match(/\bId="([^"]+)"/);
          const targetM = attrs.match(/\bTarget="([^"]+)"/);
          const typeM  = attrs.match(/\bType="([^"]+)"/);
          if (idM && targetM && typeM && typeM[1].includes('/image')) {
            ridToMedia[idM[1]] = targetM[1];
          }
          return '';
        });
      }

      const drawings = findDrawings(xml);
      for (const d of drawings) {
        rawImages.push({
          rId: d.rId, mediaPath: ridToMedia[d.rId] || null,
          descr: d.descr, name: d.name, cx: d.cx, cy: d.cy,
          partName: name,
        });
      }
    }

    const parsed = parseTemplateFields(decodeXmlEntities(allText));

    const existingCols = new Set(parsed.mainColumns);
    for (const path of parsed.loopPathsOrder) {
      for (const col of parsed.loopSheets[path].columns) existingCols.add(col);
    }
    const images = rawImages.map((img, idx) => {
      const columnName = pickImageColumnName(img.descr, img.name, existingCols, idx);
      existingCols.add(columnName);
      return { ...img, columnName };
    });

    for (const img of images) {
      if (!parsed.mainColumns.includes(img.columnName)) {
        parsed.mainColumns.push(img.columnName);
      }
    }
    parsed.images = images;
    return parsed;
  }

  // =====================================================================
  // DOCX RENDERING
  // =====================================================================
  function resolveImageUrl(drawing, context, analysis, partName) {
    for (const c of [drawing.descr, drawing.name]) {
      if (!c) continue;
      if (/^https?:\/\//i.test(c)) return c;
      if (/^data:image\//i.test(c)) return c;
      const val = getNestedValue(context, c, null);
      if (val != null && typeof val === 'string') {
        if (/^https?:\/\//i.test(val)) return val;
        if (/^data:image\//i.test(val)) return val;
      }
    }
    if (analysis && analysis.images) {
      const a = analysis.images.find(x =>
        x.rId === drawing.rId && (!partName || x.partName === partName)
      );
      if (a && a.columnName) {
        const val = getNestedValue(context, a.columnName, null);
        if (val != null && typeof val === 'string') {
          if (/^https?:\/\//i.test(val)) return val;
          if (/^data:image\//i.test(val)) return val;
        }
      }
    }
    return null;
  }

  async function renderDocx(templateBytes, context, opts) {
    opts = opts || {};
    const crop = opts.cropImages !== undefined ? opts.cropImages : true;
    const analysis = opts.analysis || null;
    const imageCache = opts.imageCache || new Map();
    const onLog = opts.onLog || function () {};
    const jinjaEnv = getJinjaEnv();

    const zip = await global.JSZip.loadAsync(templateBytes);
    const targets = [];
    for (const name of Object.keys(zip.files)) {
      if (/^word\/(document|header\d*|footer\d*)\.xml$/.test(name)) targets.push(name);
    }
    if (targets.length === 0) throw new Error('Template has no word/document.xml — not a valid .docx?');

    const addedExtensions = new Set();
    let mediaCounter = 1;

    for (const name of targets) {
      let xml = await zip.file(name).async('string');
      xml = mergeSplitJinjaTags(xml);

      let rendered;
      try { rendered = jinjaEnv.renderString(xml, context); }
      catch (e) { throw new Error(`Template render failed in ${name}: ${e.message || e}`); }

      const drawings = findDrawings(rendered);
      if (drawings.length === 0) {
        zip.file(name, rendered);
        continue;
      }

      const partFilename = name.split('/').pop();
      const relsPath = `word/_rels/${partFilename}.rels`;
      let relsXml = zip.file(relsPath) ? await zip.file(relsPath).async('string') : '';
      const ridToTarget = {};
      if (relsXml) {
        relsXml.replace(/<Relationship\b([^>]*)\/>/g, (_, attrs) => {
          const idM = attrs.match(/\bId="([^"]+)"/);
          const targetM = attrs.match(/\bTarget="([^"]+)"/);
          if (idM && targetM) ridToTarget[idM[1]] = targetM[1];
          return '';
        });
      }

      let renderedModified = rendered;
      let relsModified = false;

      for (let i = drawings.length - 1; i >= 0; i--) {
        const drawing = drawings[i];
        const url = resolveImageUrl(drawing, context, analysis, name);
        if (!url) continue;

        const mediaTarget = ridToTarget[drawing.rId];
        if (!mediaTarget) continue;

        let fetched;
        try { fetched = await fetchImage(url, imageCache); }
        catch (e) { onLog(`[IMG ERR] ${url}: ${e.message || e}`); continue; }

        const origExt = (mediaTarget.split('.').pop() || '').toLowerCase();
        const newExt = fetched.ext || 'png';
        const sameFormat = newExt === origExt
          || (newExt === 'jpg' && origExt === 'jpeg')
          || (newExt === 'jpeg' && origExt === 'jpg');

        if (sameFormat) {
          zip.file(`word/${mediaTarget}`, fetched.bytes);
        } else {
          const base = mediaTarget.replace(/\.[^.]+$/, '');
          const newMediaPath = `${base}_${mediaCounter++}.${newExt}`;
          zip.file(`word/${newMediaPath}`, fetched.bytes);
          relsXml = relsXml.replace(
            new RegExp(`(<Relationship\\b[^>]*\\bId="${escapeRegex(drawing.rId)}"[^>]*\\bTarget=")[^"]*(")`),
            `$1${newMediaPath}$2`
          );
          relsModified = true;
          addedExtensions.add(newExt);
        }

        if (crop) {
          const dims = getImageDimensions(fetched.bytes);
          const cropInfo = dims && computeCrop(dims.width, dims.height, drawing.cx, drawing.cy);
          if (cropInfo) {
            const newDrawingXml = addSrcRectToDrawing(
              drawing.xml, cropInfo.l, cropInfo.t, cropInfo.r, cropInfo.b
            );
            renderedModified =
              renderedModified.slice(0, drawing.index) +
              newDrawingXml +
              renderedModified.slice(drawing.index + drawing.length);
          }
        }
      }

      zip.file(name, renderedModified);
      if (relsModified) zip.file(relsPath, relsXml);
    }

    if (addedExtensions.size > 0) {
      const ctPath = '[Content_Types].xml';
      let ctXml = await zip.file(ctPath).async('string');
      for (const ext of addedExtensions) {
        if (!new RegExp(`Extension="${ext}"`, 'i').test(ctXml)) {
          ctXml = ctXml.replace('</Types>',
            `<Default Extension="${ext}" ContentType="${extToMime(ext)}"/></Types>`);
        }
      }
      zip.file(ctPath, ctXml);
    }

    return await zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
  }

  // =====================================================================
  // JOINING (preserves TargetMode / external hyperlinks)
  // =====================================================================
  function stripTrailingSectPr(body) {
    const positions = [];
    const re = /<w:sectPr(?=[\s>])/g;
    let m;
    while ((m = re.exec(body)) !== null) positions.push(m.index);
    for (let i = positions.length - 1; i >= 0; i--) {
      const start = positions[i];
      const closeIdx = body.indexOf('</w:sectPr>', start);
      if (closeIdx < 0) continue;
      const end = closeIdx + '</w:sectPr>'.length;
      if (/^\s*$/.test(body.slice(end))) {
        return { content: body.slice(0, start), sectPr: body.slice(start, end) };
      }
    }
    return { content: body, sectPr: '' };
  }

  function parseRels(xml) {
    const map = new Map();
    if (!xml) return map;
    xml.replace(/<Relationship\b([^>]*)\/>/g, (_, attrs) => {
      const id         = (attrs.match(/\bId="([^"]+)"/) || [])[1];
      const target     = (attrs.match(/\bTarget="([^"]+)"/) || [])[1];
      const type       = (attrs.match(/\bType="([^"]+)"/) || [])[1];
      const targetMode = (attrs.match(/\bTargetMode="([^"]+)"/) || [])[1];
      if (id && target) {
        const entry = { target, type };
        if (targetMode) entry.targetMode = targetMode;
        map.set(id, entry);
      }
      return '';
    });
    return map;
  }

  function serializeRels(map) {
    let out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n';
    for (const [id, { target, type, targetMode }] of map) {
      const tm = targetMode ? ` TargetMode="${targetMode}"` : '';
      out += `  <Relationship Id="${id}" Type="${type}" Target="${target}"${tm}/>\n`;
    }
    return out + '</Relationships>';
  }

  async function joinDocxFiles(docxBlobs, separator) {
    if (docxBlobs.length === 0) throw new Error('No files to join');

    const baseZip = await global.JSZip.loadAsync(await docxBlobs[0].arrayBuffer());
    const baseDocXml = await baseZip.file('word/document.xml').async('string');
    const bodyMatchBase = baseDocXml.match(/<w:body\b[^>]*>([\s\S]*)<\/w:body>/);
    if (!bodyMatchBase) throw new Error('Missing w:body in first docx');
    const { content: firstBody, sectPr: firstSectPr } = stripTrailingSectPr(bodyMatchBase[1]);

    const baseRelsPath = 'word/_rels/document.xml.rels';
    const baseRelsFile = baseZip.file(baseRelsPath);
    const baseRelsXml  = baseRelsFile ? await baseRelsFile.async('string') : '';
    const baseRels = parseRels(baseRelsXml);
    let baseRelsModified = false;

    let maxRid = 0;
    for (const id of baseRels.keys()) {
      const m = id.match(/^rId(\d+)$/);
      if (m) maxRid = Math.max(maxRid, +m[1]);
    }

    const usedMedia = new Set();
    for (const path of Object.keys(baseZip.files)) {
      if (path.startsWith('word/media/')) usedMedia.add(path.slice('word/media/'.length));
    }
    let mediaCounter = 1;
    const addedExtensions = new Set();
    const bodies = [firstBody];

    for (let fi = 1; fi < docxBlobs.length; fi++) {
      const zip = await global.JSZip.loadAsync(await docxBlobs[fi].arrayBuffer());
      const xml = await zip.file('word/document.xml').async('string');
      const bm = xml.match(/<w:body\b[^>]*>([\s\S]*)<\/w:body>/);
      if (!bm) throw new Error(`Missing w:body in docx[${fi}]`);
      const { content } = stripTrailingSectPr(bm[1]);

      const relsPath = 'word/_rels/document.xml.rels';
      const relsFile = zip.file(relsPath);
      const relsXml  = relsFile ? await relsFile.async('string') : '';
      const rels = parseRels(relsXml);

      const ridMap = new Map();
      for (const [oldId, { target, type }] of rels) {
        if (type && type.includes('/image')) {
          const srcPath = 'word/' + target.replace(/^\.?\//, '');
          const file = zip.file(srcPath);
          if (!file) continue;

          let ext = (target.split('.').pop() || '').toLowerCase();
          let newName;
          do { newName = `j${mediaCounter++}.${ext}`; } while (usedMedia.has(newName));
          usedMedia.add(newName);
          addedExtensions.add(ext);

          const bytes = await file.async('arraybuffer');
          baseZip.file('word/media/' + newName, bytes);

          const newId = `rId${++maxRid}`;
          baseRels.set(newId, { target: 'media/' + newName, type });
          baseRelsModified = true;
          ridMap.set(oldId, newId);
        }
      }

      let newBody = content.replace(/\br:embed="([^"]+)"/g, (m, id) => {
        const mapped = ridMap.get(id);
        return mapped ? `r:embed="${mapped}"` : m;
      });
      newBody = newBody.replace(/\br:id="([^"]+)"/g, (m, id) => {
        const mapped = ridMap.get(id);
        return mapped ? `r:id="${mapped}"` : m;
      });
      bodies.push(newBody);
    }

    let sep = '';
    if (separator.type === 'newlines') {
      sep = '<w:p/>'.repeat(Math.max(0, Math.floor(separator.count)));
    } else {
      sep = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    }

    const combinedBody = bodies.join(sep);
    const newXml = baseDocXml.replace(
      /<w:body\b[^>]*>[\s\S]*<\/w:body>/,
      `<w:body>${combinedBody}${firstSectPr}</w:body>`
    );
    baseZip.file('word/document.xml', newXml);

    if (baseRelsModified) {
      baseZip.file(baseRelsPath, serializeRels(baseRels));
    }

    if (addedExtensions.size > 0) {
      let ctXml = await baseZip.file('[Content_Types].xml').async('string');
      for (const ext of addedExtensions) {
        if (!new RegExp(`Extension="${ext}"`, 'i').test(ctXml)) {
          ctXml = ctXml.replace('</Types>',
            `<Default Extension="${ext}" ContentType="${
              { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
                gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' }[ext] || 'application/octet-stream'
            }"/></Types>`);
        }
      }
      baseZip.file('[Content_Types].xml', ctXml);
    }

    return await baseZip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
  }

  // =====================================================================
  // ZIP
  // =====================================================================
  async function buildZip(docxFiles, joinedBlob, logs) {
    const zip = new global.JSZip();
    const docxDir = zip.folder('docx');
    for (const { name, blob } of docxFiles) docxDir.file(name, blob);
    if (joinedBlob) zip.file('joined.docx', joinedBlob);
    zip.file('results.json', JSON.stringify(logs, null, 4));
    return await zip.generateAsync({ type: 'blob' });
  }

  // =====================================================================
  // PIPELINE
  // =====================================================================
  async function renderLoop(groupedData, templateBytes, opts) {
    const logs = { docx: {} };
    const docxFiles = [];
    const total = groupedData.length;
    const onProgress = opts.onProgress || function () {};
    const onLog = opts.onLog || function () {};

    for (let i = 0; i < groupedData.length; i++) {
      const context = groupedData[i];
      const idx = i + 1;

      const fallback = String(idx).padStart(6, '0');
      let filename = opts.nameColumn
        ? String(getNestedValue(context, opts.nameColumn, fallback))
        : 'doc_' + fallback;
      filename = filename.replace(/\./g, '_');
      filename = sanitizeFilename(filename);

      onProgress(idx, total, filename);
      await new Promise(r => setTimeout(r, 0));

      try {
        const docxBlob = await renderDocx(templateBytes, context, {
          cropImages: opts.crop,
          analysis: opts.analysis,
          imageCache: opts.imageCache,
          onLog: onLog,
        });
        docxFiles.push({ name: filename + '.docx', blob: docxBlob });
        logs.docx[filename] = true;
      } catch (e) {
        const msg = (e && e.message) ? e.message : String(e);
        logs.docx[filename] = msg;
        onLog(`[ERR] ${filename}: ${msg}`);
      }
    }
    return { logs, docxFiles };
  }

  function parseJoinOptions(options) {
    // Explicit `join` option wins
    if (options.join !== undefined) {
      if (options.join === false || options.join === null) return null;
      if (options.join === true) return { type: 'pagebreak' };
      if (typeof options.join === 'object') {
        if (options.join.mode === 'newlines') {
          return { type: 'newlines', count: Math.max(0, parseInt(options.join.count, 10) || 2) };
        }
        return { type: 'pagebreak' };
      }
    }
    if (options.combine === false) return null;
    if (options.joinmode === 'newlines') {
      return { type: 'newlines', count: Math.max(0, parseInt(options.joincount, 10) || 2) };
    }
    // Default: join by pagebreak (matches original UI where joinCheck is on)
    return { type: 'pagebreak' };
  }

  // =====================================================================
  // PUBLIC API
  // =====================================================================
  /**
   * Main entry point.
   *
   * @param {Object} options
   * @param {string|File|Blob|ArrayBuffer|Uint8Array|Array|Object} options.xlsx
   *        The spreadsheet data. Accepts:
   *          - URL string (fetched as xlsx)
   *          - File / Blob / Response (has .arrayBuffer())
   *          - ArrayBuffer / Uint8Array (raw xlsx bytes)
   *          - Array of row objects → single sheet
   *          - Object { sheetName: [rows...] } → multi-sheet
   *          - Object { sheets: { sheetName: [rows...] } } → multi-sheet
   * @param {string|File|Blob|ArrayBuffer|Uint8Array} options.docx
   *        The DOCX template. URL, File, or ArrayBuffer.
   * @param {string}   [options.sheet]      Primary sheet name. Defaults to first sheet.
   * @param {string}   [options.common]     Common column for repeating sections.
   * @param {string}   [options.name]       Column whose value becomes the DOCX file name.
   * @param {string}   [options.sort]       Column to sort rows by.
   * @param {boolean}  [options.repeating]  Find repeating sections across sheets. Default true.
   * @param {boolean}  [options.crop]       Crop images to preserve aspect ratio. Default true.
   * @param {Object|boolean|undefined} [options.join]
   *        `false` → no join; `true` → page-break join; `{ mode: 'pagebreak' }` or
   *        `{ mode: 'newlines', count: 2 }`. If omitted, defaults to page-break join
   *        (matching the original UI where "Combine" is checked).
   * @param {boolean}  [options.combine]    Legacy alias for `join` (true/false).
   * @param {string}   [options.joinmode]   Legacy: 'pagebreak' | 'newlines'.
   * @param {number}   [options.joincount]  Legacy: number of newlines when joinmode='newlines'.
   * @param {boolean}  [options.download]   Default true. Set false to skip the download.
   * @param {string}   [options.filename]   Base name for the zip download. Defaults to the sheet name.
   * @param {Function} [options.onProgress] (current, total, message) => void
   * @param {Function} [options.onLog]      (message) => void
   *
   * @returns {Promise<{
   *   docxFiles: Array<{ name: string, blob: Blob }>,
   *   joinedBlob: Blob | null,
   *   zipBlob: Blob | null,
   *   logs: Object,
   *   downloaded: string | null,
   * }>}
   */
  async function run(options) {
    if (!options || typeof options !== 'object') {
      throw new Error('ExcelDocxMerger.run requires an options object');
    }
    if (!options.xlsx) throw new Error('Missing required option: xlsx');
    if (!options.docx) throw new Error('Missing required option: docx');

    const onLog = typeof options.onLog === 'function' ? options.onLog : function () {};
    const onProgress = typeof options.onProgress === 'function' ? options.onProgress : function () {};

    onProgress(0, 0, 'Loading dependencies...');
    await ensureDeps();

    onProgress(0, 0, 'Loading data and template...');
    const [sheets, templateBytes] = await Promise.all([
      normalizeXlsxInput(options.xlsx, options.sheet),
      normalizeDocxInput(options.docx),
    ]);

    onProgress(0, 0, 'Analyzing template...');
    let analysis = null;
    try {
      analysis = await analyzeDocxTemplate(templateBytes);
      if (analysis.images && analysis.images.length > 0) {
        onLog(`Template images detected: ${analysis.images.map(i => i.columnName).join(', ')}`);
      }
    } catch (e) {
      onLog(`[WARN] Template analysis failed: ${e.message || e}`);
    }

    const sheetNames = Object.keys(sheets);
    if (sheetNames.length === 0) throw new Error('No sheets found in data');

    const primarySheet = options.sheet || sheetNames[0];
    if (!sheetNames.includes(primarySheet)) {
      throw new Error(`Sheet "${primarySheet}" not found in data (available: ${sheetNames.join(', ')})`);
    }

    const findRepeating = options.repeating !== false;
    const commonColumn = options.common || null;
    const dataToUse = (sheetNames.length <= 1 || !findRepeating || !commonColumn)
      ? { [primarySheet]: sheets[primarySheet] }
      : sheets;

    if (sheetNames.length > 1 && (!findRepeating || !commonColumn)) {
      onLog(`Using only sheet "${primarySheet}" (no repeating sections).`);
    }

    let grouped = getGroupedDataframes(dataToUse, primarySheet, commonColumn);
    if (!grouped || grouped.length === 0) {
      throw new Error('No data rows to process');
    }

    if (options.sort) {
      grouped = sortGroupedData(grouped, options.sort);
    }

    const joinSpec = parseJoinOptions(options);
    const imageCache = new Map();

    onProgress(0, 0, `Processing ${grouped.length} record(s)...`);

    const { logs, docxFiles } = await renderLoop(grouped, templateBytes, {
      nameColumn: options.name || null,
      crop: options.crop !== false,
      analysis,
      imageCache,
      onProgress,
      onLog,
    });

    let joinedBlob = null;
    if (joinSpec && docxFiles.length > 0) {
      onProgress(0, 0, 'Joining DOCX files...');
      try {
        joinedBlob = await joinDocxFiles(docxFiles.map(f => f.blob), joinSpec);
        logs['joined.docx'] = true;
        onLog(`Joined ${docxFiles.length} files → joined.docx`);
      } catch (e) {
        const msg = (e && e.message) ? e.message : String(e);
        logs['joined.docx'] = msg;
        onLog(`[JOIN ERR] ${msg}`);
      }
    }

    // ---- Delivery ----
    const download = options.download !== false;
    let zipBlob = null;
    let downloaded = null;

    if (download) {
      if (docxFiles.length === 1) {
        // Single output → download the DOCX directly.
        const f = docxFiles[0];
        downloadBlob(f.blob, options.filename ? `${options.filename}.docx` : f.name);
        downloaded = options.filename ? `${options.filename}.docx` : f.name;
      } else {
        // Multiple outputs → download the zip (matches original behavior).
        onProgress(0, 0, 'Zipping...');
        zipBlob = await buildZip(docxFiles, joinedBlob, logs);
        const baseName = sanitizeFilename(options.filename || primarySheet);
        const zipName = `${baseName}.zip`;
        downloadBlob(zipBlob, zipName);
        downloaded = zipName;
        onLog(`Downloaded: ${zipName}`);
      }
    } else if (docxFiles.length > 1) {
      // Still build the zip so callers can access it programmatically.
      zipBlob = await buildZip(docxFiles, joinedBlob, logs);
    }

    onProgress(0, 0, 'Done.');
    return { docxFiles, joinedBlob, zipBlob, logs, downloaded };
  }

  /**
   * Convenience: inspect a template and return its detected fields / loops / images.
   */
  async function analyzeTemplate(docx) {
    await ensureDeps();
    const bytes = await normalizeDocxInput(docx);
    return await analyzeDocxTemplate(bytes);
  }

  global.ExcelDocxMerger = {
    run,
    analyzeTemplate,
    version: '1.0.0',
  };

})(typeof window !== 'undefined' ? window : globalThis);