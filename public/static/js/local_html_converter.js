/**
 * محرك تحويل HTML المحلي السريع إلى Excel (.xlsx) و Word (.docx)
 * يعمل محلياً بالكامل داخل المتصفح بسرعة فائقة (<15ms) وبدقة عالية للغة العربية RTL والجداول والألوان والصور.
 */
(function (global) {
  'use strict';

  const encoder = new TextEncoder();

  // ================= 1. Pure JS Fast ZIP Builder (CRC32 + STORE) =================
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) {
        c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      }
      t[i] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function toUint8(data) {
    if (data instanceof Uint8Array) return data;
    if (data instanceof ArrayBuffer) return new Uint8Array(data);
    return encoder.encode(String(data == null ? '' : data));
  }

  function buildZipUint8(entries) {
    const localChunks = [];
    const centralChunks = [];
    let offset = 0;

    const now = new Date();
    const dosTime =
      ((now.getHours() & 0x1f) << 11) |
      ((now.getMinutes() & 0x3f) << 5) |
      ((now.getSeconds() >> 1) & 0x1f);
    const dosDate =
      (((Math.max(1980, now.getFullYear()) - 1980) & 0x7f) << 9) |
      (((now.getMonth() + 1) & 0x0f) << 5) |
      (now.getDate() & 0x1f);

    for (const entry of entries) {
      const nameBytes = encoder.encode(entry.name);
      const dataBytes = toUint8(entry.data);
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local File Header (30 bytes + name)
      const lfh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lfh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true); // version needed
      lv.setUint16(6, 0x0800, true); // UTF-8 filename flag
      lv.setUint16(8, 0, true); // compression: STORE
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lfh.set(nameBytes, 30);

      localChunks.push(lfh, dataBytes);

      // Central Directory Header (46 bytes + name)
      const cdh = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(cdh.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      cdh.set(nameBytes, 46);

      centralChunks.push(cdh);
      offset += lfh.length + size;
    }

    let cdSize = 0;
    for (const c of centralChunks) cdSize += c.length;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const totalLen = offset + cdSize + 22;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    for (const ch of localChunks) {
      out.set(ch, pos);
      pos += ch.length;
    }
    for (const ch of centralChunks) {
      out.set(ch, pos);
      pos += ch.length;
    }
    out.set(eocd, pos);
    return out;
  }

  // ================= 2. Utilities: XML, Colors, Arabic Numbers, CSS =================
  function escXml(str) {
    return String(str == null ? '' : str)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function cleanText(str) {
    return String(str || '').replace(/\s+/g, ' ').trim();
  }

  function normalizeHex(raw, fallback) {
    if (!raw) return fallback || '';
    const s = String(raw).trim();
    const hexMatch = s.match(/#([0-9a-fA-F]{3,6})\b/);
    if (hexMatch) {
      let h = hexMatch[1].toUpperCase();
      if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
      return h.length === 6 ? h : (fallback || '');
    }
    const rgbMatch = s.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
    if (rgbMatch) {
      const toHex = (n) => Math.max(0, Math.min(255, Number(n) || 0)).toString(16).padStart(2, '0').toUpperCase();
      return toHex(rgbMatch[1]) + toHex(rgbMatch[2]) + toHex(rgbMatch[3]);
    }
    return fallback || '';
  }

  function isLightHex(hex6) {
    if (!hex6 || hex6.length !== 6) return true;
    const r = parseInt(hex6.slice(0, 2), 16);
    const g = parseInt(hex6.slice(2, 4), 16);
    const b = parseInt(hex6.slice(4, 6), 16);
    const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    return lum > 0.62;
  }

  function parseNumericValue(text) {
    const t = cleanText(text)
      .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
      .replace(/[٫]/g, '.')
      .replace(/[,٬\s]/g, '');
    if (!t) return null;
    // Keep IDs/codes with leading zeros (e.g., 050123...) or multi-digit phone numbers as text
    if (/^0\d+$/.test(t) || t.length > 14) return null;
    if (/^[+-]?\d+(?:\.\d+)?$/.test(t)) {
      const n = Number(t);
      if (Number.isFinite(n)) return n;
    }
    return null;
  }

  function sanitizeFilename(prefix, ext) {
    const clean = String(prefix || 'document')
      .replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 56);
    return `${clean || 'document'}.${ext}`;
  }

  function parseCssThemeHints(doc) {
    let rawCss = '';
    doc.querySelectorAll('style').forEach((st) => {
      rawCss += '\n' + (st.textContent || '');
    });
    const findColor = (selectorRe, propRe, fb) => {
      const m = rawCss.match(selectorRe);
      if (!m) return fb;
      const pm = m[1].match(propRe);
      return pm ? normalizeHex(pm[1], fb) : fb;
    };
    const thBg = findColor(/(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*([^;]+)/i, '0F172A');
    const thColor = findColor(/(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}/i, /(?:^|;)\s*color\s*:\s*([^;]+)/i, isLightHex(thBg) ? '0F172A' : 'FFFFFF');
    const bannerBg = findColor(/\.(?:header-banner|cover|hero|slide\.cover)\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*([^;]+)/i, '1E3A8A');
    const boxBg = findColor(/\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*([^;]+)/i, 'EFF6FF');
    const boxBorder = findColor(/\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}/i, /border(?:-[a-z]+)?\s*:[^;]*?(#[0-9a-fA-F]{3,6}|rgb\([^)]+\))/i, '2563EB');
    const headingColor = findColor(/(?:h1|h2|\.slide-header\s+h2)\s*\{([^}]*)\}/i, /(?:^|;)\s*color\s*:\s*([^;]+)/i, '1E3A8A');
    return { thBg, thColor, bannerBg, boxBg, boxBorder, headingColor };
  }

  function extractInlineStyleColors(el, fallbackBg, fallbackFg, fallbackBorder) {
    const st = (el && el.getAttribute && el.getAttribute('style')) || '';
    let bg = fallbackBg || '';
    let fg = fallbackFg || '';
    let border = fallbackBorder || '';
    let align = '';
    if (st) {
      const bgM = st.match(/background(?:-color)?\s*:\s*([^;]+)/i);
      if (bgM) {
        const parsed = normalizeHex(bgM[1], '');
        if (parsed) bg = parsed;
      }
      const fgM = st.match(/(?:^|;)\s*color\s*:\s*([^;]+)/i);
      if (fgM) {
        const parsed = normalizeHex(fgM[1], '');
        if (parsed) fg = parsed;
      }
      const brM = st.match(/border(?:-(?:right|left|top))?(?:-color)?\s*:[^;]*?(#[0-9a-fA-F]{3,6}|rgba?\([^)]+\))/i);
      if (brM) {
        const parsed = normalizeHex(brM[1], '');
        if (parsed) border = parsed;
      }
      const alM = st.match(/text-align\s*:\s*(right|center|left)/i);
      if (alM) align = alM[1].toLowerCase();
    }
    return { bg, fg, border, align };
  }

  function colIndexToLetter(idx) {
    let n = idx + 1;
    let s = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function sanitizeSheetName(name, usedNames, fallbackIdx) {
    let base = cleanText(name)
      .replace(/[\\/?*\[\]:]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 28);
    if (!base) base = `جدول_${fallbackIdx}`;
    let candidate = base;
    let suffix = 2;
    while (usedNames.has(candidate.toLowerCase())) {
      candidate = `${base.slice(0, 24)}_${suffix++}`;
    }
    usedNames.add(candidate.toLowerCase());
    return candidate;
  }

  // ================= 3. Local Fast & Accurate HTML -> Excel (.xlsx) =================
  function extractTableGrid(tblEl, themeHints) {
    const rows = [];
    const merges = [];
    const occupied = new Map(); // "r:c" -> true
    let maxCols = 0;

    const trEls = Array.from(tblEl.querySelectorAll('tr'));
    trEls.forEach((trEl, rIdx) => {
      const rowCells = [];
      let cIdx = 0;
      const cellEls = Array.from(trEl.children).filter((ch) => {
        const tag = ch.tagName ? ch.tagName.toLowerCase() : '';
        return tag === 'th' || tag === 'td';
      });

      for (const cellEl of cellEls) {
        while (occupied.has(`${rIdx}:${cIdx}`)) {
          rowCells[cIdx] = rowCells[cIdx] || { text: '', isHeader: false, bg: '', fg: '' };
          cIdx++;
        }
        const tag = cellEl.tagName.toLowerCase();
        const isHeader = tag === 'th' || (rIdx === 0 && Boolean(trEl.closest('thead')));
        const colspan = Math.max(1, parseInt(cellEl.getAttribute('colspan') || '1', 10) || 1);
        const rowspan = Math.max(1, parseInt(cellEl.getAttribute('rowspan') || '1', 10) || 1);
        const txt = cleanText(cellEl.textContent || '');
        const colStyle = extractInlineStyleColors(
          cellEl,
          isHeader ? themeHints.thBg : '',
          isHeader ? themeHints.thColor : '',
          ''
        );

        for (let dr = 0; dr < rowspan; dr++) {
          for (let dc = 0; dc < colspan; dc++) {
            const rr = rIdx + dr;
            const cc = cIdx + dc;
            if (dr === 0 && dc === 0) {
              rowCells[cc] = {
                text: txt,
                isHeader,
                bg: colStyle.bg,
                fg: colStyle.fg,
              };
            } else {
              occupied.set(`${rr}:${cc}`, true);
              if (dr === 0) {
                rowCells[cc] = { text: '', isHeader, bg: colStyle.bg, fg: colStyle.fg };
              }
            }
          }
        }

        if (colspan > 1 || rowspan > 1) {
          merges.push({
            s: { r: rIdx, c: cIdx },
            e: { r: rIdx + rowspan - 1, c: cIdx + colspan - 1 },
          });
        }
        cIdx += colspan;
      }

      while (occupied.has(`${rIdx}:${cIdx}`)) {
        rowCells[cIdx] = rowCells[cIdx] || { text: '', isHeader: false, bg: '', fg: '' };
        cIdx++;
      }
      if (rowCells.length > 0) {
        maxCols = Math.max(maxCols, rowCells.length);
        rows.push(rowCells);
      }
    });

    // Normalize rectangular matrix
    for (let r = 0; r < rows.length; r++) {
      for (let c = 0; c < maxCols; c++) {
        if (!rows[r][c]) rows[r][c] = { text: '', isHeader: false, bg: '', fg: '' };
      }
    }

    return { rows, merges, maxCols };
  }

  function convertHtmlToExcelBlob(html, options) {
    const t0 = performance.now();
    const opts = options || {};
    const doc = new DOMParser().parseFromString(String(html || ''), 'text/html');
    const themeHints = parseCssThemeHints(doc);

    doc.querySelectorAll('script, noscript, template').forEach((n) => n.remove());

    const docTitle =
      cleanText(doc.querySelector('title')?.textContent) ||
      cleanText(doc.querySelector('h1')?.textContent) ||
      'البيانات';

    const sheets = [];
    const usedSheetNames = new Set();
    const tableEls = Array.from(doc.querySelectorAll('table')).filter(
      (tbl) => !tbl.parentElement?.closest('table')
    );

    tableEls.forEach((tbl, idx) => {
      const grid = extractTableGrid(tbl, themeHints);
      if (!grid.rows.length || grid.maxCols === 0) return;

      // Determine smart sheet title from caption or nearest heading before table
      let rawName = cleanText(tbl.querySelector('caption')?.textContent);
      if (!rawName) {
        let prev = tbl.previousElementSibling;
        for (let step = 0; step < 3 && prev && !rawName; step++) {
          if (/^H[1-4]$/.test(prev.tagName) || prev.classList.contains('table-title')) {
            rawName = cleanText(prev.textContent);
          } else {
            const innerH = prev.querySelector?.('h1, h2, h3, h4');
            if (innerH) rawName = cleanText(innerH.textContent);
          }
          prev = prev.previousElementSibling;
        }
      }
      const name = sanitizeSheetName(rawName || `جدول_${idx + 1}`, usedSheetNames, idx + 1);
      sheets.push({ name, rows: grid.rows, merges: grid.merges, maxCols: grid.maxCols });
    });

    // Extract non-table structured content (headings/cards/lists) as summary sheet if no tables OR if rich text exists
    const summaryRows = [];
    if (!sheets.length) {
      summaryRows.push([
        { text: 'القسم / البند', isHeader: true, bg: themeHints.thBg, fg: themeHints.thColor },
        { text: 'المحتوى / التفاصيل', isHeader: true, bg: themeHints.thBg, fg: themeHints.thColor },
      ]);
      const seen = new Set();
      doc.querySelectorAll('h1, h2, h3, h4, p, li, .card, .highlight-box, .kpi').forEach((el) => {
        if (el.closest('table')) return;
        if (el.tagName === 'P' && el.closest('li, .card, .highlight-box')) return;
        const txt = cleanText(el.textContent);
        if (!txt || seen.has(txt)) return;
        seen.add(txt);
        const tag = el.tagName.toLowerCase();
        if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
          summaryRows.push([
            { text: txt, isHeader: false, bg: 'E2E8F0', fg: '0F172A', isBold: true },
            { text: '', isHeader: false, bg: 'E2E8F0', fg: '0F172A' },
          ]);
        } else {
          const colonIdx = txt.indexOf(':');
          if (colonIdx > 1 && colonIdx < 40) {
            summaryRows.push([
              { text: txt.slice(0, colonIdx).trim(), isHeader: false, bg: '', fg: '0F172A', isBold: true },
              { text: txt.slice(colonIdx + 1).trim(), isHeader: false, bg: '', fg: '1E293B' },
            ]);
          } else {
            summaryRows.push([
              { text: 'بند', isHeader: false, bg: '', fg: '475569' },
              { text: txt, isHeader: false, bg: '', fg: '1E293B' },
            ]);
          }
        }
      });
      if (summaryRows.length === 1) {
        summaryRows.push([
          { text: docTitle, isHeader: false, bg: '', fg: '0F172A' },
          { text: cleanText(doc.body?.textContent) || 'لا توجد بيانات', isHeader: false, bg: '', fg: '0F172A' },
        ]);
      }
      sheets.push({
        name: sanitizeSheetName('ملخص_البيانات', usedSheetNames, 1),
        rows: summaryRows,
        merges: [],
        maxCols: 2,
      });
    }

    // Build sharedStrings + custom styles (header color fill + zebra fill + bold)
    const sharedStrings = [];
    const sharedIndexMap = new Map();
    const getSharedStrIdx = (str) => {
      const key = String(str);
      if (sharedIndexMap.has(key)) return sharedIndexMap.get(key);
      const id = sharedStrings.length;
      sharedStrings.push(key);
      sharedIndexMap.set(key, id);
      return id;
    };

    const headerColor = normalizeHex(themeHints.thBg, '0F172A');
    const headerText = isLightHex(headerColor) ? '0F172A' : 'FFFFFF';

    // Styles:
    // 0: default body cell (wrapped, right-aligned, thin border)
    // 1: header cell (bold, colored headerBg fill, white/contrast text, centered, thin border)
    // 2: zebra even row (soft slate fill F8FAFC, wrapped, right-aligned, thin border)
    // 3: bold label cell (wrapped, bold, right-aligned, thin border)
    // 4: numeric body cell (centered, thin border)
    // 5: numeric zebra cell (centered, F8FAFC fill, thin border)
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><color rgb="FF0F172A"/><name val="Cairo"/></font>
    <font><b/><sz val="11"/><color rgb="FF${headerText}"/><name val="Cairo"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Cairo"/></font>
  </fonts>
  <fills count="5">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF${headerColor}"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>`;

    let totalRows = 0;
    const sheetXmlList = sheets.map((sh) => {
      const colWidths = new Array(sh.maxCols).fill(12);
      const rowXmls = sh.rows.map((row, rIdx) => {
        totalRows++;
        const isEvenData = rIdx > 0 && rIdx % 2 === 0;
        const cellsXml = row
          .map((cell, cIdx) => {
            const ref = `${colIndexToLetter(cIdx)}${rIdx + 1}`;
            const txt = String(cell.text || '');
            colWidths[cIdx] = Math.min(52, Math.max(colWidths[cIdx], txt.length + 5));

            if (!cell.isHeader && !cell.isBold) {
              const numVal = parseNumericValue(txt);
              if (numVal !== null) {
                const sIdx = isEvenData ? 5 : 4;
                return `<c r="${ref}" s="${sIdx}"><v>${numVal}</v></c>`;
              }
            }
            const sIdx = cell.isHeader ? 1 : cell.isBold ? 3 : isEvenData ? 2 : 0;
            const ssIdx = getSharedStrIdx(txt);
            return `<c r="${ref}" t="s" s="${sIdx}"><v>${ssIdx}</v></c>`;
          })
          .join('');
        const ht = rIdx === 0 ? '26' : '21';
        return `<row r="${rIdx + 1}" ht="${ht}" customHeight="1">${cellsXml}</row>`;
      });

      const colsXml = colWidths
        .map((w, idx) => `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`)
        .join('');

      const mergesXml = sh.merges.length
        ? `<mergeCells count="${sh.merges.length}">${sh.merges
            .map(
              (m) =>
                `<mergeCell ref="${colIndexToLetter(m.s.c)}${m.s.r + 1}:${colIndexToLetter(m.e.c)}${m.e.r + 1}"/>`
            )
            .join('')}</mergeCells>`
        : '';

      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="21"/>
  <cols>${colsXml}</cols>
  <sheetData>${rowXmls.join('')}</sheetData>
  ${mergesXml}
</worksheet>`;
    });

    const sstXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">
${sharedStrings.map((s) => `<si><t xml:space="preserve">${escXml(s)}</t></si>`).join('')}
</sst>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheets
      .map((sh, i) => `<sheet name="${escXml(sh.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
      .join('')}
  </sheets>
</workbook>`;

    const wbRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheets
    .map(
      (_sh, i) =>
        `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
    )
    .join('')}
  <Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId${sheets.length + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`;

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  ${sheets
    .map(
      (_sh, i) =>
        `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
    .join('')}
</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

    const entries = [
      { name: '[Content_Types].xml', data: contentTypesXml },
      { name: '_rels/.rels', data: rootRelsXml },
      { name: 'xl/workbook.xml', data: workbookXml },
      { name: 'xl/_rels/workbook.xml.rels', data: wbRelsXml },
      { name: 'xl/styles.xml', data: stylesXml },
      { name: 'xl/sharedStrings.xml', data: sstXml },
      ...sheetXmlList.map((xml, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: xml })),
    ];

    const zipBytes = buildZipUint8(entries);
    const blob = new Blob([zipBytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const filename = sanitizeFilename(opts.filename || docTitle, 'xlsx');
    const elapsedMs = Math.max(1, Math.round(performance.now() - t0));

    return {
      blob,
      filename,
      sheetsCount: sheets.length,
      rowsCount: totalRows,
      wordCount: cleanText(doc.body?.textContent).split(/\s+/).filter(Boolean).length,
      elapsedMs,
    };
  }

  // ================= 4. Local Fast & Accurate HTML -> Word (.docx) =================
  function decodeBase64DataUrl(dataUrl) {
    const m = String(dataUrl || '').match(/^data:image\/(png|jpeg|jpg|gif|webp);base64,(.+)$/i);
    if (!m) return null;
    try {
      const ext = m[1].toLowerCase() === 'jpg' ? 'jpeg' : m[1].toLowerCase();
      const binStr = atob(m[2]);
      const bytes = new Uint8Array(binStr.length);
      for (let i = 0; i < binStr.length; i++) bytes[i] = binStr.charCodeAt(i);
      return { ext, bytes };
    } catch {
      return null;
    }
  }

  function convertHtmlToWordBlob(html, options) {
    const t0 = performance.now();
    const opts = options || {};
    const doc = new DOMParser().parseFromString(String(html || ''), 'text/html');
    const themeHints = parseCssThemeHints(doc);
    doc.querySelectorAll('script, noscript, template').forEach((n) => n.remove());

    const font = String(opts.fontFamily || 'Cairo').trim() || 'Cairo';
    const fontSizePt = Math.max(8, Math.min(28, Number(opts.fontSizePt) || 12));
    const halfPts = Math.round(fontSizePt * 2);
    const marginInches = Math.max(0.3, Math.min(2.5, Number(opts.marginInches) || 1.0));
    const marginTwips = Math.round(marginInches * 1440);
    const rtl = opts.rtl !== false;

    const docTitle =
      cleanText(doc.querySelector('title')?.textContent) ||
      cleanText(doc.querySelector('h1')?.textContent) ||
      'مستند Word احترافي';

    const mediaFiles = [];
    const bodyXmlParts = [];
    const seenTexts = new Set();

    const makePPr = ({
      align = rtl ? 'right' : 'left',
      before = 0,
      after = 120,
      fillHex = '',
      borderHex = '',
      borderSide = 'right',
    } = {}) => {
      const jcVal = align === 'center' ? 'center' : align === 'left' ? 'left' : 'right';
      const bidiXml = rtl ? '<w:bidi/>' : '';
      const pBdr = borderHex
        ? `<w:pBdr><w:${borderSide} w:val="single" w:sz="24" w:space="8" w:color="${borderHex}"/></w:pBdr>`
        : '';
      const shd = fillHex ? `<w:shd w:val="clear" w:color="auto" w:fill="${fillHex}"/>` : '';
      return `<w:pPr>${bidiXml}${pBdr}${shd}<w:spacing w:before="${before}" w:after="${after}" w:line="276" w:lineRule="auto"/><w:jc w:val="${jcVal}"/></w:pPr>`;
    };

    const makeRun = (text, { bold = false, size = halfPts, color = '0F172A' } = {}) => {
      const rtlRun = rtl ? '<w:rtl/>' : '';
      const boldXml = bold ? '<w:b/><w:bCs/>' : '';
      const colXml = color ? `<w:color w:val="${color}"/>` : '';
      return `<w:r><w:rPr><w:rFonts w:ascii="${escXml(font)}" w:hAnsi="${escXml(font)}" w:cs="${escXml(font)}" w:eastAsia="${escXml(font)}"/>${boldXml}${colXml}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>${rtlRun}</w:rPr><w:t xml:space="preserve">${escXml(text)}</w:t></w:r>`;
    };

    const pushParagraph = (text, styleOpts) => {
      const clean = cleanText(text);
      if (!clean) return;
      bodyXmlParts.push(`<w:p>${makePPr(styleOpts)}${makeRun(clean, styleOpts)}</w:p>`);
    };

    const pushImage = (imgEl) => {
      const decoded = decodeBase64DataUrl(imgEl.getAttribute('src') || '');
      if (!decoded || decoded.bytes.length < 100) return;
      const imgIdx = mediaFiles.length + 1;
      const rId = `rIdImg${imgIdx}`;
      const filename = `image${imgIdx}.${decoded.ext}`;
      mediaFiles.push({ rId, filename, ext: decoded.ext, bytes: decoded.bytes });

      const attrW = parseInt(imgEl.getAttribute('width') || '520', 10) || 520;
      const clampedPx = Math.max(120, Math.min(560, attrW));
      const cx = clampedPx * 9525;
      const cy = Math.round(clampedPx * 0.56) * 9525;

      bodyXmlParts.push(`<w:p>${makePPr({ align: 'center', before: 80, after: 140 })}<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${imgIdx}" name="${escXml(filename)}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${imgIdx}" name="${escXml(filename)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`);
    };

    const pushTable = (tblEl) => {
      const grid = extractTableGrid(tblEl, themeHints);
      if (!grid.rows.length || grid.maxCols === 0) return;
      const colPct = Math.floor(5000 / Math.max(1, grid.maxCols));
      const tblBorders = `<w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/><w:left w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/><w:right w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/></w:tblBorders>`;
      const tblMar = `<w:tblCellMar><w:top w:w="90" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>`;
      const bidiVisual = rtl ? '<w:bidiVisual/>' : '';

      const rowsXml = grid.rows
        .map((row, rIdx) => {
          const isEven = rIdx > 0 && rIdx % 2 === 0;
          const tcs = row
            .map((cell) => {
              const fillHex = cell.isHeader
                ? normalizeHex(cell.bg || themeHints.thBg, '0F172A')
                : cell.bg
                  ? normalizeHex(cell.bg, '')
                  : isEven
                    ? 'F8FAFC'
                    : 'FFFFFF';
              const fgHex = cell.isHeader
                ? normalizeHex(cell.fg, isLightHex(fillHex) ? '0F172A' : 'FFFFFF')
                : normalizeHex(cell.fg, '0F172A');
              const shdXml = fillHex ? `<w:shd w:val="clear" w:color="auto" w:fill="${fillHex}"/>` : '';
              return `<w:tc><w:tcPr><w:tcW w:w="${colPct}" w:type="pct"/>${shdXml}<w:vAlign w:val="center"/></w:tcPr><w:p>${makePPr({ align: cell.isHeader ? 'center' : (rtl ? 'right' : 'left'), before: 20, after: 20 })}${makeRun(cell.text, { bold: cell.isHeader, size: Math.max(18, halfPts - 2), color: fgHex })}</w:p></w:tc>`;
            })
            .join('');
          return `<w:tr>${cellTrHeader(rIdx)}${tcs}</w:tr>`;
        })
        .join('');

      bodyXmlParts.push(`<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>${bidiVisual}${tblBorders}${tblMar}</w:tblPr>${rowsXml}</w:tbl>`);
      bodyXmlParts.push(`<w:p>${makePPr({ after: 100 })}</w:p>`);
    };

    function cellTrHeader(rIdx) {
      return rIdx === 0 ? '<w:trPr><w:tblHeader/></w:trPr>' : '';
    }

    // Track whether we already output a top heading/banner
    let emittedBanner = false;
    const elements = doc.querySelectorAll(
      '.header-banner, .slide.cover, h1, h2, h3, h4, .highlight-box, .card, .kpi, blockquote, ul, ol, table, img, p'
    );

    elements.forEach((el) => {
      if (el.closest('table') && el.tagName !== 'TABLE') return;
      if (el.closest('.header-banner, .slide.cover, .highlight-box, .card, .kpi, blockquote') &&
          !el.matches('.header-banner, .slide.cover, .highlight-box, .card, .kpi, blockquote, table, img')) {
        return;
      }
      if (el.tagName === 'P' && el.closest('li')) return;

      const tag = el.tagName.toLowerCase();

      if (el.classList.contains('header-banner') || el.classList.contains('slide')) {
        emittedBanner = true;
        const st = extractInlineStyleColors(el, themeHints.bannerBg, 'FFFFFF', themeHints.boxBorder);
        const fillHex = el.classList.contains('cover') || el.classList.contains('header-banner') ? st.bg : 'FFFFFF';
        const fgHex = isLightHex(fillHex) ? '0F172A' : 'FFFFFF';
        const hTxt = cleanText(el.querySelector('h1, h2')?.textContent);
        const pTxt = cleanText(el.querySelector('h3, p')?.textContent);
        if (hTxt && !seenTexts.has(hTxt)) {
          seenTexts.add(hTxt);
          pushParagraph(hTxt, { align: 'center', before: 140, after: pTxt ? 40 : 160, bold: true, size: halfPts + 10, color: fgHex, fillHex });
        }
        if (pTxt && pTxt !== hTxt && !seenTexts.has(pTxt)) {
          seenTexts.add(pTxt);
          pushParagraph(pTxt, { align: 'center', before: 0, after: 160, size: halfPts, color: fgHex, fillHex });
        }
        return;
      }

      if (el.classList.contains('highlight-box') || el.classList.contains('card') || el.classList.contains('kpi') || tag === 'blockquote') {
        const st = extractInlineStyleColors(el, themeHints.boxBg, '1E293B', themeHints.boxBorder);
        const cTitle = cleanText(el.querySelector('h2, h3, h4, strong')?.textContent);
        const fullTxt = cleanText(el.textContent);
        if (cTitle && fullTxt.startsWith(cTitle) && fullTxt.length > cTitle.length + 2) {
          const rest = fullTxt.slice(cTitle.length).replace(/^[:\s-]+/, '');
          pushParagraph(cTitle, { bold: true, size: halfPts + 2, color: st.border || '1E40AF', fillHex: st.bg, borderHex: st.border, before: 120, after: 40 });
          pushParagraph(rest, { size: halfPts, color: st.fg, fillHex: st.bg, borderHex: st.border, before: 0, after: 140 });
        } else if (fullTxt && !seenTexts.has(fullTxt)) {
          seenTexts.add(fullTxt);
          pushParagraph(fullTxt, { size: halfPts, color: st.fg, fillHex: st.bg, borderHex: st.border, before: 100, after: 140 });
        }
        return;
      }

      if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
        const txt = cleanText(el.textContent);
        if (!txt || seenTexts.has(txt)) return;
        seenTexts.add(txt);
        const st = extractInlineStyleColors(el, '', themeHints.headingColor, '');
        const szAdd = tag === 'h1' ? 10 : tag === 'h2' ? 6 : 3;
        pushParagraph(txt, {
          align: st.align || (tag === 'h1' ? 'center' : (rtl ? 'right' : 'left')),
          bold: true,
          size: halfPts + szAdd,
          color: st.fg || themeHints.headingColor,
          before: 180,
          after: 100,
        });
      } else if (tag === 'table') {
        pushTable(el);
      } else if (tag === 'img') {
        pushImage(el);
      } else if (tag === 'ul' || tag === 'ol') {
        const isOrdered = tag === 'ol';
        let liNum = 1;
        el.querySelectorAll(':scope > li').forEach((li) => {
          const txt = cleanText(li.textContent);
          if (!txt || seenTexts.has(txt)) return;
          seenTexts.add(txt);
          const prefix = isOrdered ? `${liNum++}. ` : '• ';
          pushParagraph(prefix + txt, { size: halfPts, color: '1E293B', before: 20, after: 80 });
        });
      } else if (tag === 'p') {
        const txt = cleanText(el.textContent);
        if (!txt || seenTexts.has(txt)) return;
        seenTexts.add(txt);
        const st = extractInlineStyleColors(el, '', '1E293B', '');
        pushParagraph(txt, { align: st.align || (rtl ? 'right' : 'left'), size: halfPts, color: st.fg || '1E293B', before: 40, after: 110 });
      }
    });

    if (!bodyXmlParts.length) {
      if (!emittedBanner && docTitle) {
        pushParagraph(docTitle, { align: 'center', bold: true, size: halfPts + 8, color: '1E3A8A', after: 180 });
      }
      const fallbackTxt = cleanText(doc.body?.textContent) || docTitle;
      pushParagraph(fallbackTxt, { size: halfPts, color: '0F172A', after: 120 });
    }

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyXmlParts.join('')}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="${marginTwips}" w:right="${marginTwips}" w:bottom="${marginTwips}" w:left="${marginTwips}" w:header="708" w:footer="708" w:gutter="0"/>
      ${rtl ? '<w:bidi/>' : ''}
    </w:sectPr>
  </w:body>
</w:document>`;

    const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${mediaFiles
    .map(
      (m) =>
        `<Relationship Id="${m.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.filename}"/>`
    )
    .join('')}
</Relationships>`;

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="gif" ContentType="image/gif"/>
  <Default Extension="webp" ContentType="image/webp"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

    const entries = [
      { name: '[Content_Types].xml', data: contentTypesXml },
      { name: '_rels/.rels', data: rootRelsXml },
      { name: 'word/document.xml', data: documentXml },
      { name: 'word/_rels/document.xml.rels', data: docRelsXml },
      ...mediaFiles.map((m) => ({ name: `word/media/${m.filename}`, data: m.bytes })),
    ];

    const zipBytes = buildZipUint8(entries);
    const blob = new Blob([zipBytes], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const filename = sanitizeFilename(opts.filename || docTitle, 'docx');
    const elapsedMs = Math.max(1, Math.round(performance.now() - t0));
    const tablesCount = doc.querySelectorAll('table').length;
    const pagesEst = Math.max(1, Math.ceil(bodyXmlParts.length / 18));

    return {
      blob,
      filename,
      pagesEst,
      blocksCount: bodyXmlParts.length,
      tablesCount,
      imagesCount: mediaFiles.length,
      wordCount: cleanText(doc.body?.textContent).split(/\s+/).filter(Boolean).length,
      elapsedMs,
    };
  }

  // ================= 5. Local Fast & Accurate HTML -> PowerPoint (.pptx) =================
  const PPTX_FA_SYMBOL_MAP = {
    'fa-laptop-code': '💻',
    'fa-globe': '🌐',
    'fa-network-wired': '🕸️',
    'fa-book': '📖',
    'fa-user-graduate': '🎓',
    'fa-check-circle': '✅',
    'fa-circle-check': '✅',
    'fa-layer-group': '🗂️',
    'fa-exchange-alt': '⇄',
    'fa-right-left': '⇄',
    'fa-server': '🖥️',
    'fa-cloud': '☁️',
    'fa-code': '</>',
    'fa-html5': '🌐',
    'fa-css3-alt': '🎨',
    'fa-js': '⚡',
    'fa-js-square': '⚡',
    'fa-shield-alt': '🛡️',
    'fa-shield-halved': '🛡️',
    'fa-lock': '🔒',
    'fa-bolt': '⚡',
    'fa-database': '🗄️',
    'fa-table': '📊',
    'fa-chart-bar': '📈',
    'fa-file-code': '📄',
    'fa-tags': '🏷️',
    'fa-link': '🔗',
    'fa-sitemap': '🗺️',
    'fa-desktop': '🖥️',
    'fa-mobile-alt': '📱',
    'fa-rocket': '🚀',
    'fa-cogs': '⚙️',
    'fa-gears': '⚙️',
    'fa-lightbulb': '💡',
    'fa-star': '⭐',
    'fa-award': '🏆',
    'fa-graduation-cap': '🎓',
    'fa-chalkboard-teacher': '👨‍🏫',
    'fa-list-check': '☑️',
    'fa-tasks': '☑️',
    'fa-palette': '🎨',
    'fa-terminal': '>_',
    'fa-cube': '🧊',
  };

  function faClassToSym(cls) {
    if (!cls) return '';
    const parts = String(cls).split(/\s+/);
    for (let i = 0; i < parts.length; i++) {
      if (PPTX_FA_SYMBOL_MAP[parts[i]]) return PPTX_FA_SYMBOL_MAP[parts[i]];
    }
    return '';
  }

  function inchToEmu(inches) {
    return Math.round(Number(inches || 0) * 914400);
  }

  function extractCssRuleProp(rawCss, ruleRe, propRe) {
    const m = rawCss.match(ruleRe);
    if (!m) return '';
    const pm = m[1].match(propRe);
    return pm ? pm[1].trim() : '';
  }

  function extractPptxHtmlNativeTheme(doc, docTitle) {
    let rawCss = '';
    doc.querySelectorAll('style').forEach((st) => {
      rawCss += '\n' + (st.textContent || '');
    });
    if (!rawCss.trim()) return null;

    let primary = 'A0522D';
    let secondary = '3E2723';
    const coverRule = rawCss.match(/\.slide\.cover\s*\{([^}]*)\}/i);
    if (coverRule) {
      const gradColors = coverRule[1].match(/#[0-9a-fA-F]{3,6}/g);
      if (gradColors && gradColors.length >= 2) {
        secondary = normalizeHex(gradColors[0], '3E2723');
        primary = normalizeHex(gradColors[1], 'A0522D');
      } else if (gradColors && gradColors.length === 1) {
        primary = normalizeHex(gradColors[0], 'A0522D');
      }
    } else {
      const bCol = extractCssRuleProp(rawCss, /\.slide\s*\{([^}]*)\}/i, /border-top[^;]*(#[0-9a-fA-F]{3,6})/i);
      if (bCol) primary = normalizeHex(bCol, 'A0522D');
    }

    const borderTopColor = normalizeHex(
      extractCssRuleProp(rawCss, /\.slide\s*\{([^}]*)\}/i, /border-top[^;]*(#[0-9a-fA-F]{3,6})/i) || primary,
      primary
    );
    const bg = normalizeHex(
      extractCssRuleProp(rawCss, /\.slide\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*(#[0-9a-fA-F]{3,6})/i) || 'FFFFFF',
      'FFFFFF'
    );
    const accent = normalizeHex(
      extractCssRuleProp(rawCss, /\.slide\.cover\s+i\.main-icon\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) ||
        extractCssRuleProp(rawCss, /\.student-info\s+span\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) ||
        'F1C40F',
      'F1C40F'
    );
    const coverSubtitleColor = normalizeHex(
      extractCssRuleProp(rawCss, /\.slide\.cover\s+h3\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || 'F5CBA7',
      'F5CBA7'
    );
    const iconBg = normalizeHex(
      extractCssRuleProp(rawCss, /\.slide-header\s+i\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*(#[0-9a-fA-F]{3,6})/i) || 'FDF3E8',
      'FDF3E8'
    );
    const iconColor = normalizeHex(
      extractCssRuleProp(rawCss, /\.slide-header\s+i\s*\{([^}]*)\}/i, /(?:^|;)\s*color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || primary,
      primary
    );
    const textDark = normalizeHex(
      extractCssRuleProp(rawCss, /\.slide-content\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || '34495E',
      '34495E'
    );
    const bulletIconColor = normalizeHex(
      extractCssRuleProp(rawCss, /\.slide-content\s+li\s+i\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || 'D35400',
      'D35400'
    );
    const footerColor = normalizeHex(
      extractCssRuleProp(rawCss, /\.slide-footer\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || '95A5A6',
      '95A5A6'
    );
    const fontMatch = rawCss.match(/font-family\s*:\s*['"]?([A-Za-z0-9\s_-]+)/i);
    const fontName = fontMatch ? fontMatch[1].trim() : 'Cairo';

    return {
      name: `التصميم الأصلي (${String(docTitle || '').slice(0, 32)})`,
      colors: {
        primary,
        secondary,
        accent,
        bg,
        card_bg: 'FFFFFF',
        text_dark: textDark,
        text_light: 'FFFFFF',
      },
      fontName,
      coverSubtitleColor,
      iconBg,
      iconColor,
      bulletIconColor,
      footerColor,
      borderTopColor,
    };
  }

  function resolvePptxBuiltinPalette(themeId) {
    const map = {
      blue: { name: 'أزرق احترافي', primary: '0F2942', secondary: '1D4E89', accent: 'F59E0B', bg: 'F8FAFC', card_bg: 'FFFFFF', text_dark: '0F172A', text_light: 'FFFFFF', layout: 'modern_card' },
      emerald: { name: 'زمردي أكاديمي', primary: '064E3B', secondary: '0F766E', accent: 'D97706', bg: 'F0FDF4', card_bg: 'FFFFFF', text_dark: '064E3B', text_light: 'FFFFFF', layout: 'modern_card' },
      purple: { name: 'بنفسجي ملكي', primary: '4C1D95', secondary: '6D28D9', accent: 'F59E0B', bg: 'FAF5FF', card_bg: 'FFFFFF', text_dark: '1E1B4B', text_light: 'FFFFFF', layout: 'royal_double' },
      crimson: { name: 'أحمر قيادي', primary: '7F1D1D', secondary: 'B91C1C', accent: 'F59E0B', bg: 'FEF2F2', card_bg: 'FFFFFF', text_dark: '450A0A', text_light: 'FFFFFF', layout: 'clean_stripe' },
      gold: { name: 'ذهبي فاخر', primary: '78350F', secondary: 'B45309', accent: 'FBBF24', bg: 'FFFBEB', card_bg: 'FFFFFF', text_dark: '451A03', text_light: 'FFFFFF', layout: 'royal_double' },
      dark: { name: 'داكن تقني', primary: '0F172A', secondary: '1E293B', accent: '38BDF8', bg: 'F8FAFC', card_bg: 'FFFFFF', text_dark: '0F172A', text_light: 'FFFFFF', layout: 'dark_pitch' },
    };
    return map[themeId] || map.blue;
  }

  function parseHtmlDomToPptxSlides(doc, titleOverride) {
    const rawTitle = cleanText(doc.querySelector('title')?.textContent);
    const docTitle =
      cleanText(titleOverride) ||
      cleanText(doc.querySelector('h1')?.textContent) ||
      rawTitle ||
      'عرض تقديمي احترافي';
    const htmlTheme = extractPptxHtmlNativeTheme(doc, docTitle);

    doc.querySelectorAll('script, style, noscript, template, iframe, svg').forEach((n) => n.remove());

    const isRaster = (src) => Boolean(src && /^data:image\/(png|jpeg|jpg|webp|gif)/i.test(src) && src.length > 140);
    const extractRows = (tblEl) => {
      const rows = [];
      tblEl.querySelectorAll('tr').forEach((tr) => {
        const r = [];
        tr.querySelectorAll('th, td').forEach((cell) => r.push(cleanText(cell.textContent)));
        if (r.length && r.some(Boolean)) rows.push(r);
      });
      return rows;
    };

    const slides = [];
    const pushTableSlides = (heading, rows) => {
      if (!rows.length) return;
      const header = rows[0];
      const body = rows.slice(1);
      const maxPer = 9;
      if (body.length <= maxPer) {
        slides.push({ title: heading, bullets: [], slide_type: 'table', table_data: rows });
        return;
      }
      for (let i = 0; i < body.length; i += maxPer) {
        const part = Math.floor(i / maxPer) + 1;
        slides.push({
          title: part === 1 ? heading : `${heading} (تابع ${part})`,
          bullets: [],
          slide_type: 'table',
          table_data: [header, ...body.slice(i, i + maxPer)],
        });
      }
    };

    const pushBulletSlides = (heading, bullets, imageData, extra, exactChunk) => {
      const cleanBullets = bullets.map(cleanText).filter(Boolean);
      if (!cleanBullets.length && !imageData && !(extra && extra.diagram)) return;
      const chunkSize = exactChunk ? 14 : 6;
      if (cleanBullets.length <= chunkSize) {
        slides.push(
          Object.assign({}, extra || {}, {
            title: heading,
            bullets: cleanBullets.length ? cleanBullets : [heading],
            slide_type: (extra && extra.slide_type) || 'content',
            image_data: imageData,
          })
        );
        return;
      }
      for (let i = 0; i < cleanBullets.length; i += chunkSize) {
        const part = Math.floor(i / chunkSize) + 1;
        slides.push(
          Object.assign({}, part === 1 ? (extra || {}) : {}, {
            title: part === 1 ? heading : `${heading} (${part})`,
            bullets: cleanBullets.slice(i, i + chunkSize),
            slide_type: (extra && extra.slide_type) || 'content',
            image_data: part === 1 ? imageData : undefined,
          })
        );
      }
    };

    // 1) Fast path: explicit .slide / section containers (preserves exact slide count!)
    const slideSelector = '.slide, .ppt-slide, [data-slide], .canva-a4-sheet, main > section, body > section, article.slide';
    const slideContainers = Array.from(doc.querySelectorAll(slideSelector)).filter((el) => {
      if (el.parentElement && el.parentElement.closest('.slide, .ppt-slide, [data-slide], .canva-a4-sheet')) return false;
      return cleanText(el.textContent).length > 8 || Boolean(el.querySelector('table, img'));
    });

    if (slideContainers.length >= 2) {
      slideContainers.forEach((el, idx) => {
        const isCover = idx === 0 || el.classList.contains('cover');
        const heading =
          cleanText(el.querySelector('.slide-header h2, h1, h2, .slide-title, .title')?.textContent) ||
          (idx === 0 ? docTitle : `شريحة ${idx + 1}`);
        const headerIconSym = faClassToSym(el.querySelector('.slide-header i, i.main-icon')?.getAttribute('class')) || undefined;
        const footerSpans = Array.from(el.querySelectorAll('.slide-footer span'))
          .map((s) => cleanText(s.textContent))
          .filter(Boolean);
        const footerLeft = footerSpans[0] || undefined;
        const footerNumber = footerSpans[1] || undefined;

        let slideImg;
        for (const imgEl of el.querySelectorAll('img')) {
          const src = imgEl.getAttribute('src');
          if (isRaster(src)) {
            slideImg = src;
            break;
          }
        }

        let diagram;
        const dnsDiag = el.querySelector('.dns-diagram');
        const urlDiag = el.querySelector('.url-diagram');
        const htmlDiag = el.querySelector('.html-diagram');
        if (dnsDiag) {
          const nodes = Array.from(dnsDiag.querySelectorAll('.dns-node')).map((nd) => {
            const box = nd.querySelector('.dns-icon');
            const st = (box && box.getAttribute('style')) || '';
            const cm = st.match(/(?:^|;)\s*color\s*:\s*(#[0-9a-fA-F]{3,6})/i);
            const bm = st.match(/background(?:-color)?\s*:\s*(#[0-9a-fA-F]{3,6})/i);
            return {
              label: cleanText(nd.querySelector('.dns-label')?.textContent),
              icon: faClassToSym(box?.querySelector('i')?.getAttribute('class')) || '🖥️',
              color: cm ? cm[1] : '#3498DB',
              bg: bm ? bm[1] : '#E8F4FC',
            };
          });
          if (nodes.length) diagram = { kind: 'dns', nodes };
        } else if (urlDiag) {
          const urlText = cleanText(urlDiag.querySelector('.url-text')?.textContent);
          const nodes = Array.from(urlDiag.querySelectorAll('.url-part .url-label')).map((lb) => ({
            label: cleanText(lb.textContent),
          }));
          if (urlText || nodes.length) diagram = { kind: 'url', urlText, nodes };
        } else if (htmlDiag) {
          const tagParts = Array.from(htmlDiag.querySelectorAll('.html-row span')).map((sp) => ({
            label: cleanText(sp.textContent),
          }));
          const headerTxt = cleanText(htmlDiag.firstElementChild?.textContent);
          const footerSpDiag = Array.from(htmlDiag.lastElementChild?.querySelectorAll('span') || [])
            .map((sp) => cleanText(sp.textContent))
            .filter(Boolean);
          diagram = {
            kind: 'html_element',
            headerText: headerTxt || 'HTML Element',
            nodes: tagParts,
            footerLeft: footerSpDiag[0] || 'Start Tag',
            footerRight: footerSpDiag[1] || 'End Tag',
          };
        }

        if (isCover) {
          const coverSub = cleanText(el.querySelector('h3')?.textContent);
          const coverMeta = Array.from(el.querySelectorAll('.student-info p, .cover-meta p'))
            .map((p) => cleanText(p.textContent))
            .filter(Boolean);
          const fallbackBullets = !coverMeta.length
            ? Array.from(el.querySelectorAll('p, li'))
                .map((p) => cleanText(p.textContent))
                .filter((t) => t && t !== heading && t !== coverSub)
                .slice(0, 4)
            : coverMeta;
          slides.push({
            title: heading,
            subtitle: coverSub || fallbackBullets[0] || '',
            bullets: fallbackBullets,
            cover_meta: coverMeta.length ? coverMeta : undefined,
            icon: headerIconSym,
            footer_left: footerLeft,
            footer_number: footerNumber,
            slide_type: 'title',
            image_data: slideImg,
          });
          return;
        }

        const items = [];
        const seenItem = new Set();
        el.querySelectorAll('li, .slide-content > p, .card, .kpi, blockquote').forEach((bEl) => {
          if (bEl.closest('table, .visual-box, .slide-footer, .slide-header')) return;
          if (bEl.tagName === 'P' && bEl.closest('li, .card, .kpi')) return;
          const liSym = bEl.tagName === 'LI' ? faClassToSym(bEl.querySelector('i')?.getAttribute('class')) : '';
          const txt = cleanText(bEl.textContent);
          if (txt && txt !== heading && !seenItem.has(txt)) {
            seenItem.add(txt);
            items.push(`${liSym ? liSym + ' ' : ''}${txt}`.slice(0, 220));
          }
        });

        const tblEls = Array.from(el.querySelectorAll('table'));
        if (items.length || slideImg || diagram || !tblEls.length) {
          const isExplicitSlide = el.matches('.slide, .ppt-slide, [data-slide]');
          pushBulletSlides(
            heading,
            items.length ? items : [heading],
            slideImg,
            {
              icon: headerIconSym,
              footer_left: footerLeft,
              footer_number: footerNumber,
              diagram,
              slide_type: 'content',
            },
            isExplicitSlide
          );
        }
        tblEls.forEach((tEl, ti) => {
          const rows = extractRows(tEl);
          pushTableSlides(tblEls.length > 1 ? `${heading} — جدول ${ti + 1}` : heading, rows);
        });
      });

      if (slides.length) {
        return {
          title: docTitle,
          slides,
          wordCount: cleanText(doc.body?.textContent).split(/\s+/).filter(Boolean).length,
          htmlTheme,
        };
      }
    }

    // 2) General HTML single-pass extraction
    const firstBannerP = cleanText(doc.querySelector('.header-banner p, header p')?.textContent);
    const firstP = cleanText(doc.querySelector('p')?.textContent);
    const coverSub =
      firstBannerP && firstBannerP !== docTitle ? firstBannerP : firstP || 'عرض تقديمي مستخرج من كود HTML';

    let firstRasterImg;
    for (const imgEl of doc.querySelectorAll('img')) {
      const src = imgEl.getAttribute('src');
      if (isRaster(src)) {
        firstRasterImg = src;
        break;
      }
    }

    slides.push({
      title: docTitle,
      subtitle: coverSub.slice(0, 180),
      bullets: coverSub ? [coverSub.slice(0, 160)] : [],
      slide_type: 'title',
      image_data: firstRasterImg,
    });

    let currentHeading = docTitle;
    let currentBullets = [];
    let currentImg;
    const seenBlocks = new Set();
    const skipSet = new Set();
    doc.querySelectorAll('.header-banner h1, .header-banner h2, .header-banner h3, .header-banner p, header h1, header h2, header h3, header p').forEach((n) =>
      skipSet.add(n)
    );

    const flush = () => {
      if (currentBullets.length || currentImg) {
        pushBulletSlides(currentHeading, currentBullets, currentImg, { slide_type: 'content' }, false);
        currentBullets = [];
        currentImg = undefined;
      }
    };

    doc
      .querySelectorAll('h1, h2, h3, h4, p, ul, ol, table, .card, .highlight-box, .kpi, .stat-card, blockquote, img')
      .forEach((el) => {
        if (skipSet.has(el)) return;
        if (el.closest('table') && el.tagName !== 'TABLE') return;
        if ((el.tagName === 'P' || el.tagName === 'H4') && el.closest('li, .card, .highlight-box, .kpi, .stat-card')) return;

        const tag = el.tagName.toLowerCase();
        if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
          const hTxt = cleanText(el.textContent);
          if (!hTxt) return;
          flush();
          currentHeading = hTxt.slice(0, 110);
        } else if (tag === 'img') {
          const src = el.getAttribute('src');
          if (isRaster(src) && src !== firstRasterImg && !currentImg) {
            currentImg = src;
          }
        } else if (tag === 'table') {
          flush();
          let tblHeading = cleanText(el.querySelector('caption')?.textContent);
          if (!tblHeading && el.previousElementSibling && /^(H[1-4])$/i.test(el.previousElementSibling.tagName)) {
            tblHeading = cleanText(el.previousElementSibling.textContent);
          }
          tblHeading = tblHeading || (currentHeading !== docTitle ? currentHeading : 'جدول البيانات');
          pushTableSlides(tblHeading, extractRows(el));
        } else if (tag === 'ul' || tag === 'ol') {
          el.querySelectorAll('li').forEach((li) => {
            const txt = cleanText(li.textContent);
            if (txt && !seenBlocks.has(txt)) {
              seenBlocks.add(txt);
              currentBullets.push(txt.slice(0, 200));
            }
          });
        } else {
          const cTitle = cleanText(el.querySelector('h2, h3, h4, strong')?.textContent);
          const fullTxt = cleanText(el.textContent);
          if (!fullTxt || fullTxt === docTitle || fullTxt === coverSub) return;
          const line =
            cTitle && fullTxt.startsWith(cTitle) && fullTxt.length > cTitle.length + 2
              ? `${cTitle}: ${fullTxt.slice(cTitle.length).replace(/^[:\s-]+/, '')}`
              : fullTxt;
          if (line && !seenBlocks.has(line)) {
            seenBlocks.add(line);
            currentBullets.push(line.slice(0, 220));
          }
        }
      });

    flush();

    const bodyText = cleanText(doc.body?.textContent);
    if (slides.length === 1 && bodyText) {
      const chunks = bodyText
        .split(/[.!؟\n]+/)
        .map(cleanText)
        .filter((x) => x.length > 4 && x !== docTitle);
      if (chunks.length) pushBulletSlides('محتوى العرض التقديمي', chunks.slice(0, 12), undefined, { slide_type: 'content' }, false);
    }

    return {
      title: docTitle,
      slides,
      wordCount: bodyText ? bodyText.split(/\s+/).filter(Boolean).length : 0,
      htmlTheme,
    };
  }

  function convertHtmlToPptxBlob(html, options) {
    const t0 = performance.now();
    const opts = options || {};
    const doc = new DOMParser().parseFromString(String(html || ''), 'text/html');
    const parsed = parseHtmlDomToPptxSlides(doc, opts.title || '');
    const slides = parsed.slides.length
      ? parsed.slides
      : [{ title: opts.title || parsed.title || 'عرض تقديمي', bullets: ['محتوى العرض'], slide_type: 'title' }];

    const canvaTpl = opts.canvaTemplate || null;
    const preserveHtmlTheme = Boolean(opts.preserveHtmlTheme || opts.themeColor === 'html_native');
    const useNativeHtml = Boolean(parsed.htmlTheme && (preserveHtmlTheme || !canvaTpl));

    const basePalette = canvaTpl && canvaTpl.colors
      ? {
          name: canvaTpl.name || 'قالب كانفا',
          primary: normalizeHex(canvaTpl.colors.primary, '0F2942'),
          secondary: normalizeHex(canvaTpl.colors.secondary, '1D4E89'),
          accent: normalizeHex(canvaTpl.colors.accent, 'F59E0B'),
          bg: normalizeHex(canvaTpl.colors.bg, 'F8FAFC'),
          card_bg: normalizeHex(canvaTpl.colors.card_bg, 'FFFFFF'),
          text_dark: normalizeHex(canvaTpl.colors.text_dark, '0F172A'),
          text_light: normalizeHex(canvaTpl.colors.text_light, 'FFFFFF'),
          layout: canvaTpl.layout || 'modern_card',
          fontName: canvaTpl.font_name || 'Cairo',
        }
      : resolvePptxBuiltinPalette(opts.themeColor || 'blue');

    const c = useNativeHtml && parsed.htmlTheme ? parsed.htmlTheme.colors : basePalette;
    const themeName = useNativeHtml && parsed.htmlTheme ? parsed.htmlTheme.name : basePalette.name;
    const layout = useNativeHtml ? 'html_native' : (canvaTpl?.layout || basePalette.layout || 'modern_card');
    const fontFace =
      opts.fontName && opts.fontName !== 'auto'
        ? opts.fontName
        : (useNativeHtml && parsed.htmlTheme?.fontName) || basePalette.fontName || 'Cairo';
    const bodySizePt = Math.max(12, Math.min(34, Number(opts.bodyFontSize) || 18));

    const cover = opts.coverData || {};
    const hasCustomCover = Boolean(cover.organization || cover.org || cover.presenter || cover.subtitle || cover.date || cover.logo);
    const images = (Array.isArray(opts.templateImages) ? opts.templateImages : []).filter((u) =>
      /^data:image\/(png|jpeg|jpg|webp|gif)/i.test(String(u || ''))
    );
    const coverLogoImg = cover.logo_image && /^data:image\/(png|jpeg|jpg|webp|gif)/i.test(cover.logo_image) ? cover.logo_image : '';

    const mediaFiles = [];
    const seenExtensions = new Set();

    const makeSlideBuilder = () => {
      let nextShapeId = 2;
      const shapesXml = [];
      const rels = [
        '<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>',
      ];
      let nextRelIdx = 1;

      const addRect = (x, y, w, h, fillHex, lineHex, linePt, roundRadius, transparencyPct) => {
        const id = nextShapeId++;
        const prst = roundRadius ? 'roundRect' : 'rect';
        const alphaXml = transparencyPct ? `<a:alpha val="${Math.round((100 - transparencyPct) * 1000)}"/>` : '';
        const fillXml = fillHex === 'none'
          ? '<a:noFill/>'
          : `<a:solidFill><a:srgbClr val="${fillHex}">${alphaXml}</a:srgbClr></a:solidFill>`;
        const lnXml = lineHex
          ? `<a:ln w="${Math.round((linePt || 1) * 12700)}"><a:solidFill><a:srgbClr val="${lineHex}"/></a:solidFill></a:ln>`
          : '<a:ln><a:noFill/></a:ln>';
        const avXml = roundRadius ? '<a:avLst><a:gd name="adj" fmla="val 12000"/></a:avLst>' : '<a:avLst/>';
        shapesXml.push(
          `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
            `<p:spPr><a:xfrm><a:off x="${inchToEmu(x)}" y="${inchToEmu(y)}"/><a:ext cx="${inchToEmu(w)}" cy="${inchToEmu(h)}"/></a:xfrm>` +
            `<a:prstGeom prst="${prst}">${avXml}</a:prstGeom>${fillXml}${lnXml}</p:spPr>` +
            `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ar-SA"/></a:p></p:txBody></p:sp>`
        );
      };

      const addEllipse = (x, y, w, h, fillHex, lineHex, linePt) => {
        const id = nextShapeId++;
        const lnXml = lineHex
          ? `<a:ln w="${Math.round((linePt || 1) * 12700)}"><a:solidFill><a:srgbClr val="${lineHex}"/></a:solidFill></a:ln>`
          : '<a:ln><a:noFill/></a:ln>';
        shapesXml.push(
          `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Ellipse${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
            `<p:spPr><a:xfrm><a:off x="${inchToEmu(x)}" y="${inchToEmu(y)}"/><a:ext cx="${inchToEmu(w)}" cy="${inchToEmu(h)}"/></a:xfrm>` +
            `<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>${lnXml}</p:spPr>` +
            `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ar-SA"/></a:p></p:txBody></p:sp>`
        );
      };

      const addLine = (x, y, w, lineHex, linePt, dashed) => {
        const id = nextShapeId++;
        const dashXml = dashed ? '<a:prstDash val="dash"/>' : '';
        shapesXml.push(
          `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Line${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
            `<p:spPr><a:xfrm><a:off x="${inchToEmu(x)}" y="${inchToEmu(y)}"/><a:ext cx="${inchToEmu(w)}" cy="0"/></a:xfrm>` +
            `<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${Math.round((linePt || 1) * 12700)}"><a:solidFill><a:srgbClr val="${lineHex}"/></a:solidFill>${dashXml}</a:ln></p:spPr></p:sp>`
        );
      };

      const addTextBox = (paragraphs, box) => {
        const id = nextShapeId++;
        const algnMap = { right: 'r', center: 'ctr', left: 'l' };
        const anchorMap = { top: 't', middle: 'ctr', bottom: 'b' };
        const rtlCol = box.rtl === false ? '0' : '1';
        const rtlP = box.rtl === false ? '0' : '1';
        const algn = algnMap[box.align || 'right'] || 'r';
        const anchor = anchorMap[box.valign || 'top'] || 't';

        const pXml = paragraphs
          .map((para) => {
            const runs = Array.isArray(para.runs) ? para.runs : [para];
            const spcAfter = para.spaceAfter ? `<a:spcAft><a:spcPts val="${Math.round(para.spaceAfter * 100)}"/></a:spcAft>` : '';
            const runsXml = runs
              .map((run) => {
                const sz = Math.round((run.fontSize || 16) * 100);
                const b = run.bold ? ' b="1"' : '';
                const col = run.color || c.text_dark;
                const ff = escXml(run.fontFace || fontFace);
                return `<a:r><a:rPr lang="ar-SA" sz="${sz}"${b}><a:solidFill><a:srgbClr val="${col}"/></a:solidFill><a:latin typeface="${ff}"/><a:cs typeface="${ff}"/></a:rPr><a:t>${escXml(run.text || '')}</a:t></a:r>`;
              })
              .join('');
            return `<a:p><a:pPr algn="${algn}" rtl="${rtlP}">${spcAfter}</a:pPr>${runsXml}</a:p>`;
          })
          .join('');

        shapesXml.push(
          `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Text${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
            `<p:spPr><a:xfrm><a:off x="${inchToEmu(box.x)}" y="${inchToEmu(box.y)}"/><a:ext cx="${inchToEmu(box.w)}" cy="${inchToEmu(box.h)}"/></a:xfrm>` +
            `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
            `<p:txBody><a:bodyPr wrap="square" rtlCol="${rtlCol}" anchor="${anchor}" lIns="36000" tIns="18000" rIns="36000" bIns="18000"/><a:lstStyle/>${pXml}</p:txBody></p:sp>`
        );
      };

      const addTable = (rowsData, x, y, w, h) => {
        const id = nextShapeId++;
        const rows = rowsData.slice(0, 12);
        const colCount = Math.max(1, Math.min(7, rows[0]?.length || 1));
        const colW = Math.round(inchToEmu(w) / colCount);
        const rowH = Math.round(inchToEmu(h) / Math.max(1, rows.length));
        const tblFontSize = rows.length > 8 ? Math.max(10, bodySizePt - 8) : Math.max(11, bodySizePt - 6);

        const gridCols = new Array(colCount).fill(`<a:gridCol w="${colW}"/>`).join('');
        const trsXml = rows
          .map((row, rIdx) => {
            const cellsXml = [];
            for (let ci = 0; ci < colCount; ci++) {
              const cellTxt = String(row[ci] || '');
              const fillHex = rIdx === 0 ? c.primary : rIdx % 2 === 0 ? c.bg : c.card_bg;
              const txtCol = rIdx === 0 ? c.text_light : c.text_dark;
              const boldAttr = rIdx === 0 ? ' b="1"' : '';
              const borderLine = `<a:ln w="12700"><a:solidFill><a:srgbClr val="${c.accent}"/></a:solidFill></a:ln>`;
              const lnL = borderLine.replace('<a:ln ', '<a:lnL ').replace('</a:ln>', '</a:lnL>');
              const lnR = borderLine.replace('<a:ln ', '<a:lnR ').replace('</a:ln>', '</a:lnR>');
              const lnT = borderLine.replace('<a:ln ', '<a:lnT ').replace('</a:ln>', '</a:lnT>');
              const lnB = borderLine.replace('<a:ln ', '<a:lnB ').replace('</a:ln>', '</a:lnB>');
              cellsXml.push(
                `<a:tc><a:txBody><a:bodyPr wrap="square" rtlCol="1" anchor="ctr"/><a:lstStyle/>` +
                  `<a:p><a:pPr algn="r" rtl="1"/><a:r><a:rPr lang="ar-SA" sz="${Math.round(tblFontSize * 100)}"${boldAttr}><a:solidFill><a:srgbClr val="${txtCol}"/></a:solidFill><a:latin typeface="${escXml(fontFace)}"/><a:cs typeface="${escXml(fontFace)}"/></a:rPr><a:t>${escXml(cellTxt)}</a:t></a:r></a:p></a:txBody>` +
                  `<a:tcPr anchor="ctr">${lnL}${lnR}${lnT}${lnB}<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill></a:tcPr></a:tc>`
              );
            }
            return `<a:tr h="${rowH}">${cellsXml.join('')}</a:tr>`;
          })
          .join('');

        shapesXml.push(
          `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
            `<p:xfrm><a:off x="${inchToEmu(x)}" y="${inchToEmu(y)}"/><a:ext cx="${inchToEmu(w)}" cy="${inchToEmu(h)}"/></p:xfrm>` +
            `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
            `<a:tbl><a:tblPr firstRow="1" bandRow="1" rtl="1"/><a:tblGrid>${gridCols}</a:tblGrid>${trsXml}</a:tbl>` +
            `</a:graphicData></a:graphic></p:graphicFrame>`
        );
      };

      const addImage = (dataUrl, x, y, w, h) => {
        const decoded = decodeBase64DataUrl(dataUrl);
        if (!decoded) return;
        const imgIdx = mediaFiles.length + 1;
        const fname = `image${imgIdx}.${decoded.ext}`;
        seenExtensions.add(decoded.ext);
        mediaFiles.push({ filename: fname, bytes: decoded.bytes });
        const rId = `rIdImg${nextRelIdx++}`;
        rels.push(
          `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${fname}"/>`
        );
        const id = nextShapeId++;
        shapesXml.push(
          `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${fname}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
            `<p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
            `<p:spPr><a:xfrm><a:off x="${inchToEmu(x)}" y="${inchToEmu(y)}"/><a:ext cx="${inchToEmu(w)}" cy="${inchToEmu(h)}"/></a:xfrm>` +
            `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
        );
      };

      const buildXml = (bgHex) =>
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
        `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
        `<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>` +
        `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
        `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
        `${shapesXml.join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

      const buildRelsXml = () =>
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`;

      return { addRect, addEllipse, addLine, addTextBox, addTable, addImage, buildXml, buildRelsXml };
    };

    const isHtmlNative = layout === 'html_native';
    const isLuxuryFrame = layout === 'royal_double' || layout === 'botanical_frame';
    const isRibbon = layout === 'modern_ribbon' || layout === 'gradient_arch';
    const isStripe = layout === 'clean_stripe' || layout === 'split_accent' || layout === 'geometric_split';
    const isPastelOrCard = layout === 'modern_card' || layout === 'dark_pitch' || layout === 'pastel_card';

    const builtSlides = [];

    // Slide 1: Cover Slide
    {
      const first = slides[0];
      const sb = makeSlideBuilder();
      const coverBg = isHtmlNative ? c.secondary : c.primary;

      if (isHtmlNative) {
        sb.addRect(0, 2.35, 10, 3.275, c.primary, null, 0, false, 35);
        sb.addRect(0, 4.1, 10, 1.525, c.primary, null, 0, false, 15);
      } else if (isLuxuryFrame) {
        sb.addRect(0.25, 0.22, 9.5, 5.18, c.secondary, c.accent, 2.5, false, 0);
        sb.addRect(0.37, 0.34, 9.26, 4.94, 'none', c.accent, 0.75, false, 0);
      } else if (isStripe) {
        sb.addRect(9.45, 0, 0.55, 5.625, c.accent, null, 0, false, 0);
        sb.addRect(0, 0, 9.45, 0.9, c.secondary, null, 0, false, 0);
      } else if (isRibbon) {
        sb.addRect(0, 0, 10, 0.22, c.accent, null, 0, false, 0);
        sb.addRect(0, 5.15, 10, 0.475, c.secondary, null, 0, false, 0);
      } else {
        sb.addRect(0, 5.15, 10, 0.475, c.accent, null, 0, false, 0);
      }

      const coverImg = coverLogoImg || images[0] || first.image_data;
      if (coverImg) {
        sb.addImage(coverImg, 0.48, 0.48, 1.45, 1.45);
      } else if (first.icon) {
        sb.addTextBox([{ text: first.icon, fontSize: 40, color: c.accent }], {
          x: 4.3, y: 0.34, w: 1.4, h: 0.85, align: 'center', valign: 'middle', rtl: false,
        });
      }

      const orgText = cover.organization || cover.org || '';
      if (orgText || cover.logo) {
        sb.addTextBox(
          [{ text: `${cover.logo ? cover.logo + ' ' : ''}${orgText}`.trim(), fontSize: 15, bold: true, color: c.accent }],
          { x: 0.6, y: 0.32, w: 8.65, h: 0.48, align: 'right', valign: 'middle', rtl: true }
        );
      }

      const hasCoverMeta = Array.isArray(first.cover_meta) && first.cover_meta.length > 0;
      const titleY = first.icon && !hasCustomCover ? 1.18 : 1.42;
      sb.addTextBox(
        [{ text: cover.title || first.title || parsed.title || 'عرض تقديمي احترافي', fontSize: 29, bold: true, color: c.text_light }],
        { x: 0.75, y: titleY, w: 8.5, h: 1.05, align: 'center', valign: 'middle', rtl: true }
      );
      sb.addRect(3.1, first.icon && !hasCustomCover ? 2.28 : 2.6, 3.8, 0.05, c.accent, null, 0, false, 0);

      const subText =
        cover.subtitle ||
        first.subtitle ||
        (hasCustomCover ? '' : (first.bullets || []).slice(0, 2).join(' • ')) ||
        '';
      if (subText) {
        const subCol = isHtmlNative && parsed.htmlTheme?.coverSubtitleColor ? parsed.htmlTheme.coverSubtitleColor : c.text_light;
        sb.addTextBox([{ text: subText, fontSize: 18, color: subCol }], {
          x: 0.9, y: first.icon && !hasCustomCover ? 2.4 : 2.75, w: 8.2, h: 0.65, align: 'center', valign: 'middle', rtl: true,
        });
      }

      if (hasCoverMeta) {
        const metaLines = first.cover_meta.slice(0, 4);
        const metaBoxY = 3.22;
        const metaBoxH = Math.min(1.85, Math.max(1.2, metaLines.length * 0.44 + 0.35));
        sb.addRect(1.85, metaBoxY, 6.3, metaBoxH, 'FFFFFF', 'FFFFFF', 1, true, 88);
        const metaParas = metaLines.map((line) => {
          const ci = line.indexOf(':');
          if (ci > 0 && ci < 30) {
            return {
              runs: [
                { text: `${line.slice(0, ci + 1)} `, fontSize: 14, color: c.text_light },
                { text: line.slice(ci + 1).trim(), fontSize: 14.5, bold: true, color: c.accent },
              ],
            };
          }
          return { runs: [{ text: line, fontSize: 14, bold: true, color: c.accent }] };
        });
        sb.addTextBox(metaParas, { x: 2.05, y: metaBoxY + 0.14, w: 5.9, h: metaBoxH - 0.25, align: 'center', valign: 'middle', rtl: true });
      }

      if (cover.presenter || cover.date) {
        sb.addTextBox(
          [{ text: [cover.presenter, cover.date].filter(Boolean).join('  |  '), fontSize: 12.5, color: c.accent }],
          { x: 0.8, y: hasCoverMeta ? 5.12 : 4.38, w: 8.4, h: 0.38, align: 'center', valign: 'middle', rtl: true }
        );
      }

      builtSlides.push({ xml: sb.buildXml(coverBg), relsXml: sb.buildRelsXml() });
    }

    // Subsequent Slides
    slides.slice(1).forEach((s, idx) => {
      const sb = makeSlideBuilder();
      if (isHtmlNative) {
        const topBarCol = parsed.htmlTheme?.borderTopColor || c.primary;
        sb.addRect(0, 0, 10, 0.11, topBarCol, null, 0, false, 0);
        const iconBg = parsed.htmlTheme?.iconBg || 'FDF3E8';
        const iconCol = parsed.htmlTheme?.iconColor || c.primary;
        if (s.icon) {
          sb.addEllipse(8.85, 0.24, 0.68, 0.68, iconBg, null, 0);
          sb.addTextBox([{ text: s.icon, fontSize: 20, color: iconCol }], {
            x: 8.85, y: 0.24, w: 0.68, h: 0.68, align: 'center', valign: 'middle', rtl: false,
          });
        }
        sb.addTextBox(
          [{ text: s.title || `شريحة ${idx + 2}`, fontSize: 22, bold: true, color: c.secondary === '3E2723' ? '2C3E50' : c.text_dark }],
          { x: 0.45, y: 0.28, w: s.icon ? 8.22 : 9.1, h: 0.6, align: 'right', valign: 'middle', rtl: true }
        );
        sb.addLine(0.45, 1.03, 9.1, 'BDC3C7', 1.2, true);
      } else {
        if (isLuxuryFrame) {
          sb.addRect(0.16, 0.14, 9.68, 5.34, 'none', c.primary, 1.5, false, 0);
        } else if (isStripe) {
          sb.addRect(9.82, 0.95, 0.18, 4.675, c.accent, null, 0, false, 0);
        }
        const headerBg = isPastelOrCard ? c.secondary : c.primary;
        sb.addRect(0, 0, 10, 0.92, headerBg, null, 0, false, 0);
        sb.addRect(0, 0.92, 10, 0.06, c.accent, null, 0, false, 0);
        if (s.icon) {
          sb.addEllipse(8.92, 0.16, 0.6, 0.6, c.card_bg, c.accent, 1);
          sb.addTextBox([{ text: s.icon, fontSize: 17, color: c.primary }], {
            x: 8.92, y: 0.16, w: 0.6, h: 0.6, align: 'center', valign: 'middle', rtl: false,
          });
        }
        sb.addTextBox([{ text: s.title || `شريحة ${idx + 2}`, fontSize: 21, bold: true, color: c.text_light }], {
          x: 0.45, y: 0.12, w: s.icon ? 8.32 : 8.95, h: 0.68, align: 'right', valign: 'middle', rtl: true,
        });
      }

      if (s.slide_type === 'table' && Array.isArray(s.table_data) && s.table_data.length > 0) {
        sb.addTable(s.table_data, 0.45, 1.2, 9.1, 3.85);
      } else {
        const slideImg =
          (s.image_data && /^data:image\/(png|jpeg|jpg|webp|gif)/i.test(s.image_data) ? s.image_data : undefined) ||
          (images.length > 1 ? images[(idx % (images.length - 1)) + 1] : undefined);
        const hasImg = Boolean(slideImg);
        const hasDiagram = Boolean(s.diagram);
        const contentW = hasImg ? 5.8 : isStripe ? 8.75 : 9.05;
        const contentX = hasImg ? 3.7 : 0.45;
        const contentY = 1.18;
        const bulletsH = hasDiagram ? 1.15 : 3.78;

        if (!isHtmlNative) {
          sb.addRect(contentX, contentY, contentW, hasDiagram ? 1.12 : 3.85, c.card_bg, isPastelOrCard || isLuxuryFrame || isRibbon ? c.accent : c.primary, 1.2, isPastelOrCard || isLuxuryFrame || isRibbon, 0);
        }

        const rawBullets = s.bullets && s.bullets.length ? s.bullets : ['محتوى الشريحة'];
        const effSize = hasDiagram
          ? Math.min(16, bodySizePt)
          : rawBullets.length >= 7
            ? Math.max(12, bodySizePt - 4)
            : rawBullets.length >= 5
              ? Math.max(14, bodySizePt - 2)
              : bodySizePt;
        const bulletIconCol = isHtmlNative && parsed.htmlTheme?.bulletIconColor ? parsed.htmlTheme.bulletIconColor : c.accent;

        const paras = rawBullets.map((b) => {
          const trimmed = b.trim();
          const iconMatch = trimmed.match(/^(\S{1,4})\s+(.+)$/);
          const hasSym = iconMatch && /[^\u0600-\u06FFa-zA-Z0-9\s]/.test(iconMatch[1]);
          const prefixSym = hasSym ? iconMatch[1] : '◆';
          const rest = hasSym ? iconMatch[2] : trimmed;
          const ci = rest.indexOf(':');
          const runs = [{ text: `${prefixSym} `, fontSize: effSize, bold: true, color: bulletIconCol }];
          if (ci > 1 && ci < 42) {
            runs.push({ text: `${rest.slice(0, ci + 1)} `, fontSize: effSize, bold: true, color: c.text_dark });
            runs.push({ text: rest.slice(ci + 1).trim(), fontSize: effSize, color: c.text_dark });
          } else {
            runs.push({ text: rest, fontSize: effSize, color: c.text_dark });
          }
          return { runs, spaceAfter: rawBullets.length >= 6 ? 6 : 10 };
        });

        sb.addTextBox(paras, {
          x: contentX + (isHtmlNative ? 0.12 : 0.25),
          y: contentY + (isHtmlNative ? 0.05 : 0.12),
          w: contentW - (isHtmlNative ? 0.24 : 0.5),
          h: bulletsH - 0.15,
          align: 'right',
          valign: 'top',
          rtl: true,
        });

        // Visual Diagrams (.dns-diagram, .url-diagram, .html-diagram)
        if (s.diagram) {
          const yTop = 2.42;
          const hAvail = 2.5;
          const boxBg = isHtmlNative ? 'F8F9FA' : c.card_bg;
          const boxBr = isHtmlNative ? 'E2E8F0' : c.accent;
          sb.addRect(0.5, yTop, 9.0, hAvail, boxBg, boxBr, 1, true, 0);

          if (s.diagram.kind === 'dns' && Array.isArray(s.diagram.nodes) && s.diagram.nodes.length) {
            const nodes = s.diagram.nodes.slice(0, 5);
            const nodeW = 1.55;
            const arrowW = 0.55;
            const totalW = nodes.length * nodeW + Math.max(0, nodes.length - 1) * arrowW;
            const startX = (10 - totalW) / 2;
            const nodeY = yTop + Math.max(0.25, (hAvail - 1.55) / 2);
            nodes.forEach((nd, ni) => {
              const nx = startX + ni * (nodeW + arrowW);
              const nBg = isHtmlNative && nd.bg ? normalizeHex(nd.bg, c.bg) : c.bg;
              const nCol = isHtmlNative && nd.color ? normalizeHex(nd.color, c.primary) : c.primary;
              sb.addRect(nx + 0.25, nodeY, 1.05, 0.95, nBg, nCol, 1.2, true, 0);
              sb.addTextBox([{ text: nd.icon || '🖥️', fontSize: 22, color: nCol }], {
                x: nx + 0.25, y: nodeY + 0.14, w: 1.05, h: 0.68, align: 'center', valign: 'middle', rtl: false,
              });
              sb.addTextBox([{ text: nd.label || '', fontSize: 11.5, bold: true, color: c.text_dark }], {
                x: nx - 0.08, y: nodeY + 1.02, w: nodeW + 0.16, h: 0.42, align: 'center', valign: 'top', rtl: false,
              });
              if (ni < nodes.length - 1) {
                sb.addTextBox(
                  [{ text: ni === nodes.length - 2 ? '→' : '⇄', fontSize: 20, bold: true, color: isHtmlNative ? 'E67E22' : c.accent }],
                  { x: nx + nodeW + 0.04, y: nodeY + 0.22, w: arrowW - 0.08, h: 0.5, align: 'center', valign: 'middle', rtl: false }
                );
              }
            });
          } else if (s.diagram.kind === 'url') {
            sb.addRect(1.15, yTop + 0.22, 7.7, 0.54, 'FFFFFF', c.primary, 1, true, 0);
            sb.addTextBox([{ text: s.diagram.urlText || '', fontSize: 14.5, bold: true, color: c.text_dark, fontFace: 'Courier New' }], {
              x: 1.25, y: yTop + 0.26, w: 7.5, h: 0.46, align: 'center', valign: 'middle', rtl: false,
            });
            const pts = (s.diagram.nodes || []).slice(0, 5);
            const pCount = pts.length || 4;
            const pillW = 1.65;
            const gap = 0.22;
            const startX = (10 - (pCount * pillW + (pCount - 1) * gap)) / 2;
            pts.forEach((pt, pi) => {
              const px = startX + pi * (pillW + gap);
              sb.addRect(px + pillW / 2 - 0.02, yTop + 0.82, 0.04, 0.34, c.primary, null, 0, false, 0);
              sb.addRect(px, yTop + 1.2, pillW, 0.46, c.primary, null, 0, true, 0);
              sb.addTextBox([{ text: pt.label || '', fontSize: 11.5, bold: true, color: 'FFFFFF' }], {
                x: px + 0.05, y: yTop + 1.24, w: pillW - 0.1, h: 0.38, align: 'center', valign: 'middle', rtl: false,
              });
            });
          } else if (s.diagram.kind === 'html_element') {
            sb.addRect(1.05, yTop + 0.18, 7.9, Math.max(1.5, hAvail - 0.36), 'FFFFFF', 'CBD5E1', 1, true, 0);
            sb.addTextBox([{ text: s.diagram.headerText || 'HTML Element', fontSize: 13, bold: true, color: '555555' }], {
              x: 1.2, y: yTop + 0.26, w: 7.6, h: 0.35, align: 'center', valign: 'middle', rtl: false,
            });
            const tags = s.diagram.nodes || [];
            const pillFill = isHtmlNative ? 'FFE0B2' : c.bg;
            const pillTxt = isHtmlNative ? 'E65100' : c.primary;
            const rowY = yTop + 0.72;
            sb.addRect(1.45, rowY, 2.15, 0.46, pillFill, pillTxt, 0.8, true, 0);
            sb.addTextBox([{ text: (tags[0] && tags[0].label) || '<p>', fontSize: 12.5, bold: true, color: pillTxt, fontFace: 'Courier New' }], {
              x: 1.48, y: rowY + 0.04, w: 2.09, h: 0.38, align: 'center', valign: 'middle', rtl: false,
            });
            sb.addTextBox([{ text: (tags[1] && tags[1].label) || 'Content', fontSize: 13.5, color: '333333', fontFace: 'Courier New' }], {
              x: 3.7, y: rowY + 0.04, w: 2.95, h: 0.38, align: 'center', valign: 'middle', rtl: false,
            });
            sb.addRect(6.75, rowY, 1.75, 0.46, pillFill, pillTxt, 0.8, true, 0);
            sb.addTextBox([{ text: (tags[2] && tags[2].label) || '</p>', fontSize: 12.5, bold: true, color: pillTxt, fontFace: 'Courier New' }], {
              x: 6.78, y: rowY + 0.04, w: 1.69, h: 0.38, align: 'center', valign: 'middle', rtl: false,
            });
            sb.addTextBox([{ text: s.diagram.footerLeft || 'Start Tag', fontSize: 11.5, bold: true, color: isHtmlNative ? 'E74C3C' : c.accent }], {
              x: 1.45, y: rowY + 0.56, w: 2.15, h: 0.34, align: 'center', valign: 'middle', rtl: false,
            });
            sb.addTextBox([{ text: s.diagram.footerRight || 'End Tag', fontSize: 11.5, bold: true, color: isHtmlNative ? 'E74C3C' : c.accent }], {
              x: 6.75, y: rowY + 0.56, w: 1.75, h: 0.34, align: 'center', valign: 'middle', rtl: false,
            });
          }
        }

        if (slideImg && !hasDiagram) {
          sb.addRect(0.4, 1.25, 3.05, 3.8, c.card_bg, c.accent, 1.5, true, 0);
          sb.addImage(slideImg, 0.5, 1.35, 2.85, 3.6);
        }
      }

      // Slide Footer
      const footY = 5.18;
      const footColor = isHtmlNative ? parsed.htmlTheme?.footerColor || '95A5A6' : c.primary;
      sb.addLine(0.45, footY - 0.04, 9.1, isHtmlNative ? 'ECF0F1' : c.accent, 0.75, false);
      sb.addTextBox([{ text: s.footer_left || themeName, fontSize: 9.5, color: footColor }], {
        x: 4.5, y: footY, w: 5.05, h: 0.28, align: 'right', valign: 'middle', rtl: true,
      });
      sb.addTextBox([{ text: s.footer_number || String(idx + 2), fontSize: 10, bold: true, color: footColor }], {
        x: 0.45, y: footY, w: 0.8, h: 0.28, align: 'left', valign: 'middle', rtl: false,
      });

      builtSlides.push({ xml: sb.buildXml(c.bg), relsXml: sb.buildRelsXml() });
    });

    // Standard OOXML Presentation Skeleton
    const presXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
      `<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst>` +
      `<p:sldIdLst>${builtSlides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rIdS${i + 1}"/>`).join('')}</p:sldIdLst>` +
      `<p:sldSz cx="9144000" cy="5143500" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`;

    const presRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>` +
      `<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>` +
      `<Relationship Id="rIdTbl" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>` +
      builtSlides
        .map((_, i) => `<Relationship Id="rIdS${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`)
        .join('') +
      `</Relationships>`;

    const themeXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Studio Theme"><a:themeElements>` +
      `<a:clrScheme name="Studio"><a:dk1><a:srgbClr val="0F172A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>` +
      `<a:dk2><a:srgbClr val="${c.secondary}"/></a:dk2><a:lt2><a:srgbClr val="${c.bg}"/></a:lt2>` +
      `<a:accent1><a:srgbClr val="${c.primary}"/></a:accent1><a:accent2><a:srgbClr val="${c.accent}"/></a:accent2>` +
      `<a:accent3><a:srgbClr val="10B981"/></a:accent3><a:accent4><a:srgbClr val="3B82F6"/></a:accent4>` +
      `<a:accent5><a:srgbClr val="8B5CF6"/></a:accent5><a:accent6><a:srgbClr val="F97316"/></a:accent6>` +
      `<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>` +
      `<a:fontScheme name="Studio"><a:majorFont><a:latin typeface="${escXml(fontFace)}"/><a:ea typeface=""/><a:cs typeface="${escXml(fontFace)}"/></a:majorFont>` +
      `<a:minorFont><a:latin typeface="${escXml(fontFace)}"/><a:ea typeface=""/><a:cs typeface="${escXml(fontFace)}"/></a:minorFont></a:fontScheme>` +
      `<a:fmtScheme name="Studio"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>` +
      `<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>` +
      `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
      `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>` +
      `</a:themeElements></a:theme>`;

    const masterXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
      `<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>` +
      `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
      `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rIdLayout1"/></p:sldLayoutIdLst>` +
      `<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>`;

    const masterRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rIdLayout1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
      `<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>` +
      `</Relationships>`;

    const layoutXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">` +
      `<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>` +
      `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;

    const layoutRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>` +
      `</Relationships>`;

    const tableStylesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`;

    const imgDefaults = Array.from(seenExtensions)
      .map((ext) => `<Default Extension="${ext}" ContentType="image/${ext}"/>`)
      .join('');

    const contentTypesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>${imgDefaults}` +
      `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>` +
      `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>` +
      `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>` +
      `<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>` +
      `<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>` +
      builtSlides
        .map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`)
        .join('') +
      `</Types>`;

    const rootRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>` +
      `</Relationships>`;

    const entries = [
      { name: '[Content_Types].xml', data: contentTypesXml },
      { name: '_rels/.rels', data: rootRelsXml },
      { name: 'ppt/presentation.xml', data: presXml },
      { name: 'ppt/_rels/presentation.xml.rels', data: presRelsXml },
      { name: 'ppt/theme/theme1.xml', data: themeXml },
      { name: 'ppt/tableStyles.xml', data: tableStylesXml },
      { name: 'ppt/slideMasters/slideMaster1.xml', data: masterXml },
      { name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: masterRelsXml },
      { name: 'ppt/slideLayouts/slideLayout1.xml', data: layoutXml },
      { name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: layoutRelsXml },
    ];
    builtSlides.forEach((sl, i) => {
      entries.push({ name: `ppt/slides/slide${i + 1}.xml`, data: sl.xml });
      entries.push({ name: `ppt/slides/_rels/slide${i + 1}.xml.rels`, data: sl.relsXml });
    });
    mediaFiles.forEach((m) => {
      entries.push({ name: `ppt/media/${m.filename}`, data: m.bytes });
    });

    const zipBytes = buildZipUint8(entries);
    const blob = new Blob([zipBytes], {
      type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    });
    const filename = sanitizeFilename(opts.filename || opts.title || parsed.title || 'presentation', 'pptx');
    const elapsedMs = Math.max(1, Math.round(performance.now() - t0));

    return {
      blob,
      filename,
      slides,
      slidesCount: slides.length,
      themeName,
      layout,
      wordCount: parsed.wordCount,
      elapsedMs,
    };
  }

  function triggerInstantDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.style.display = 'none';
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      try {
        document.body.removeChild(a);
      } catch (_) {}
    }, 1200);
    return url;
  }

  global.LocalHtmlConverter = {
    convertHtmlToExcelBlob,
    convertHtmlToWordBlob,
    convertHtmlToPptxBlob,
    triggerInstantDownload,
    buildZipUint8,
  };
})(typeof window !== 'undefined' ? window : globalThis);
