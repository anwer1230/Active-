'use strict';

const PptxGenJS = require('pptxgenjs');
const { paletteFor } = require('./theme-utils');
const {
  SLIDE_FRAMES,
  iconDataUri,
  detectVisualAndIcon,
  buildVisualSvg,
  resolveSlideModel,
} = require('./icons');

const AR_CHAR_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]/;
const AR_COUNT_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]/g;
const EN_COUNT_RE = /[A-Za-z]/g;

function isRtl(text) {
  const s = String(text || '');
  const arCount = (s.match(AR_COUNT_RE) || []).length;
  const enCount = (s.match(EN_COUNT_RE) || []).length;
  if (arCount === 0) return false;
  if (enCount === 0) return true;
  return arCount >= enCount * 0.45;
}

function splitMixedText(text) {
  const s = String(text ?? '');
  if (!s) return [];
  const tokens = s.match(/[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]+|[A-Za-z0-9_./:#@+-]+|[^\u0600-\u06FF\u0750-\u077F\u08A0-\u08FFA-Za-z0-9]+/g) || [s];
  const rawRuns = [];
  const defaultLang = isRtl(s) ? 'ar' : 'en';

  for (const tok of tokens) {
    let lang;
    if (AR_CHAR_RE.test(tok)) {
      lang = 'ar';
    } else if (/[A-Za-z]/.test(tok)) {
      lang = 'en';
    } else {
      lang = rawRuns.length ? rawRuns[rawRuns.length - 1].lang : defaultLang;
    }
    if (rawRuns.length && rawRuns[rawRuns.length - 1].lang === lang) {
      rawRuns[rawRuns.length - 1].text += tok;
    } else {
      rawRuns.push({ lang, text: tok });
    }
  }
  return rawRuns;
}

function buildTextRuns(text, theme, opts = {}) {
  const runs = splitMixedText(text);
  const role = opts.role || 'body';
  const arFont = role === 'head' ? theme.headFont : theme.bodyFont;
  const enFont = theme.latinFont || 'Inter';
  if (!runs.length) {
    return [{ text: '', options: { fontFace: arFont, fontSize: opts.fontSize || 14, color: opts.color || theme.ink } }];
  }
  return runs.map((run) => ({
    text: run.text,
    options: {
      fontFace: run.lang === 'ar' ? arFont : enFont,
      fontSize: opts.fontSize || 14,
      color: opts.color || theme.ink,
      bold: Boolean(opts.bold),
    },
  }));
}

function probeImageDimensions(buffer, mimeSubtype) {
  try {
    if (mimeSubtype === 'png' && buffer.length >= 24 && buffer.toString('ascii', 1, 4) === 'PNG') {
      return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) };
    }
    if ((mimeSubtype === 'jpeg' || mimeSubtype === 'jpg') && buffer.length >= 4 && buffer[0] === 0xff && buffer[1] === 0xd8) {
      let i = 2;
      while (i + 9 < buffer.length) {
        if (buffer[i] !== 0xff) {
          i++;
          continue;
        }
        const marker = buffer[i + 1];
        if (marker >= 0xc0 && marker <= 0xc3) {
          return { width: buffer.readUInt16BE(i + 7), height: buffer.readUInt16BE(i + 5) };
        }
        const segLen = buffer.readUInt16BE(i + 2);
        if (segLen < 2) break;
        i += 2 + segLen;
      }
    }
    if (mimeSubtype === 'webp' && buffer.length >= 30 && buffer.toString('ascii', 0, 4) === 'RIFF') {
      const chunk = buffer.toString('ascii', 12, 16);
      if (chunk === 'VP8X') {
        const w = 1 + (buffer[24] | (buffer[25] << 8) | (buffer[26] << 16));
        const h = 1 + (buffer[27] | (buffer[28] << 8) | (buffer[29] << 16));
        return { width: w, height: h };
      }
      if (chunk === 'VP8 ' && buffer.length >= 30) {
        return { width: buffer.readUInt16LE(26) & 0x3fff, height: buffer.readUInt16LE(28) & 0x3fff };
      }
    }
    if (mimeSubtype === 'svg+xml') {
      const text = buffer.toString('utf8', 0, Math.min(buffer.length, 1024));
      const vb = text.match(/viewBox\s*=\s*["'][\d.\s-]+\s+[\d.\s-]+\s+([\d.]+)\s+([\d.]+)["']/i);
      if (vb) {
        const w = Number(vb[1]);
        const h = Number(vb[2]);
        if (w > 0 && h > 0) return { width: w, height: h };
      }
    }
  } catch {
    // ignore malformed image header and use aspect fallback
  }
  return null;
}

function parseAspectRatioString(ar) {
  const m = String(ar || '').match(/^(\d+(?:\.\d+)?)\s*:\s*(\d+(?:\.\d+)?)$/);
  if (!m) return null;
  const w = Number(m[1]);
  const h = Number(m[2]);
  return w > 0 && h > 0 ? w / h : null;
}

function imageFromData(data) {
  const match = String(data || '').match(/^data:image\/(png|jpeg|jpg|webp|svg\+xml);base64,([\s\S]+)$/i);
  if (!match) return null;
  const subtype = match[1].toLowerCase();
  const buffer = Buffer.from(match[2], 'base64');
  if (buffer.length > 4 * 1024 * 1024) throw new Error('حجم إحدى الصور يتجاوز الحد المسموح (4MB).');
  const dims = probeImageDimensions(buffer, subtype);
  const ratio = dims && dims.width > 0 && dims.height > 0 ? dims.width / dims.height : null;
  return {
    data: `image/${subtype === 'jpg' ? 'jpeg' : subtype};base64,${buffer.toString('base64')}`,
    subtype,
    dims,
    ratio,
  };
}

function fitBoxToAspect(frame, imgRatio, fitMode) {
  if (!imgRatio || !Number.isFinite(imgRatio) || imgRatio <= 0) {
    return { x: frame.x, y: frame.y, w: frame.w, h: frame.h };
  }
  const frameRatio = frame.w / frame.h;
  if (fitMode === 'cover') {
    // Center crop behavior via PptxGenJS sizing: contain inside aspect-aware card to avoid stretch
    if (Math.abs(frameRatio - imgRatio) < 0.08) return { x: frame.x, y: frame.y, w: frame.w, h: frame.h };
  }
  let w = frame.w;
  let h = frame.w / imgRatio;
  if (h > frame.h) {
    h = frame.h;
    w = frame.h * imgRatio;
  }
  return {
    x: Number((frame.x + (frame.w - w) / 2).toFixed(3)),
    y: Number((frame.y + (frame.h - h) / 2).toFixed(3)),
    w: Number(w.toFixed(3)),
    h: Number(h.toFixed(3)),
  };
}

function addVisualToSlide(slide, dataUrl, theme, model, slideData) {
  const frame = model.frame || SLIDE_FRAMES.left;
  const fit = model.visual?.fit || 'contain';
  const fallbackRatio = parseAspectRatioString(model.visual?.aspectRatio) || 1.5;

  const userImage = imageFromData(dataUrl);
  if (userImage) {
    const box = fitBoxToAspect(frame, userImage.ratio || fallbackRatio, fit);
    if (model.visual?.position !== 'full') {
      slide.addShape('roundRect', {
        x: frame.x,
        y: frame.y,
        w: frame.w,
        h: frame.h,
        rectRadius: 0.12,
        line: { color: theme.soft, width: 1 },
        fill: { color: theme.white || 'FFFFFF', transparency: 15 },
      });
    }
    slide.addImage({
      data: userImage.data,
      x: box.x,
      y: box.y,
      w: box.w,
      h: box.h,
      sizing: model.visual?.position === 'full' ? { type: 'cover', w: frame.w, h: frame.h } : undefined,
    });
    return true;
  }

  // Render crisp tailored SVG visual (map / diagram / illustration) matching preview identically
  if (model.visual?.type === 'icon-only') return false;
  const svgUri = buildVisualSvg(slideData, theme, model);
  const svgImg = imageFromData(svgUri);
  if (svgImg) {
    const box = fitBoxToAspect(frame, svgImg.ratio || 1.5, 'contain');
    slide.addImage({
      data: svgImg.data,
      x: box.x,
      y: box.y,
      w: box.w,
      h: box.h,
    });
    return true;
  }
  return false;
}

function resolveLayout(data, index) {
  return resolveSlideModel(data, index, null).layout;
}

function chooseVisualCategory(slide) {
  const meta = detectVisualAndIcon(slide, 1, null);
  return { key: meta.visual.type, symbol: meta.icon.name, label: meta.icon.label };
}

async function createPptx(deck, template, autoVisuals, customTheme) {
  const theme = paletteFor(template, customTheme);
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.author = 'شرائح — استوديو العروض الذكية';
  pptx.subject = 'عرض عربي وإنجليزي قابل للتحرير';
  pptx.title = deck[0].title || 'عرض شرائح';
  pptx.lang = 'ar-SA';
  pptx.theme = { headFontFace: theme.headFont, bodyFontFace: theme.bodyFont, lang: 'ar-SA' };
  const width = 13.333;
  const height = 7.5;

  for (const [index, data] of deck.entries()) {
    const slide = pptx.addSlide();
    const model = resolveSlideModel(data, index, theme);
    const layout = model.layout;

    slide.background = { color: theme.bg };
    slide.addShape('rect', { x: 0, y: 0, w: 0.105, h: height, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent } });
    slide.addShape('rect', { x: 0, y: 0, w: width, h: 0.085, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent, transparency: 10 } });

    const hasUserImg = Boolean(imageFromData(data.visual_data));

    if (layout === 'cover') {
      const coverVisualEnabled = hasUserImg || (autoVisuals !== false && model.visual?.type !== 'icon-only');
      if (coverVisualEnabled) {
        addVisualToSlide(slide, data.visual_data, theme, { ...model, frame: SLIDE_FRAMES.cover }, data);
      } else {
        slide.addShape('ellipse', { x: 0.75, y: 1.4, w: 4.0, h: 4.0, line: { color: theme.soft, transparency: 100 }, fill: { color: theme.soft, transparency: 30 } });
      }

      const rtlTitle = isRtl(data.title);
      const titleX = coverVisualEnabled ? 5.35 : 0.95;
      const titleW = coverVisualEnabled ? 7.15 : 11.2;

      // Crisp SVG cover badge icon
      slide.addImage({
        data: iconDataUri(model.icon.name, model.icon.color || theme.accent),
        x: rtlTitle ? titleX + titleW - 0.55 : titleX,
        y: 1.35,
        w: 0.52,
        h: 0.52,
      });

      slide.addText(
        buildTextRuns(data.title || 'عرض تقديمي', theme, { role: 'head', fontSize: 33, bold: true, color: theme.ink }),
        { x: titleX, y: 2.0, w: titleW, h: 1.75, align: rtlTitle ? 'right' : 'left', valign: 'mid', margin: 0, rtlMode: rtlTitle, fit: 'shrink' }
      );
      if (data.subtitle) {
        const rtlSub = isRtl(data.subtitle);
        slide.addText(
          buildTextRuns(data.subtitle, theme, { role: 'body', fontSize: 17, color: theme.accent }),
          { x: titleX, y: 3.9, w: titleW, h: 0.85, align: rtlSub ? 'right' : 'left', margin: 0, rtlMode: rtlSub, fit: 'shrink' }
        );
      }
      slide.addShape('line', { x: rtlTitle ? titleX + titleW - 1.2 : titleX, y: 4.9, w: 1.2, h: 0, line: { color: theme.accent, width: 3 } });
      slide.addText('شرائح  ·  استوديو العروض الذكية', { x: 5.35, y: 6.72, w: 7.15, h: 0.25, fontFace: theme.bodyFont, fontSize: 9, color: theme.ink, transparency: 35, align: 'right', margin: 0, rtlMode: true });
      continue;
    }

    const rtlTitle = isRtl(data.title);
    // Semantic SVG Icon placed crisply beside the header
    const iconSize = 0.44;
    const iconX = rtlTitle ? 12.12 : 0.78;
    slide.addShape('roundRect', {
      x: iconX - 0.06,
      y: 0.54,
      w: iconSize + 0.12,
      h: iconSize + 0.12,
      rectRadius: 0.1,
      line: { color: theme.accent, transparency: 78, width: 0.75 },
      fill: { color: theme.soft, transparency: 15 },
    });
    slide.addImage({
      data: iconDataUri(model.icon.name, model.icon.color || theme.accent),
      x: iconX,
      y: 0.6,
      w: iconSize,
      h: iconSize,
    });

    slide.addText(
      buildTextRuns(data.title || `الشريحة ${index + 1}`, theme, { role: 'head', fontSize: 24, bold: true, color: theme.ink }),
      { x: rtlTitle ? 0.82 : 1.45, y: 0.52, w: 11.05, h: 0.65, align: rtlTitle ? 'right' : 'left', margin: 0, rtlMode: rtlTitle, fit: 'shrink' }
    );
    if (data.subtitle) {
      const rtlSub = isRtl(data.subtitle);
      slide.addText(
        buildTextRuns(data.subtitle, theme, { role: 'body', fontSize: 12, color: theme.accent }),
        { x: rtlTitle ? 0.85 : 1.45, y: 1.22, w: 11.0, h: 0.4, align: rtlSub ? 'right' : 'left', margin: 0, rtlMode: rtlSub }
      );
    }
    slide.addShape('line', { x: 0.84, y: 1.78, w: 11.6, h: 0, line: { color: theme.soft, width: 1.2 } });

    const showVisualPanel = hasUserImg || (autoVisuals !== false && ['bullets', 'image-left', 'image-right', 'full'].includes(layout) && model.visual?.type !== 'icon-only');

    if (layout === 'full' && hasUserImg) {
      addVisualToSlide(slide, data.visual_data, theme, { ...model, frame: SLIDE_FRAMES.full, visual: { ...model.visual, position: 'full' } }, data);
      slide.addShape('roundRect', {
        x: 0.7,
        y: 5.15,
        w: 11.9,
        h: 1.75,
        rectRadius: 0.12,
        line: { color: theme.accent, transparency: 50 },
        fill: { color: theme.bg, transparency: 12 },
      });
      slide.addText(
        buildTextRuns(data.title || '', theme, { role: 'head', fontSize: 22, bold: true, color: theme.ink }),
        { x: 0.95, y: 5.28, w: 11.4, h: 0.55, align: rtlTitle ? 'right' : 'left', margin: 0, rtlMode: rtlTitle }
      );
      if (Array.isArray(data.bullets) && data.bullets[0]) {
        const rtlB = isRtl(data.bullets[0]);
        slide.addText(
          buildTextRuns(data.bullets[0], theme, { fontSize: 14, color: theme.ink }),
          { x: 0.95, y: 5.9, w: 11.4, h: 0.75, align: rtlB ? 'right' : 'left', margin: 0, rtlMode: rtlB }
        );
      }
      continue;
    }

    if (layout === 'code') {
      const codeStr = String(data.code || '// Add your code here').slice(0, 2600);
      const codeY = 2.02;
      const codeH = data.bullets?.length ? 3.15 : 4.25;
      slide.addShape('roundRect', {
        x: 0.85, y: codeY, w: 11.6, h: codeH, rectRadius: 0.12,
        line: { color: '1E3A5F', width: 1 },
        fill: { color: '102A43' },
      });
      slide.addShape('rect', {
        x: 0.85, y: codeY, w: 11.6, h: 0.36,
        line: { color: '1E3A5F', transparency: 100 },
        fill: { color: '183451' },
      });
      ['EB5757', 'F2994A', '27AE60'].forEach((dotColor, idx) => {
        slide.addShape('ellipse', {
          x: 1.08 + idx * 0.22, y: codeY + 0.12, w: 0.12, h: 0.12,
          line: { color: dotColor, transparency: 100 }, fill: { color: dotColor },
        });
      });
      slide.addText('CODE · LTR', {
        x: 10.6, y: codeY + 0.05, w: 1.65, h: 0.26,
        fontFace: 'Inter', fontSize: 8.5, bold: true, color: '829AB1', align: 'right', margin: 0,
      });
      slide.addText(codeStr, {
        x: 1.1, y: codeY + 0.45, w: 11.1, h: codeH - 0.6,
        fontFace: 'Consolas', fontSize: 12, color: 'E2E8F0',
        align: 'left', valign: 'top', margin: 0, rtlMode: false, fit: 'shrink',
      });
      if (Array.isArray(data.bullets) && data.bullets.length) {
        data.bullets.slice(0, 2).forEach((b, bIdx) => {
          const rtl = isRtl(b);
          slide.addText(buildTextRuns(b, theme, { fontSize: 13, color: theme.ink }), {
            x: 0.95, y: 5.42 + bIdx * 0.55, w: 11.3, h: 0.45,
            align: rtl ? 'right' : 'left', valign: 'mid', margin: 0, rtlMode: rtl,
          });
        });
      }
    } else if (layout === 'table') {
      const headers = Array.isArray(data.table?.headers) ? data.table.headers : [];
      const rows = Array.isArray(data.table?.rows) ? data.table.rows : [];
      const colCount = Math.max(headers.length, ...rows.map((r) => (Array.isArray(r) ? r.length : 0)), 2);
      const tableRows = [];
      if (headers.length) {
        tableRows.push(
          Array.from({ length: colCount }, (_, ci) => {
            const cellText = String(headers[ci] ?? '');
            const rtl = isRtl(cellText);
            return {
              text: buildTextRuns(cellText, theme, { role: 'head', fontSize: 13, bold: true, color: 'FFFFFF' }),
              options: {
                fill: { color: theme.accent },
                color: 'FFFFFF',
                bold: true,
                align: rtl ? 'right' : 'left',
                valign: 'mid',
                margin: [6, 8, 6, 8],
              },
            };
          })
        );
      }
      rows.slice(0, 7).forEach((row, ri) => {
        const arr = Array.isArray(row) ? row : [String(row || '')];
        tableRows.push(
          Array.from({ length: colCount }, (_, ci) => {
            const cellText = String(arr[ci] ?? '');
            const rtl = isRtl(cellText);
            return {
              text: buildTextRuns(cellText, theme, { role: 'body', fontSize: 12, color: theme.ink }),
              options: {
                fill: { color: ri % 2 === 0 ? (theme.white || 'FFFFFF') : theme.soft },
                color: theme.ink,
                align: rtl ? 'right' : 'left',
                valign: 'mid',
                margin: [5, 8, 5, 8],
              },
            };
          })
        );
      });
      if (tableRows.length) {
        slide.addTable(tableRows, {
          x: 0.85,
          y: 2.02,
          w: 11.6,
          rowH: 0.52,
          border: { pt: 0.75, color: theme.soft },
          autoPage: false,
        });
      }
    } else if (layout === 'chart' && data.chart?.labels?.length && data.chart?.values?.length) {
      const chartType = { bar: pptx.ChartType.bar, line: pptx.ChartType.line, pie: pptx.ChartType.pie }[data.chart.type] || pptx.ChartType.bar;
      const hasBullets = Array.isArray(data.bullets) && data.bullets.length > 0;
      const chartX = hasBullets ? 0.85 : 1.15;
      const chartW = hasBullets ? 6.45 : 10.9;
      slide.addShape('roundRect', {
        x: chartX, y: 2.0, w: chartW, h: 4.35, rectRadius: 0.12,
        line: { color: theme.soft, width: 1 },
        fill: { color: theme.white || 'FFFFFF', transparency: 5 },
      });
      slide.addChart(
        chartType,
        [{ name: data.chart.title || 'البيانات', labels: data.chart.labels, values: data.chart.values.map((v) => Number(v) || 0) }],
        {
          x: chartX + 0.2,
          y: 2.12,
          w: chartW - 0.4,
          h: 4.05,
          showTitle: Boolean(data.chart.title),
          title: data.chart.title || '',
          titleColor: theme.ink,
          titleFontFace: theme.headFont,
          titleFontSize: 13,
          showLegend: data.chart.type === 'pie',
          legendPos: 'b',
          showValue: true,
          chartColors: [theme.accent, theme.soft, 'E9825F', '27AE60', '8064B5', '168697'],
          showCatName: true,
          showValAxisTitle: false,
          showCatAxisTitle: false,
        }
      );
      if (hasBullets) {
        data.bullets.slice(0, 5).forEach((bullet, bulletIndex) => {
          const rtl = isRtl(bullet);
          const y = 2.08 + bulletIndex * 0.78;
          slide.addShape('ellipse', { x: rtl ? 12.3 : 7.55, y: y + 0.14, w: 0.11, h: 0.11, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent } });
          slide.addText(
            buildTextRuns(bullet, theme, { fontSize: 14, color: theme.ink }),
            { x: 7.75, y, w: 4.42, h: 0.65, align: rtl ? 'right' : 'left', valign: 'mid', margin: 0.04, rtlMode: rtl, fit: 'shrink' }
          );
        });
      }
    } else {
      const visualPos = model.visual?.position === 'right' ? 'right' : 'left';
      if (showVisualPanel) {
        addVisualToSlide(slide, data.visual_data, theme, model, data);
      }

      const bullets = (data.bullets || []).slice(0, 6);
      const textX = !showVisualPanel ? 0.95 : (visualPos === 'right' ? 0.85 : 4.65);
      const textWidth = !showVisualPanel ? 11.3 : 7.55;
      bullets.forEach((bullet, bulletIndex) => {
        const rtl = isRtl(bullet);
        const y = 2.02 + bulletIndex * 0.68;
        const markerX = rtl ? textX + textWidth + 0.1 : textX - 0.22;
        slide.addShape('ellipse', { x: markerX, y: y + 0.12, w: 0.11, h: 0.11, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent } });
        slide.addText(
          buildTextRuns(bullet, theme, { fontSize: 15, color: theme.ink }),
          { x: textX, y, w: textWidth, h: 0.56, align: rtl ? 'right' : 'left', valign: 'mid', margin: 0.04, rtlMode: rtl, fit: 'shrink' }
        );
      });

      if (data.chart?.labels && data.chart?.values) {
        const chartType = { bar: pptx.ChartType.bar, line: pptx.ChartType.line, pie: pptx.ChartType.pie }[data.chart.type] || pptx.ChartType.bar;
        slide.addChart(
          chartType,
          [{ name: data.chart.title || 'البيانات', labels: data.chart.labels, values: data.chart.values.map((v) => Number(v) || 0) }],
          { x: 0.9, y: 5.55, w: 5.5, h: 1.35, showTitle: false, showLegend: false, showValue: true, chartColors: [theme.accent, theme.soft, 'E9825F', '719886'], showCatName: true, showValAxisTitle: false, showCatAxisTitle: false }
        );
      }
    }

    if (data.note && layout !== 'code') {
      const rtlNote = isRtl(data.note);
      slide.addShape('roundRect', {
        x: 0.85, y: 6.45, w: 11.6, h: 0.44, rectRadius: 0.08,
        line: { color: theme.accent, transparency: 70, width: 0.8 },
        fill: { color: theme.soft, transparency: 20 },
      });
      slide.addText(
        buildTextRuns(data.note, theme, { fontSize: 11, bold: true, color: theme.ink }),
        { x: 1.05, y: 6.47, w: 11.2, h: 0.4, align: rtlNote ? 'right' : 'left', valign: 'mid', margin: 0, rtlMode: rtlNote }
      );
    }

    slide.addText(String(index + 1).padStart(2, '0'), { x: 0.78, y: 7.04, w: 0.45, h: 0.18, fontFace: 'Inter', fontSize: 8, color: theme.accent, margin: 0 });
  }
  return pptx;
}

module.exports = { createPptx, splitMixedText, chooseVisualCategory, probeImageDimensions };
