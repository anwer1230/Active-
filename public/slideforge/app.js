const state = {
  deck: [],
  current: 0,
  template: 'azure',
  customTheme: null,
  customTemplateFileName: '',
  assets: [],
  pdfData: '',
  pdfFileName: '',
  activeSource: 'text',
  canvaTemplates: [],
  canvaCategory: 'all',
  activeCanvaTemplate: null,
  pptxView: null,
  pptxViewIndex: 0,
  lastExport: null,
  visualStatus: null,
  aiWarning: ''
};

const $ = selector => document.querySelector(selector);
const $$ = selector => [...document.querySelectorAll(selector)];

const defaultThemes = {
  azure: { name: 'أفق', bg: 'F0F5FB', ink: '183451', accent: '2F80ED', soft: 'D7E7F8', headFont: 'Cairo', bodyFont: 'IBM Plex Sans Arabic', latinFont: 'Inter' },
  midnight: { name: 'ليل', bg: '17243A', ink: 'F5F4EC', accent: '67B9A7', soft: '2E4051', headFont: 'Changa', bodyFont: 'Cairo', latinFont: 'Montserrat' },
  coral: { name: 'مرجان', bg: 'FFF3EE', ink: '503328', accent: 'E9825F', soft: 'F6D7CA', headFont: 'Tajawal', bodyFont: 'Amiri', latinFont: 'Lora' },
  minimal: { name: 'مساحة', bg: 'F5F5F1', ink: '29342D', accent: '668170', soft: 'E4E9E1', headFont: 'IBM Plex Sans Arabic', bodyFont: 'Tajawal', latinFont: 'DM Sans' },
  forest: { name: 'غابة', bg: 'EFF5EC', ink: '20382D', accent: '43815F', soft: 'D8E8D7', headFont: 'Tajawal', bodyFont: 'IBM Plex Sans Arabic', latinFont: 'DM Sans' },
  lavender: { name: 'بنفسج', bg: 'F3F0FA', ink: '342B4F', accent: '8064B5', soft: 'E3DCF1', headFont: 'Cairo', bodyFont: 'Tajawal', latinFont: 'Montserrat' },
  sunrise: { name: 'شروق', bg: 'FFF5E8', ink: '4B3223', accent: 'D97935', soft: 'F5DEC6', headFont: 'Changa', bodyFont: 'IBM Plex Sans Arabic', latinFont: 'Lora' },
  ocean: { name: 'محيط', bg: 'EAF5F6', ink: '173B45', accent: '168697', soft: 'CFE7E8', headFont: 'Amiri', bodyFont: 'Cairo', latinFont: 'Inter' }
};

const CANVA_CATALOG_CACHE_KEY = 'edu_canva_catalog_cache_v2';
const CANVA_ACTIVE_KEY = 'slideforge_active_canva_tpl_v1';

function esc(value) {
  return String(value ?? '').replace(/[&<>"']/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char]));
}

function normalizeArabic(text) {
  return String(text || '')
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/[أإآ]/g, 'ا')
    .replace(/ى/g, 'ي')
    .replace(/ة/g, 'ه')
    .toLowerCase();
}

function direction(value) {
  const s = String(value || '');
  const ar = (s.match(/[\u0600-\u06FF]/g) || []).length;
  const en = (s.match(/[A-Za-z]/g) || []).length;
  if (ar === 0) return 'ltr';
  return ar >= en * 0.45 ? 'rtl' : 'ltr';
}

function splitMixedText(text) {
  const s = String(text ?? '');
  if (!s) return [];
  const tokens = s.match(/[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]+|[A-Za-z0-9_./:#@+-]+|[^\u0600-\u06FF\u0750-\u077F\u08A0-\u08FFA-Za-z0-9]+/g) || [s];
  const runs = [];
  const defaultLang = direction(s) === 'rtl' ? 'ar' : 'en';
  for (const tok of tokens) {
    let lang;
    if (/[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]/.test(tok)) lang = 'ar';
    else if (/[A-Za-z]/.test(tok)) lang = 'en';
    else lang = runs.length ? runs[runs.length - 1].lang : defaultLang;
    if (runs.length && runs[runs.length - 1].lang === lang) runs[runs.length - 1].text += tok;
    else runs.push({ lang, text: tok });
  }
  return runs;
}

function renderMixedHtml(text, role = 'body') {
  const theme = activeTheme();
  const arFont = safeFontCss(role === 'head' ? theme.headFont : theme.bodyFont);
  const enFont = safeFontCss(theme.latinFont);
  return splitMixedText(text).map(run =>
    `<span class="${run.lang === 'ar' ? 'run-ar' : 'run-en'}" dir="${run.lang === 'ar' ? 'rtl' : 'ltr'}" style="font-family:${esc(run.lang === 'ar' ? arFont : enFont)}">${esc(run.text)}</span>`
  ).join('');
}

function getDesign() {
  return window.SlideforgeDesign || null;
}

const ICON_AR_LABELS = {
  'sparkles': 'افتراضي ذكي',
  'map-pin': 'خريطة / موقع',
  'shield-alert': 'أمن ومخاطر',
  'bar-chart-3': 'مؤشرات وأرقام',
  'trending-up': 'نمو وتطور',
  'code-2': 'برمجة وتقنية',
  'table-2': 'جدول ومقارنة',
  'book-open': 'تعليم ومعرفة',
  'cpu': 'ذكاء اصطناعي',
  'target': 'أهداف واستراتيجية',
  'globe': 'عالمي وبيئة',
  'briefcase': 'أعمال واقتصاد',
  'heart-pulse': 'صحة وطب',
  'building-2': 'مؤسسات ومنشآت',
  'users': 'مجتمع وفرق',
  'layers': 'مراحل وهيكل',
  'clock': 'زمن ومراحل',
  'award': 'جودة وتميز',
  'check-circle': 'إنجاز ومراجعة',
  'file-text': 'توثيق وتقارير',
  'compass': 'توجيه ومسار'
};

function chooseVisualCategory(slide) {
  const design = getDesign();
  const theme = activeTheme();
  if (design) {
    const meta = design.detectVisualAndIcon(slide, 1, theme);
    return {
      key: meta.visual.type,
      symbol: meta.icon.name,
      iconUri: design.iconDataUri(meta.icon.name, meta.icon.color),
      label: meta.icon.label
    };
  }
  return { key: 'illustration', symbol: 'sparkles', iconUri: '', label: 'فكرة محورية' };
}

function activeTheme() {
  return state.template === 'custom' ? (state.customTheme || defaultThemes.azure) : (defaultThemes[state.template] || defaultThemes.azure);
}
function fontFor(value, role = 'body') {
  const theme = activeTheme();
  return direction(value) === 'rtl' ? (role === 'head' ? theme.headFont : theme.bodyFont) : theme.latinFont;
}
function safeFontCss(value) { return `"${String(value || 'Arial').replace(/["'<>\\]/g, '')}", sans-serif`; }
function templateName(key = state.template) { return key === 'custom' ? (state.customTheme?.name || 'قالب مخصص') : (defaultThemes[key]?.name || 'أفق'); }

function toast(message, error = false) {
  const el = $('#toast');
  el.textContent = message;
  el.style.background = error ? '#a33b35' : '';
  el.classList.add('show');
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => el.classList.remove('show'), 3600);
}

function fileData(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

function openUploadDB() {
  return new Promise((resolve, reject) => {
    if (!window.indexedDB) return reject(new Error('التخزين المحلي غير متاح في هذا المتصفح.'));
    const request = indexedDB.open('slideforge-upload-cache', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('uploads');
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error('تعذّر فتح التخزين المحلي.'));
  });
}
async function storeUpload(key, file) {
  const db = await openUploadDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('uploads', 'readwrite');
    tx.objectStore('uploads').put({ blob: file, name: file.name, type: file.type, size: file.size }, key);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error || new Error('تعذّر حفظ الملف محليًا.')); };
    tx.onabort = () => { db.close(); reject(tx.error || new Error('أُلغي حفظ الملف.')); };
  });
}
async function readStoredUpload(key) {
  const db = await openUploadDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('uploads', 'readonly');
    const request = tx.objectStore('uploads').get(key);
    request.onsuccess = () => resolve(request.result || null);
    request.onerror = () => reject(request.error || new Error('تعذّرت استعادة الملف.'));
    tx.oncomplete = () => db.close();
    tx.onerror = () => { db.close(); reject(tx.error || new Error('تعذّرت استعادة الملف.')); };
  });
}
async function deleteStoredUpload(key) {
  const db = await openUploadDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('uploads', 'readwrite');
    tx.objectStore('uploads').delete(key);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error || new Error('تعذّر حذف الملف المحلي.')); };
  });
}
async function imageData(file) {
  const raw = await fileData(file);
  if (file.type !== 'image/webp') return raw;
  const bitmap = await createImageBitmap(file);
  const canvas = document.createElement('canvas');
  canvas.width = bitmap.width;
  canvas.height = bitmap.height;
  canvas.getContext('2d').drawImage(bitmap, 0, 0);
  return canvas.toDataURL('image/png');
}
function htmlText(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  doc.querySelectorAll('script,style,template,noscript,svg').forEach(node => node.remove());
  for (const node of doc.querySelectorAll('h1,h2,h3,h4,h5,h6,p,li,tr,blockquote')) node.insertAdjacentText('afterend', '\n');
  return (doc.body.textContent || '').replace(/\u00a0/g, ' ').replace(/[ \t]+/g, ' ').replace(/\n\s*\n\s*\n/g, '\n\n').trim();
}
function splitFallbackUnits(text) {
  return String(text || '')
    .replace(/\r\n?/g, '\n')
    .replace(/\f/g, '\n')
    .split(/\n+|(?<=[.!?؟])\s+|(?<=[،,؛;])\s+/)
    .map(x => x.replace(/^[-*•●▪\d.)]+\s*/, '').trim())
    .filter(Boolean);
}
function smartHeadingFromLine(text, fallbackLabel) {
  const clean = String(text || '').replace(/^[-*•●▪#\d.)\s]+/, '').trim();
  if (!clean) return fallbackLabel;
  if (clean.length <= 56) return clean;
  const colonIdx = clean.indexOf(':');
  if (colonIdx > 3 && colonIdx <= 48) return clean.slice(0, colonIdx).trim();
  const words = clean.split(/\s+/);
  return words.slice(0, 7).join(' ');
}

function makeFallback(text, sourceType, targetSlides = 8) {
  const normalized = String(text || '').replace(/\r\n?/g, '\n').replace(/\f/g, '\n\n').trim();
  const maxTotal = Math.max(2, Math.min(20, Number(targetSlides) || 8));
  const lines = normalized.split('\n').map(x => x.trim()).filter(Boolean);
  const design = getDesign();
  const theme = activeTheme();

  if (!lines.length) {
    const emptyCover = { type: 'cover', title: sourceType === 'pdf' ? 'عرض من ملف PDF' : 'عرض جديد', subtitle: 'عرض تقديمي من إعداد شرائح' };
    return [design ? { ...emptyCover, ...design.detectVisualAndIcon(emptyCover, 0, theme) } : emptyCover];
  }

  const firstLine = lines[0].replace(/^#{1,6}\s+/, '').trim();
  const firstIsTitle = lines.length > 1 && firstLine.length > 0 && firstLine.length <= 105 && !/^[-*•●▪]/.test(lines[0]);
  const title = firstIsTitle ? firstLine : (sourceType === 'pdf' ? 'عرض من ملف PDF' : smartHeadingFromLine(firstLine, 'عرض جديد'));
  const remaining = firstIsTitle ? lines.slice(1) : (lines.length > 1 ? lines : [normalized]);
  const body = remaining.join('\n').trim();
  const coverObj = { type: 'cover', title, subtitle: remaining[0] && remaining[0].length <= 85 ? remaining[0] : 'عرض تقديمي من إعداد شرائح' };
  const slides = [design ? { ...coverObj, ...design.detectVisualAndIcon(coverObj, 0, theme) } : coverObj];

  if (!body) return slides;
  let units = splitFallbackUnits(body);
  const requestedBodySlides = Math.max(1, Math.min(19, maxTotal - 1));
  if (units.length < requestedBodySlides) {
    const words = body.split(/\s+/).filter(Boolean);
    if (words.length >= requestedBodySlides * 3) {
      units = [];
      const perChunk = Math.ceil(words.length / requestedBodySlides);
      for (let i = 0; i < words.length; i += perChunk) units.push(words.slice(i, i + perChunk).join(' '));
    }
  }
  const count = Math.min(requestedBodySlides, units.length);
  for (let i = 0; i < count; i++) {
    const start = Math.floor(i * units.length / count);
    const end = Math.floor((i + 1) * units.length / count);
    const bullets = units.slice(start, end).slice(0, 5);
    const cleanBullets = bullets.length ? bullets : [units[start]].filter(Boolean);
    const slideTitle = smartHeadingFromLine(cleanBullets[0], `نقطة رئيسية ${i + 1}`);
    const draft = { layout: 'bullets', title: slideTitle, subtitle: '', bullets: cleanBullets };
    slides.push(design ? { ...draft, ...design.detectVisualAndIcon(draft, i + 1, theme) } : draft);
  }
  return slides.slice(0, maxTotal);
}

function renderTemplatePicker() {
  const button = $('#custom-template-card');
  if (state.customTheme) {
    const theme = state.customTheme;
    button.hidden = false;
    button.style.setProperty('--preview-bg', `#${theme.bg}`);
    button.style.setProperty('--preview-accent', `#${theme.accent}`);
    button.style.setProperty('--preview-soft', `#${theme.soft}`);
    button.innerHTML = `<span class="theme-preview"><i></i><b></b><em></em></span><strong>${esc(theme.name)}</strong><small>${esc(theme.headFont)} · ${esc(theme.latinFont)}</small><span class="selected-mark">✓</span>`;
    const colors = [theme.bg, theme.ink, theme.accent, theme.soft].map(color => `<i style="background:#${esc(color)}"></i>`).join('');
    $('#custom-theme-summary').innerHTML = `<strong>${esc(theme.name)}</strong> · العناوين: ${esc(theme.headFont)} · النص: ${esc(theme.bodyFont)} · اللاتينية: ${esc(theme.latinFont)} <span class="theme-swatches">${colors}</span>`;
    $('#custom-theme-summary').hidden = false;
    $('#remove-template').hidden = false;
    $('#template-file-name').textContent = state.customTemplateFileName ? `القالب المحمّل: ${state.customTemplateFileName}` : '';
  } else {
    button.hidden = true;
    $('#custom-theme-summary').hidden = true;
    $('#remove-template').hidden = true;
    $('#template-file-name').textContent = '';
  }
  $$('.template-card').forEach(card => card.classList.toggle('selected', card.dataset.template === state.template));
}

function setTemplate(key) {
  if (key === 'custom' && !state.customTheme) return;
  state.template = defaultThemes[key] || key === 'custom' ? key : 'azure';
  try { localStorage.setItem('slideforge-template-choice', state.template); } catch {}
  renderTemplatePicker();
  $('#template-badge').textContent = `قالب ${templateName()}`;
  renderCanvas();
}

function slideLayout(slide, index) {
  const design = getDesign();
  if (design) return design.resolveSlideLayout(slide, index);
  if (slide.type === 'cover' || index === 0 || slide.layout === 'cover') return 'cover';
  if (slide.layout && ['code', 'table', 'chart', 'bullets', 'image-left', 'image-right', 'full'].includes(slide.layout)) return slide.layout;
  if (slide.code) return 'code';
  if (slide.table && (slide.table.headers?.length || slide.table.rows?.length)) return 'table';
  if (slide.chart?.labels?.length && slide.chart?.values?.length) return 'chart';
  return 'bullets';
}

function renderChartSvg(chart, theme) {
  const labels = (chart?.labels || []).slice(0, 8);
  const values = (chart?.values || []).slice(0, 8).map(v => Number(v) || 0);
  if (!labels.length || !values.length) return '<div class="canva-empty">أضف تسميات وقيمًا لعرض الرسم البياني</div>';
  const maxVal = Math.max(...values, 1);
  const colors = [`#${theme.accent}`, '#e9825f', '#27ae60', '#8064b5', '#168697', '#d97935', '#2f80ed', '#475569'];

  if (chart.type === 'pie') {
    const sum = values.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    let angle = 0;
    const cx = 75; const cy = 55; const r = 42;
    const slices = values.map((v, i) => {
      const val = Math.max(0, v);
      const frac = val / sum;
      const start = angle;
      const end = angle + frac * Math.PI * 2;
      angle = end;
      if (frac >= 0.999) return `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${colors[i % colors.length]}" />`;
      const x1 = cx + r * Math.cos(start - Math.PI / 2);
      const y1 = cy + r * Math.sin(start - Math.PI / 2);
      const x2 = cx + r * Math.cos(end - Math.PI / 2);
      const y2 = cy + r * Math.sin(end - Math.PI / 2);
      const large = frac > 0.5 ? 1 : 0;
      return `<path d="M${cx},${cy} L${x1.toFixed(1)},${y1.toFixed(1)} A${r},${r} 0 ${large},1 ${x2.toFixed(1)},${y2.toFixed(1)} Z" fill="${colors[i % colors.length]}" />`;
    }).join('');
    const legend = labels.map((l, i) => `<g transform="translate(145, ${14 + i * 14})"><rect width="8" height="8" rx="2" fill="${colors[i % colors.length]}" /><text x="14" y="8" font-size="8" fill="#${theme.ink}">${esc(l)}: ${values[i]}</text></g>`).join('');
    return `<svg class="preview-chart-svg" viewBox="0 0 280 110">${slices}${legend}</svg>`;
  }

  if (chart.type === 'line') {
    const stepX = labels.length > 1 ? 220 / (labels.length - 1) : 0;
    const pts = values.map((v, i) => {
      const x = 30 + i * stepX;
      const y = 86 - (Math.max(0, v) / maxVal) * 68;
      return { x, y, v, l: labels[i] };
    });
    const polyline = pts.map(p => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
    const dots = pts.map(p => `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="3.5" fill="#${theme.accent}" /><text x="${p.x.toFixed(1)}" y="102" font-size="7.5" text-anchor="middle" fill="#${theme.ink}">${esc(String(p.l).slice(0, 8))}</text><text x="${p.x.toFixed(1)}" y="${Math.max(10, p.y - 6).toFixed(1)}" font-size="7.5" text-anchor="middle" fill="#${theme.accent}">${p.v}</text>`).join('');
    return `<svg class="preview-chart-svg" viewBox="0 0 280 110"><polyline fill="none" stroke="#${theme.accent}" stroke-width="2.5" points="${polyline}" />${dots}</svg>`;
  }

  const slotW = 240 / values.length;
  const barW = Math.min(34, slotW * 0.58);
  const bars = values.map((v, i) => {
    const bh = Math.max(4, (Math.max(0, v) / maxVal) * 68);
    const x = 20 + i * slotW + (slotW - barW) / 2;
    const y = 86 - bh;
    return `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="3" fill="${colors[i % colors.length]}" /><text x="${(x + barW / 2).toFixed(1)}" y="${Math.max(10, y - 4).toFixed(1)}" font-size="7.5" text-anchor="middle" fill="#${theme.ink}">${v}</text><text x="${(x + barW / 2).toFixed(1)}" y="102" font-size="7.5" text-anchor="middle" fill="#${theme.ink}">${esc(String(labels[i]).slice(0, 8))}</text>`;
  }).join('');
  return `<svg class="preview-chart-svg" viewBox="0 0 280 110">${bars}</svg>`;
}

function layoutSlide(slide, index) {
  const theme = activeTheme();
  const design = getDesign();
  const model = design
    ? design.resolveSlideModel(slide, index, theme)
    : {
        layout: slideLayout(slide, index),
        icon: { name: 'sparkles', color: theme.accent, label: 'فكرة محورية' },
        visual: { type: 'illustration', position: index === 0 ? 'cover' : 'left', fit: 'contain' }
      };
  const layout = model.layout;
  const isCover = layout === 'cover';
  const bullets = slide.bullets || [];
  const autoVisualsEnabled = $('#auto-visuals')?.checked !== false;
  const pos = model.visual?.position || (isCover ? 'cover' : 'left');
  const fit = model.visual?.fit || 'contain';

  let visual = '';
  const hasRichVisualLayout = isCover || layout === 'bullets' || layout === 'image-left' || layout === 'image-right' || layout === 'full';
  if (hasRichVisualLayout) {
    if (slide.visual_data) {
      visual = `<div class="preview-visual pos-${esc(pos)} fit-${esc(fit)}" style="background:#${theme.white || 'FFFFFF'}26"><img src="${esc(slide.visual_data)}" alt="${esc(slide.title || '')}" /></div>`;
    } else if (autoVisualsEnabled && model.visual?.type !== 'icon-only' && design) {
      const svgUri = design.buildVisualSvg(slide, theme, model);
      visual = `<div class="preview-visual pos-${esc(pos)} fit-contain"><img src="${esc(svgUri)}" alt="${esc(model.icon.label || '')}" /></div>`;
    }
  }

  const iconUri = design ? design.iconDataUri(model.icon.name, model.icon.color) : '';
  const headerIconHtml = iconUri
    ? `<span class="preview-header-icon" style="background:#${theme.soft}"><img src="${esc(iconUri)}" alt="" /></span>`
    : '';

  const titleAlign = direction(slide.title) === 'rtl' ? 'right' : 'left';
  const subtitleAlign = direction(slide.subtitle) === 'rtl' ? 'right' : 'left';

  let bodyHtml = '';
  if (!isCover) {
    if (layout === 'code') {
      bodyHtml = `<div class="preview-content wide"><pre class="preview-code" dir="ltr">${esc(slide.code || '// اكتب الكود البرمجي هنا')}</pre>${bullets.slice(0, 2).map(item => `<div class="preview-bullet" dir="${direction(item)}">${renderMixedHtml(item)}</div>`).join('')}</div>`;
    } else if (layout === 'table') {
      const headers = slide.table?.headers || ['العمود 1', 'العمود 2'];
      const rows = slide.table?.rows || [['بيان 1', 'قيمة 1']];
      bodyHtml = `<div class="preview-content wide"><div class="preview-table-wrap"><table class="preview-table"><thead><tr>${headers.map(h => `<th style="background:#${theme.accent};text-align:${direction(h) === 'rtl' ? 'right' : 'left'}">${renderMixedHtml(h, 'head')}</th>`).join('')}</tr></thead><tbody>${rows.slice(0, 6).map(r => `<tr>${(Array.isArray(r) ? r : [r]).map(c => `<td dir="${direction(c)}" style="text-align:${direction(c) === 'rtl' ? 'right' : 'left'}">${renderMixedHtml(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div></div>`;
    } else if (layout === 'chart') {
      bodyHtml = `<div class="preview-content wide"><div class="preview-chart-wrap">${slide.chart?.title ? `<div class="preview-chart-title" style="color:#${theme.ink}">${esc(slide.chart.title)}</div>` : ''}${renderChartSvg(slide.chart, theme)}</div>${bullets.slice(0, 2).map(item => `<div class="preview-bullet" dir="${direction(item)}">${renderMixedHtml(item)}</div>`).join('')}</div>`;
    } else {
      const contentPosClass = pos === 'right' ? 'has-right' : pos === 'full' ? 'wide has-full' : '';
      bodyHtml = `<div class="preview-content ${contentPosClass}">${bullets.slice(0, 5).map(item => `<div class="preview-bullet" dir="${direction(item)}" style="text-align:${direction(item) === 'rtl' ? 'right' : 'left'}">${renderMixedHtml(item)}</div>`).join('')}</div>`;
    }
  }

  const noteHtml = !isCover && slide.note
    ? `<div class="preview-note" dir="${direction(slide.note)}" style="background:#${theme.soft};color:#${theme.ink}">${renderMixedHtml(slide.note)}</div>`
    : '';

  return `<div class="slide-preview ${isCover ? 'cover' : ''}" style="background:#${theme.bg};color:#${theme.ink};--accent:#${theme.accent};font-family:${esc(safeFontCss(theme.bodyFont))}"><span class="preview-band" style="background:#${theme.accent}"></span><span class="preview-accent" style="background:#${theme.accent}"></span><div class="preview-header-row" style="flex-direction:${titleAlign === 'left' ? 'row-reverse' : 'row'}">${headerIconHtml}<h2 dir="${direction(slide.title)}" style="text-align:${titleAlign}">${renderMixedHtml(slide.title || `شريحة ${index + 1}`, 'head')}</h2></div><p class="preview-subtitle-text" dir="${direction(slide.subtitle)}" style="text-align:${subtitleAlign}">${renderMixedHtml(slide.subtitle || '')}</p>${bodyHtml}${visual}${noteHtml}${!isCover ? `<span class="preview-number">${String(index + 1).padStart(2, '0')}</span>` : ''}</div>`;
}

function renderList() {
  const theme = activeTheme();
  $('#slides-list').innerHTML = state.deck.map((slide, index) => `<button type="button" class="slide-list-item ${index === state.current ? 'active' : ''}" data-slide="${index}"><span class="thumb ${slide.type === 'cover' ? 'cover' : ''}" style="${slide.type === 'cover' ? '' : `background:#${theme.bg};color:#${theme.ink}`}"><span class="thumb-title">${esc(slide.title || 'شريحة')}</span><span class="thumb-subtitle">${esc(slide.subtitle || '')}</span><span class="thumb-art" style="background:#${theme.accent}"></span></span><span class="slide-list-meta"><strong>${esc(slide.title || `شريحة ${index + 1}`)}</strong><span>${String(index + 1).padStart(2, '0')} · ${esc(slideLayout(slide, index))}</span></span></button>`).join('');
  $('#slide-count').textContent = `${state.deck.length} شرائح`;
}

function renderInspector() {
  const slide = state.deck[state.current];
  if (!slide) return;
  const design = getDesign();
  const model = design ? design.resolveSlideModel(slide, state.current, activeTheme()) : { layout: slideLayout(slide, state.current), icon: { name: 'sparkles' }, visual: { type: 'illustration', position: 'left', fit: 'contain' } };
  const layout = model.layout;
  const layoutSelect = state.current === 0 && slide.type === 'cover'
    ? ''
    : `<label>نمط الشريحة<select data-field="layout"><option value="bullets" ${layout === 'bullets' ? 'selected' : ''}>نقاط وعناصر</option><option value="image-left" ${layout === 'image-left' ? 'selected' : ''}>صورة يسار + نص</option><option value="image-right" ${layout === 'image-right' ? 'selected' : ''}>صورة يمين + نص</option><option value="full" ${layout === 'full' ? 'selected' : ''}>خلفية مرئية كاملة</option><option value="table" ${layout === 'table' ? 'selected' : ''}>جدول بيانات</option><option value="code" ${layout === 'code' ? 'selected' : ''}>كود برمجي LTR</option><option value="chart" ${layout === 'chart' ? 'selected' : ''}>رسم بياني</option><option value="cover" ${layout === 'cover' ? 'selected' : ''}>غلاف</option></select></label>`;

  let extraFields = '';
  if (layout === 'code') {
    extraFields = `<label>الكود البرمجي (LTR)<textarea data-field="code" dir="ltr" style="font-family:monospace">${esc(slide.code || '')}</textarea></label><label>ملاحظة توضيحية اختيارية<textarea data-field="bullets">${esc((slide.bullets || []).join('\n'))}</textarea></label>`;
  } else if (layout === 'table') {
    const hdr = (slide.table?.headers || ['البند', 'الوصف', 'الحالة']).join(' | ');
    const rows = (slide.table?.rows || [['المعيار الأول', 'تفاصيل البند', 'مكتمل']]).map(r => (Array.isArray(r) ? r : [r]).join(' | ')).join('\n');
    extraFields = `<label>أعمدة الجدول (افصل بـ |)<input data-field="tableHeaders" value="${esc(hdr)}" /></label><label>صفوف الجدول — كل صف في سطر (افصل بـ |)<textarea data-field="tableRows">${esc(rows)}</textarea></label>`;
  } else if (layout === 'chart') {
    const ch = slide.chart || { type: 'bar', title: 'تطور الأداء', labels: ['Q1', 'Q2', 'Q3', 'Q4'], values: [24, 42, 68, 91] };
    extraFields = `<label>نوع الرسم البياني<select data-field="chartType"><option value="bar" ${ch.type === 'bar' ? 'selected' : ''}>أعمدة (Bar)</option><option value="line" ${ch.type === 'line' ? 'selected' : ''}>خطي (Line)</option><option value="pie" ${ch.type === 'pie' ? 'selected' : ''}>دائري (Pie)</option></select></label><label>عنوان الرسم<input data-field="chartTitle" value="${esc(ch.title || '')}" /></label><label>التسميات (افصل بفاصلة ,)<input data-field="chartLabels" value="${esc((ch.labels || []).join(', '))}" /></label><label>القيم الرقمية (افصل بفاصلة ,)<input data-field="chartValues" dir="ltr" value="${esc((ch.values || []).join(', '))}" /></label>`;
  } else if (layout !== 'cover') {
    extraFields = `<label>النقاط — كل نقطة في سطر<textarea data-field="bullets">${esc((slide.bullets || []).join('\n'))}</textarea></label>`;
  }

  const iconOptions = Object.keys(ICON_AR_LABELS).map(key => `<option value="${key}" ${model.icon?.name === key ? 'selected' : ''}>${esc(ICON_AR_LABELS[key])}</option>`).join('');
  const vPos = model.visual?.position || 'left';
  const vFit = model.visual?.fit || 'contain';
  const vType = model.visual?.type || 'illustration';
  const visualControls = `<label>نوع المرئي<select data-field="visualType"><option value="illustration" ${vType === 'illustration' ? 'selected' : ''}>رسم توضيحي</option><option value="map" ${vType === 'map' ? 'selected' : ''}>خريطة / موقع</option><option value="diagram" ${vType === 'diagram' ? 'selected' : ''}>مخطط ومراحل</option><option value="chart" ${vType === 'chart' ? 'selected' : ''}>مؤشرات بصرية</option><option value="photo" ${vType === 'photo' ? 'selected' : ''}>صورة واقعية</option><option value="icon-only" ${vType === 'icon-only' ? 'selected' : ''}>أيقونة فقط</option></select></label><label>أيقونة الشريحة (SVG)<select data-field="iconName">${iconOptions}</select></label><label>موضع الصورة<select data-field="visualPosition"><option value="left" ${vPos === 'left' ? 'selected' : ''}>يسار الشريحة</option><option value="right" ${vPos === 'right' ? 'selected' : ''}>يمين الشريحة</option><option value="full" ${vPos === 'full' ? 'selected' : ''}>خلفية كاملة</option><option value="cover" ${vPos === 'cover' ? 'selected' : ''}>إطار الغلاف</option></select></label><label>ملاءمة الصورة<select data-field="visualFit"><option value="contain" ${vFit === 'contain' ? 'selected' : ''}>كاملة دون قص (contain)</option><option value="cover" ${vFit === 'cover' ? 'selected' : ''}>ملء الإطار (cover)</option></select></label>`;

  const noteField = layout !== 'cover' && layout !== 'code'
    ? `<label>خلاصة / ملاحظة سفلية<input data-field="note" value="${esc(slide.note || '')}" placeholder="خلاصة تنفيذية أسفل الشريحة (اختياري)" /></label>`
    : '';

  $('#inspector-form').innerHTML = `${layoutSelect}<label>عنوان الشريحة<input data-field="title" value="${esc(slide.title || '')}" /></label><label>وصف قصير<input data-field="subtitle" value="${esc(slide.subtitle || '')}" /></label>${extraFields}${visualControls}${noteField}`;
}

function renderCanvas(keepInspector = false) {
  const slide = state.deck[state.current];
  const canvas = $('#slide-canvas');
  if (!slide) {
    canvas.className = 'slide-canvas empty-canvas';
    canvas.innerHTML = '<span class="empty-star">✳</span><strong>ستظهر الشرائح هنا</strong><small>اختر المحتوى أعلاه للبدء</small>';
    $('#canvas-title').textContent = 'ابدأ بإنشاء عرضك';
    $('#canvas-index').textContent = '0 / 0';
    $('#inspector-badge').textContent = '—';
    $('#inspector-form').innerHTML = '<div class="inspector-empty">أنشئ عرضًا لتعديل عناوينه ونقاطه وجداوله.</div>';
    $('#delete-slide').disabled = true;
    return;
  }
  canvas.className = 'slide-canvas';
  canvas.innerHTML = layoutSlide(slide, state.current);
  $('#canvas-title').textContent = slide.title || 'شريحة';
  $('#canvas-index').textContent = `${state.current + 1} / ${state.deck.length}`;
  $('#inspector-badge').textContent = String(state.current + 1).padStart(2, '0');
  $('#delete-slide').disabled = state.deck.length < 2;
  if (!keepInspector) renderInspector();
  renderList();
}

function renderAll() { renderList(); renderCanvas(); }

function scoreAssetSlideMatch(asset, slide) {
  const haystack = `${asset.name || ''} ${(asset.keywords || []).join(' ')}`.toLowerCase();
  if (!haystack.trim()) return 0;
  const slideText = `${slide.title || ''} ${(slide.keywords || []).join(' ')} ${(slide.bullets || []).join(' ')}`.toLowerCase();
  let score = 0;
  for (const token of haystack.split(/[^a-zA-Z0-9\u0600-\u06FF]+/).filter(t => t.length >= 3)) {
    if (slideText.includes(token)) score++;
  }
  return score;
}

function assignUserImages() {
  if (!state.deck.length) return;
  state.deck.forEach(sl => {
    if (sl._userAssigned) {
      delete sl.visual_data;
      delete sl._userAssigned;
    }
  });
  if (!state.assets.length) return;
  const usedSlides = new Set();
  state.assets.forEach((asset, index) => {
    let targetIdx = -1;
    if (asset.targetSlide !== undefined && asset.targetSlide !== '' && asset.targetSlide !== 'auto') {
      const parsed = Number(asset.targetSlide);
      if (Number.isInteger(parsed) && parsed >= 0 && parsed < state.deck.length) targetIdx = parsed;
    }
    if (targetIdx < 0) {
      let bestIdx = -1;
      let bestScore = 0;
      state.deck.forEach((sl, sIdx) => {
        if (usedSlides.has(sIdx)) return;
        const sc = scoreAssetSlideMatch(asset, sl);
        if (sc > bestScore) { bestScore = sc; bestIdx = sIdx; }
      });
      if (bestIdx >= 0) targetIdx = bestIdx;
      else {
        const nextUnused = state.deck.findIndex((_s, sIdx) => sIdx > 0 && !usedSlides.has(sIdx));
        targetIdx = nextUnused >= 0 ? nextUnused : Math.min(index + 1, state.deck.length - 1);
      }
    }
    usedSlides.add(targetIdx);
    const slide = state.deck[targetIdx];
    if (!slide) return;
    slide.visual_data = asset.dataUrl;
    slide._userAssigned = true;
    const prevVis = typeof slide.visual === 'object' && slide.visual ? slide.visual : {};
    slide.visual = {
      ...prevVis,
      position: asset.position || (targetIdx === 0 ? 'cover' : prevVis.position || 'left'),
      fit: asset.fit || prevVis.fit || 'contain'
    };
    if (asset.position === 'full' && targetIdx > 0) slide.layout = 'full';
    else if (asset.position === 'right' && targetIdx > 0) slide.layout = 'image-right';
    else if (asset.position === 'left' && targetIdx > 0) slide.layout = 'image-left';
  });
}

function renderSelectedAssets() {
  const box = $('#selected-images');
  box.hidden = !state.assets.length;
  const slideOptions = `<option value="auto">تلقائي (مطابقة النص)</option>` +
    Array.from({ length: 20 }, (_, i) => `<option value="${i}">شريحة ${i + 1}${i === 0 ? ' (الغلاف)' : ''}</option>`).join('');
  box.innerHTML = state.assets.map((asset, index) => `
    <span class="asset-chip" data-asset-index="${index}">
      <img src="${esc(asset.dataUrl)}" alt="" />
      <span>${esc(asset.name)}</span>
      <select class="asset-chip-select" data-asset-prop="targetSlide" aria-label="الشريحة المستهدفة">${slideOptions}</select>
      <select class="asset-chip-select" data-asset-prop="position" aria-label="الموضع">
        <option value="left" ${asset.position === 'left' ? 'selected' : ''}>يسار</option>
        <option value="right" ${asset.position === 'right' ? 'selected' : ''}>يمين</option>
        <option value="full" ${asset.position === 'full' ? 'selected' : ''}>كاملة</option>
        <option value="cover" ${asset.position === 'cover' ? 'selected' : ''}>غلاف</option>
      </select>
      <select class="asset-chip-select" data-asset-prop="fit" aria-label="الملاءمة">
        <option value="contain" ${asset.fit === 'contain' ? 'selected' : ''}>احتواء</option>
        <option value="cover" ${asset.fit === 'cover' ? 'selected' : ''}>تغطية</option>
      </select>
      <button type="button" data-remove="${index}" aria-label="إزالة الصورة">×</button>
    </span>
  `).join('');
  state.assets.forEach((asset, index) => {
    const sel = box.querySelector(`[data-asset-index="${index}"] [data-asset-prop="targetSlide"]`);
    if (sel) sel.value = asset.targetSlide || 'auto';
  });
}

function renderVisualStatus(visualStatus, aiWarning) {
  const bar = $('#visual-status-bar');
  if (!bar) return;
  if (!visualStatus && !aiWarning) {
    bar.hidden = true;
    return;
  }
  const hasErrors = Boolean((visualStatus?.errors?.length) || (visualStatus?.failed > 0));
  bar.hidden = false;
  bar.classList.toggle('has-errors', hasErrors);
  const modeLabel = visualStatus?.mode === 'ai-images'
    ? 'صور ذكاء اصطناعي + SVG'
    : visualStatus?.mode === 'disabled'
      ? 'المرئيات متوقفة'
      : 'رسوم وأيقونات SVG فورية';
  const summary = visualStatus
    ? `<strong>حالة المرئيات والأيقونات:</strong> ${modeLabel} · مغطى: ${visualStatus.generated} من ${visualStatus.requested}${visualStatus.failed ? ` · تعذّر: ${visualStatus.failed}` : ''}`
    : '';
  const warnText = aiWarning ? `<small>${esc(aiWarning)}</small>` : '';
  const errHtml = visualStatus?.errors?.length
    ? `<div class="visual-status-errors">${visualStatus.errors.map(e => `• ${esc(e)}`).join('<br />')}</div>`
    : '';
  bar.innerHTML = `<div>${summary}</div>${warnText}${errHtml}`;
}

async function fetchJsonWithTimeout(url, options = {}, timeoutMs = 15000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const response = await fetch(url, { ...options, signal: controller.signal });
    const data = await response.json();
    return { response, data };
  } catch (err) {
    if (err && err.name === 'AbortError') {
      throw new Error('استغرق الطلب وقتًا أطول من المتوقع.');
    }
    throw err;
  } finally {
    clearTimeout(timer);
  }
}

function showExportReady(data, openModal = true) {
  if (!data?.pptx?.url) return;
  state.lastExport = { pptx: data.pptx, json: data.json };
  const pptxName = data.pptx.fileName || 'presentation.pptx';
  const jsonName = data.json?.fileName || 'presentation.json';

  const banner = $('#instant-pptx-banner');
  if (banner) {
    banner.hidden = false;
    $('#instant-pptx-title').textContent = `ملف PowerPoint جاهز: ${pptxName}`;
    $('#instant-pptx-meta').textContent = `${state.deck.length} شرائح · قالب ${templateName()} · قابل للتحرير في PowerPoint`;
    $('#instant-pptx-actions').innerHTML =
      `<a class="button button-dark" href="${esc(data.pptx.url)}" download="${esc(pptxName)}">تنزيل PowerPoint ↓</a>` +
      (data.json?.url ? `<a class="button button-outline" href="${esc(data.json.url)}" download="${esc(jsonName)}">ملف JSON</a>` : '') +
      `<button type="button" class="button button-outline" id="rebuild-pptx-btn">تحديث الملف بعد التعديل</button>`;
    $('#rebuild-pptx-btn')?.addEventListener('click', exportDeck);
  }

  $('#download-links').innerHTML =
    `<a class="download-link" href="${esc(data.pptx.url)}" download="${esc(pptxName)}"><span>تنزيل PowerPoint (${esc(pptxName)})</span><span>ملف PPTX ←</span></a>` +
    (data.json?.url ? `<a class="download-link" href="${esc(data.json.url)}" download="${esc(jsonName)}"><span>تنزيل هيكل الشرائح</span><span>ملف JSON ←</span></a>` : '');
  if (openModal) {
    $('#download-modal').hidden = false;
  }
}

async function generateExportData() {
  validateDeck();
  const { response, data } = await fetchJsonWithTimeout(
    '/api/export',
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        slides: state.deck,
        template: state.template,
        customTheme: state.template === 'custom' ? state.customTheme : undefined,
        assets: state.assets,
        autoVisuals: $('#auto-visuals').checked
      })
    },
    12000
  );
  if (!response.ok || !data.ok) throw Error(data.error || 'تعذّر تصدير العرض.');
  return data;
}

async function convert() {
  const button = $('#create-deck');
  const source = state.activeSource;
  if (source === 'pptx') {
    toast('لإنشاء عرض جديد اختر نص أو PDF أو HTML، أو استورد العرض المعروض في عارض PPTX.');
    return;
  }
  const targetSlides = Number($('#slide-target').value || 8);
  const fastMode = $('#fast-mode') ? $('#fast-mode').checked : true;
  const generateAiImages = $('#generate-ai-images') ? $('#generate-ai-images').checked : false;
  const payload = {
    sourceType: source,
    template: state.template,
    targetSlides,
    customTheme: state.template === 'custom' ? state.customTheme : undefined,
    autoVisuals: $('#auto-visuals').checked,
    fastMode,
    generateAiImages,
    autoExport: true,
    images: state.assets
  };
  if (source === 'text') payload.text = $('#source-text').value.trim();
  if (source === 'html') payload.html = $('#source-html').value.trim();
  if (source === 'pdf') payload.pdfBase64 = state.pdfData;
  if (source === 'text' && !payload.text) return toast('أضف نصًا لنحوّله إلى عرض.', true);
  if (source === 'html' && !payload.html) return toast('أضف كود HTML أولًا.', true);
  if (source === 'pdf' && !payload.pdfBase64) return toast('اختر ملف PDF أولًا.', true);

  button.disabled = true;
  button.innerHTML = '<span class="create-stars">✳</span> جارٍ التحويل وتجهيز PowerPoint…';
  try {
    const timeoutMs = source === 'pdf' || generateAiImages || !fastMode ? 25000 : 12000;
    const { response, data } = await fetchJsonWithTimeout(
      '/api/convert',
      { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) },
      timeoutMs
    );
    if (!response.ok || !data.ok) throw new Error(data.error || 'تعذّر إنشاء العرض.');
    state.deck = data.deck;
    state.template = data.template || state.template;
    state.visualStatus = data.visualStatus || null;
    state.aiWarning = data.aiWarning || '';
    if (data.customTheme) state.customTheme = data.customTheme;
    assignUserImages();
    state.current = 0;
    renderTemplatePicker();
    renderAll();
    renderVisualStatus(state.visualStatus, state.aiWarning);

    let exportPayload = data.pptx?.url ? data : null;
    if (!exportPayload) {
      try {
        exportPayload = await generateExportData();
      } catch {}
    }
    if (exportPayload) {
      showExportReady(exportPayload, true);
    }

    $('#workspace').scrollIntoView({ behavior: 'smooth', block: 'start' });
    const countNote = state.deck.length === targetSlides ? `اكتمل عرضك في ${state.deck.length} شرائح.` : `أُنشئت ${state.deck.length} من ${targetSlides} شرائح.`;
    toast(`${countNote} ملف PowerPoint جاهز للتنزيل الآن.`);
  } catch (error) {
    const raw = source === 'text' ? payload.text : source === 'html' ? htmlText(payload.html) : '';
    if (source !== 'pdf' && raw) {
      state.deck = makeFallback(raw, source, targetSlides);
      assignUserImages();
      state.current = 0;
      renderAll();
      renderVisualStatus(null, error.message || 'تم التحويل بالمنظم المحلي السريع.');
      try {
        const exportPayload = await generateExportData();
        showExportReady(exportPayload, true);
        toast(`تم إنشاء العرض (${state.deck.length} شرائح) وتجهيز ملف PowerPoint للتنزيل.`);
      } catch {
        toast(`أُنشئت مسودة من ${state.deck.length} شرائح — اضغط تنزيل PowerPoint للمحاولة مرة أخرى.`);
      }
      $('#workspace').scrollIntoView({ behavior: 'smooth', block: 'start' });
    } else {
      toast(error.message || 'تعذّر استخراج محتوى PDF.', true);
    }
  } finally {
    button.disabled = false;
    button.innerHTML = '<span class="create-stars">✳</span> أنشئ عرضي <span class="arrow">←</span>';
  }
}

function validateDeck(slidesToCheck = state.deck) {
  if (!Array.isArray(slidesToCheck) || !slidesToCheck.length) throw Error('أنشئ عرضًا قبل التصدير.');
  if (slidesToCheck.length > 30) throw Error('الحد الأقصى 30 شريحة.');
  slidesToCheck.forEach((slide, index) => {
    if (!slide || typeof slide.title !== 'string') throw Error(`عنوان الشريحة ${index + 1} غير صالح.`);
    if (slide.bullets && !Array.isArray(slide.bullets)) throw Error('قائمة النقاط غير صالحة.');
    if (slide.table && typeof slide.table !== 'object') throw Error(`بيانات الجدول في الشريحة ${index + 1} غير صالحة.`);
    if (slide.chart && typeof slide.chart !== 'object') throw Error(`بيانات الرسم البياني في الشريحة ${index + 1} غير صالحة.`);
  });
}

async function exportDeck() {
  const button = $('#export-top');
  const wsBtn = $('#export-workspace');
  button.disabled = true;
  if (wsBtn) wsBtn.disabled = true;
  try {
    const data = await generateExportData();
    showExportReady(data, true);
    toast('تم إنشاء ملف PowerPoint قابل للتحرير.');
  } catch (error) {
    toast(error.message || 'فشل تصدير العرض.', true);
  } finally {
    button.disabled = false;
    if (wsBtn) wsBtn.disabled = false;
  }
}

async function importTemplate(file, restoring = false) {
  if (!file) return;
  if (!/\.(pptx|potx)$/i.test(file.name)) {
    toast('اختر قالب PowerPoint بصيغة PPTX أو POTX.', true);
    $('#template-input').value = '';
    return;
  }
  if (file.size > 15 * 1024 * 1024) {
    toast('حجم القالب يجب ألا يتجاوز 15 ميغابايت.', true);
    $('#template-input').value = '';
    return;
  }
  const button = $('#template-input');
  if (!restoring) button.disabled = true;
  let fileCached = restoring;
  try {
    if (!restoring) { try { await storeUpload('template', file); fileCached = true; } catch {} }
    const dataUrl = await fileData(file);
    const base64 = String(dataUrl).split(',')[1];
    const response = await fetch('/api/theme', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ fileName: file.name, pptxBase64: base64 }) });
    const data = await response.json();
    if (!response.ok || !data.ok) throw new Error(data.error || 'تعذّر قراءة نسق القالب.');
    state.customTheme = data.theme;
    state.customTemplateFileName = file.name;
    let themeCached = false;
    try { localStorage.setItem('slideforge-custom-theme', JSON.stringify({ theme: data.theme, fileName: file.name })); themeCached = true; } catch {}
    if (themeCached) { try { await deleteStoredUpload('template'); fileCached = false; } catch {} }
    renderTemplatePicker();
    setTemplate('custom');
    const persistenceNote = themeCached ? '' : fileCached ? ' احتُفظ بملف القالب لاستعادته عند إعادة الفتح.' : ' سيبقى النسق لهذه الجلسة فقط لأن التخزين المحلي غير متاح.';
    toast(`تمت معاينة نسق «${data.theme.name}» وتطبيقه على شرائح العرض.${persistenceNote}`);
  } catch (error) {
    try { await deleteStoredUpload('template'); } catch {}
    toast(error.message || 'تعذّر فتح قالب PowerPoint.', true);
  } finally {
    if (!restoring) { button.disabled = false; button.value = ''; }
  }
}

async function removeCustomTemplate() {
  state.customTheme = null;
  state.customTemplateFileName = '';
  state.activeCanvaTemplate = null;
  try { localStorage.removeItem('slideforge-custom-theme'); localStorage.removeItem(CANVA_ACTIVE_KEY); } catch {}
  try { await deleteStoredUpload('template'); } catch {}
  $('#template-input').value = '';
  if (state.template === 'custom') state.template = 'azure';
  renderSelectedCanvaBar();
  renderCanvaGallery();
  renderTemplatePicker();
  setTemplate(state.template);
  toast('تمت إزالة القالب المخصص.');
}

function loadDemo() {
  state.deck = [
    { type: 'cover', title: 'مستقبل المدن الخضراء و Smart Cities', subtitle: 'رؤية عملية لحياة حضرية أكثر استدامة' },
    { layout: 'bullets', title: 'لماذا المدن الخضراء الآن؟', subtitle: 'فرصة للتغيير تبدأ اليوم', bullets: ['يعيش أكثر من 55% من سكان العالم في المدن.', 'تعتمد أنظمة IoT و AI على تحسين استهلاك الطاقة.', 'التصميم الذكي يجعل النمو أكثر صحة واستدامة.'], note: 'خلاصة: التحول الحضري الذكي يخفض الانبعاثات بنسبة 35%.' },
    { layout: 'table', title: 'مقارنة محاور التحول الحضري', subtitle: 'من الرؤية إلى أثر ملموس', table: { headers: ['المحور', 'التقنية الداعمة', 'الأثر المتوقع'], rows: [['طاقة نظيفة', 'Smart Grid', 'خفض الهدر 40%'], ['تنقّل ذكي', 'EV & Transit API', 'تقليل الازدحام'], ['مساحات خضراء', 'Green Mapping', 'تحسين جودة الهواء']] } },
    { layout: 'chart', title: 'مؤشرات الأثر المستهدف 2026', subtitle: 'قياس التقدم بالأرقام', chart: { type: 'bar', title: 'نسبة التحسن %', labels: ['الطاقة', 'النقل', 'التشجير', 'المياه'], values: [42, 35, 58, 49] } },
    { layout: 'code', title: 'نموذج API لقراءة بيانات الحساسات', subtitle: 'تكامل برمجي بلغة JSON / TypeScript', code: 'async function getCityMetrics(cityId: string) {\n  const res = await fetch(`/api/metrics/${cityId}`);\n  return await res.json(); // { energySaved: 42, aqi: 28 }\n}' }
  ];
  state.current = 0;
  setTemplate('coral');
  renderAll();
  $('#workspace').scrollIntoView({ behavior: 'smooth' });
  toast('تم تحميل نموذج عرض متكامل (نقاط + جدول + رسم بياني + كود).');
}

function activateSource(source) {
  state.activeSource = source;
  $$('.source-tab').forEach(tab => tab.classList.toggle('active', tab.dataset.source === source));
  $$('.source-panel').forEach(panel => panel.classList.toggle('active', panel.dataset.panel === source));
}

async function restoreUploadedState() {
  try {
    const savedCanva = JSON.parse(localStorage.getItem(CANVA_ACTIVE_KEY) || 'null');
    if (savedCanva && savedCanva.id) {
      state.activeCanvaTemplate = savedCanva;
      $('#export-canva').hidden = false;
    }
  } catch {}
  try {
    const saved = JSON.parse(localStorage.getItem('slideforge-custom-theme') || 'null');
    const theme = saved?.theme;
    const validColors = ['bg', 'ink', 'accent', 'soft'].every(key => /^[0-9a-f]{6}$/i.test(theme?.[key] || ''));
    if (validColors && ['name', 'headFont', 'bodyFont', 'latinFont'].every(key => typeof theme[key] === 'string')) {
      state.customTheme = theme;
      state.customTemplateFileName = String(saved.fileName || 'قالب مخصص').slice(0, 160);
    }
  } catch {}
  let choice = 'azure';
  try { choice = localStorage.getItem('slideforge-template-choice') || 'azure'; } catch {}
  state.template = choice === 'custom' && state.customTheme ? 'custom' : (defaultThemes[choice] ? choice : 'azure');
  renderTemplatePicker();
  renderSelectedCanvaBar();
  $('#template-badge').textContent = `قالب ${templateName()}`;
  renderCanvas();
  try {
    const pdfExpected = localStorage.getItem('slideforge-pdf-present') === '1';
    const pdf = await readStoredUpload('pdf');
    if (pdf?.blob) {
      state.pdfData = await fileData(pdf.blob);
      state.pdfFileName = pdf.name || 'ملف PDF';
      $('#pdf-file-name').textContent = `${state.pdfFileName} · ${(Number(pdf.size || pdf.blob.size) / 1024 / 1024).toFixed(1)} MB`;
      $('#clear-pdf').hidden = false;
      activateSource('pdf');
    } else if (pdfExpected) {
      localStorage.removeItem('slideforge-pdf-present');
      toast('لم نستطع استعادة ملف PDF المحفوظ. اختره من جديد.', true);
    }
  } catch {
    try { if (localStorage.getItem('slideforge-pdf-present') === '1') toast('تعذرت استعادة ملف PDF من التخزين المحلي. اختره من جديد.', true); } catch {}
  }
  try {
    const pending = await readStoredUpload('template');
    if (pending?.blob) await importTemplate(new File([pending.blob], pending.name || 'قالب.pptx', { type: pending.type || 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }), true);
  } catch { toast('تعذرت استعادة القالب المحلي. أعد اختيار ملف PPTX أو POTX.', true); }
}

// ---------- PPTX Viewer (/api/view-pptx) ----------
function renderPptxViewer() {
  const view = state.pptxView;
  const stage = $('#pptx-viewer-stage');
  if (!view || !Array.isArray(view.slides) || !view.slides.length) {
    stage.hidden = true;
    return;
  }
  stage.hidden = false;
  $('#pptx-viewer-title').textContent = view.fileName || 'معاينة PowerPoint';
  $('#pptx-viewer-meta').textContent = `${view.slideCount} شرائح · ${view.slideWidth}×${view.slideHeight} إنش`;
  $('#pptx-viewer-thumbs').innerHTML = view.slides.map((s, idx) =>
    `<button type="button" class="pptx-vthumb ${idx === state.pptxViewIndex ? 'active' : ''}" data-vslide="${idx}"><b>${String(idx + 1).padStart(2, '0')}</b><span>${esc(s.title || `شريحة ${idx + 1}`)}</span></button>`
  ).join('');

  const cur = view.slides[state.pptxViewIndex] || view.slides[0];
  const textsHtml = (cur.texts || []).map(box =>
    `<div class="pptx-vbox" style="left:${box.x}%;top:${box.y}%;width:${box.w}%;height:${box.h}%">${(box.paragraphs || []).map(p =>
      `<div dir="${p.dir}" style="text-align:${p.dir === 'rtl' ? 'right' : 'left'};font-weight:${p.bold ? 700 : 400};font-size:${Math.max(7, Math.min(18, Math.round((p.fontSize || 12) * 0.55)))}px;color:${esc(p.color || '#19261F')}">${esc(p.text)}</div>`
    ).join('')}</div>`
  ).join('');
  const imgsHtml = (cur.images || []).map(img =>
    `<img class="pptx-vimg" src="${esc(img.dataUrl)}" alt="" style="left:${img.x}%;top:${img.y}%;width:${img.w}%;height:${img.h}%" />`
  ).join('');
  const tablesHtml = (cur.tables || []).map(tbl =>
    `<div class="pptx-vtbl-wrap" style="left:${tbl.x}%;top:${tbl.y}%;width:${tbl.w}%;height:${tbl.h}%"><table class="pptx-vtbl">${(tbl.rows || []).map(row =>
      `<tr>${row.map(c => `<td dir="${c.dir}" style="text-align:${c.dir === 'rtl' ? 'right' : 'left'}">${esc(c.text)}</td>`).join('')}</tr>`
    ).join('')}</table></div>`
  ).join('');

  $('#pptx-viewer-canvas-wrap').innerHTML = `<div class="pptx-vslide" style="background:${esc(cur.background || '#FFFFFF')}">${imgsHtml}${tablesHtml}${textsHtml}</div>`;
}

async function uploadPptxForView(file) {
  if (!file) return;
  if (!/\.(pptx|potx)$/i.test(file.name)) return toast('اختر ملف PPTX أو POTX.', true);
  if (file.size > 25 * 1024 * 1024) return toast('الحد الأقصى لعارض PPTX هو 25 ميغابايت.', true);
  $('#pptx-view-file-name').textContent = `جارٍ تحليل ${file.name}…`;
  try {
    const dataUrl = await fileData(file);
    const res = await fetch('/api/view-pptx', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ fileName: file.name, pptxBase64: dataUrl })
    });
    const d = await res.json();
    if (!res.ok || !d.ok) throw new Error(d.error || 'تعذّر قراءة ملف PPTX.');
    state.pptxView = d;
    state.pptxViewIndex = 0;
    $('#pptx-view-file-name').textContent = `${file.name} · ${d.slideCount} شرائح`;
    renderPptxViewer();
    toast(`تم فتح «${file.name}» (${d.slideCount} شرائح).`);
  } catch (err) {
    $('#pptx-view-file-name').textContent = 'PPTX أو POTX حتى 25 ميغابايت';
    toast(err.message || 'تعذّر استعراض ملف PPTX.', true);
  } finally {
    $('#pptx-view-input').value = '';
  }
}

// ---------- Educational Services Canva Hub Logic ----------
function buildLocalCanvaSvg(t) {
  const c = t?.colors || {};
  const p = c.primary || '#0f4c5c';
  const s = c.secondary || '#09323d';
  const a = c.accent || '#c89b3c';
  const bg = c.bg || '#f8fafc';
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 240"><rect width="400" height="240" fill="${bg}"/><rect x="14" y="14" width="372" height="212" rx="10" fill="none" stroke="${p}" stroke-width="3"/><rect x="28" y="26" width="344" height="52" rx="9" fill="${p}"/><circle cx="58" cy="52" r="13" fill="${a}"/><rect x="38" y="96" width="324" height="13" rx="4" fill="${s}" opacity="0.18"/><rect x="38" y="120" width="240" height="11" rx="4" fill="${p}" opacity="0.14"/></svg>`;
  return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
}

function getSafeCanvaThumb(t) {
  if (!t) return '';
  if (t.safe_preview_data_url && /^data:image\/(jpeg|jpg|png|webp|gif)/i.test(t.safe_preview_data_url)) return t.safe_preview_data_url;
  if (t.thumb_url) return t.thumb_url;
  if (t.preview_image && /^https?:\/\//i.test(t.preview_image)) {
    const tidPart = t.id ? `&tid=${encodeURIComponent(t.id)}` : '';
    return `/api/edu/canva/proxy_img?url=${encodeURIComponent(t.preview_image)}${tidPart}`;
  }
  if (t.id) return `/api/edu/canva/thumb/${encodeURIComponent(t.id)}`;
  return t.fallback_preview_data_url || buildLocalCanvaSvg(t);
}

function cleanHexNoHash(hex, fallback) {
  const m = String(hex || '').replace('#', '').trim();
  return /^[0-9a-f]{6}$/i.test(m) ? m.toUpperCase() : fallback;
}

function blendHex(hexA, hexB, ratio = 0.72) {
  const a = cleanHexNoHash(hexA, '2F80ED').match(/.{2}/g).map(x => parseInt(x, 16));
  const b = cleanHexNoHash(hexB, 'F8FAFC').match(/.{2}/g).map(x => parseInt(x, 16));
  return a.map((v, i) => Math.round(v * (1 - ratio) + b[i] * ratio).toString(16).padStart(2, '0')).join('').toUpperCase();
}

function applyCanvaTemplate(tpl) {
  if (!tpl) return;
  const c = tpl.colors || {};
  const bg = cleanHexNoHash(c.bg || c.card_bg, 'F8FAFC');
  const accent = cleanHexNoHash(c.primary || c.accent, '0F766E');
  const ink = cleanHexNoHash(c.text_dark || c.secondary, '183451');
  const soft = blendHex(c.secondary || accent, bg, 0.78);
  const headFont = String(tpl.heading_font || tpl.font_family || tpl.font_name || 'Cairo').trim();
  const bodyFont = String(tpl.font_family || tpl.font_name || 'IBM Plex Sans Arabic').trim();

  state.customTheme = {
    name: String(tpl.name || 'قالب كانفا').slice(0, 60),
    bg,
    ink,
    accent,
    soft,
    headFont,
    bodyFont,
    latinFont: 'Inter'
  };
  state.customTemplateFileName = `Canva: ${state.customTheme.name}`;
  state.activeCanvaTemplate = tpl;
  try {
    localStorage.setItem('slideforge-custom-theme', JSON.stringify({ theme: state.customTheme, fileName: state.customTemplateFileName }));
    localStorage.setItem(CANVA_ACTIVE_KEY, JSON.stringify(tpl));
  } catch {}
  renderTemplatePicker();
  setTemplate('custom');
  renderSelectedCanvaBar();
  renderCanvaGallery();
  $('#export-canva').hidden = false;
  toast(`تم تطبيق قالب كانفا «${state.customTheme.name}» على العرض فورًا.`);
}

function renderSelectedCanvaBar() {
  const box = $('#canva-selected');
  const tpl = state.activeCanvaTemplate;
  if (!tpl) {
    box.hidden = true;
    $('#export-canva').hidden = true;
    return;
  }
  const c = tpl.colors || {};
  const thumb = getSafeCanvaThumb(tpl);
  const fb = tpl.fallback_preview_data_url || buildLocalCanvaSvg(tpl);
  box.hidden = false;
  box.innerHTML = `<img src="${esc(thumb)}" data-fb="${esc(fb)}" onerror="if(this.dataset.fb&&this.src!==this.dataset.fb)this.src=this.dataset.fb;" alt="" /><div><strong>القالب المطبق: ${esc(tpl.name)}</strong><div class="canva-dots"><i style="background:${esc(c.primary || '#0f766e')}"></i><i style="background:${esc(c.secondary || '#09323d')}"></i><i style="background:${esc(c.accent || '#c89b3c')}"></i><i style="background:${esc(c.bg || '#f8fafc')}"></i></div></div><div class="canva-sel-actions">${tpl.canva_url ? `<a href="${esc(tpl.canva_url)}" target="_blank" rel="noopener noreferrer">فتح في كانفا ↗</a>` : ''}<button type="button" id="canva-reapply-btn">إعادة التطبيق</button><button type="button" class="danger" id="canva-unapply-btn">إلغاء القالب</button></div>`;
  $('#canva-reapply-btn')?.addEventListener('click', () => applyCanvaTemplate(tpl));
  $('#canva-unapply-btn')?.addEventListener('click', () => removeCustomTemplate());
  $('#export-canva').hidden = false;
}

function getFilteredCanvaTemplates() {
  const q = ($('#canva-search').value || '').trim().toLowerCase();
  const cat = state.canvaCategory || 'all';
  return state.canvaTemplates.filter(t => {
    if (cat !== 'all' && cat !== 'الكل') {
      if (cat === 'تصاميمي المجلوبة') {
        const isMine = (t.category && t.category.includes('تصاميمي')) || (t.source && /(مستورد|المتصل|مرفوع|Connect)/i.test(t.source));
        if (!isMine) return false;
      } else if (cat === 'عرض تقديمي') {
        if (!((t.category || '').includes('عرض') || (t.badge_text || '').includes('عرض') || (t.source || '').includes('Studio') || (t.id || '').startsWith('canva_exec') || (t.id || '').startsWith('canva_'))) {
          // include presentation or matching category
          if (!(t.category || '').includes(cat)) return false;
        }
      } else if (t.category !== cat && !(t.category || '').includes(cat)) {
        return false;
      }
    }
    if (q) {
      const hay = `${t.name || ''} ${t.category || ''} ${t.description || ''} ${t.badge_text || ''} ${t.source || ''}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function renderCanvaGallery() {
  const gallery = $('#canva-gallery');
  const list = getFilteredCanvaTemplates();
  if (!list.length) {
    gallery.innerHTML = '<p class="canva-empty">لا توجد قوالب مطابقة للتصنيف أو البحث الحالي.</p>';
    return;
  }
  gallery.innerHTML = list.map(t => {
    const c = t.colors || {};
    const thumb = getSafeCanvaThumb(t);
    const fb = t.fallback_preview_data_url || buildLocalCanvaSvg(t);
    const applied = state.activeCanvaTemplate?.id === t.id;
    return `<button type="button" class="canva-template-card ${applied ? 'applied' : ''}" data-canva-id="${esc(t.id)}"><img src="${esc(thumb)}" data-fb="${esc(fb)}" loading="lazy" decoding="async" onerror="if(this.dataset.fb&&this.src!==this.dataset.fb)this.src=this.dataset.fb;" alt="" /><strong>${esc(t.name)}</strong><small>${esc(t.category || 'Canva')}</small><div class="canva-dots"><i style="background:${esc(c.primary || '#0f766e')}"></i><i style="background:${esc(c.secondary || '#09323d')}"></i><i style="background:${esc(c.accent || '#c89b3c')}"></i></div><span class="canva-apply-badge">${applied ? '✓ مطبّق حاليًا' : 'تطبيق القالب'}</span></button>`;
  }).join('');
}

async function loadCanvaCatalog(forceLive = false, extraBody = {}) {
  const statusEl = $('#canva-status');
  if (!forceLive && !state.canvaTemplates.length) {
    try {
      const cached = JSON.parse(localStorage.getItem(CANVA_CATALOG_CACHE_KEY) || 'null');
      if (cached && Array.isArray(cached.templates) && cached.templates.length) {
        state.canvaTemplates = cached.templates;
        renderCanvaGallery();
        statusEl.textContent = `⚡ تم عرض ${state.canvaTemplates.length} قالب كانفا فورًا — جارٍ التحديث…`;
      }
    } catch {}
  } else if (forceLive) {
    statusEl.textContent = '⏳ جارٍ جلب ومزامنة قوالب كانفا الحقيقية…';
  }

  try {
    const q = ($('#canva-search').value || '').trim();
    const { response: res, data: d } = await fetchJsonWithTimeout(
      '/api/edu/canva/browse',
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          q,
          query: q,
          category: forceLive ? state.canvaCategory : 'all',
          source: forceLive ? 'live' : 'cached',
          include_studio: true,
          ...extraBody
        })
      },
      10000
    );
    if (!res.ok || d.error) throw new Error(d.error || 'تعذّر جلب قوالب كانفا.');
    const fetchedArr = Array.isArray(d.fetched) ? d.fetched : [];
    const map = new Map();
    [...(Array.isArray(d.templates) ? d.templates : []), ...fetchedArr].forEach(item => {
      if (item && item.id && !map.has(item.id)) map.set(item.id, item);
    });
    state.canvaTemplates = Array.from(map.values());
    if (!q && (!forceLive || state.canvaCategory === 'all')) {
      try {
        const slim = state.canvaTemplates.slice(0, 45).map(item => ({
          ...item,
          safe_preview_data_url: item.safe_preview_data_url && /^data:image\/(jpeg|jpg|png|webp|gif)/i.test(item.safe_preview_data_url) ? item.safe_preview_data_url : '',
          fallback_preview_data_url: ''
        }));
        localStorage.setItem(CANVA_CATALOG_CACHE_KEY, JSON.stringify({ ts: Date.now(), templates: slim }));
      } catch {}
    }
    renderCanvaGallery();
    if (d.imported_template && d.imported_template.id) {
      applyCanvaTemplate(d.imported_template);
    }
    if (d.api_error) {
      statusEl.textContent = `⚠️ تم عرض ${state.canvaTemplates.length} قالب — ${d.api_error}`;
    } else {
      const extra = d.live_count ? ` (بينها ${d.live_count} مجلوب من حسابك)` : '';
      statusEl.textContent = `✅ جاهز: ${state.canvaTemplates.length} قالب كانفا متاح للمعاينة والتطبيق الفوري${extra}`;
    }
  } catch (err) {
    if (!state.canvaTemplates.length) {
      $('#canva-gallery').innerHTML = `<p class="canva-empty">${esc(err.message || 'تعذّر جلب قوالب كانفا.')}</p>`;
    }
    statusEl.textContent = `⚠️ ${err.message || 'تعذّر التحديث من الخادم'}`;
  }
}

async function importCanvaUrl() {
  const url = ($('#canva-url-input').value || '').trim();
  if (!url) return toast('الصق رابط تصميم أو قالب كانفا أولًا.', true);
  $('#canva-status').textContent = '⏳ جارٍ جلب القالب من رابط كانفا…';
  try {
    const res = await fetch('/api/edu/canva/import_urls', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ urls: url, category: 'تصاميمي المجلوبة' })
    });
    const d = await res.json();
    if (!res.ok || (!d.success && !Array.isArray(d.templates))) throw new Error(d.error || 'تعذّر جلب رابط كانفا.');
    $('#canva-url-input').value = '';
    const added = (d.templates && d.templates[0]) || d.template;
    await loadCanvaCatalog(false);
    if (added) applyCanvaTemplate(added);
    toast('تم جلب قالب كانفا من الرابط وتطبيقه.');
  } catch (err) {
    toast(err.message || 'فشل جلب الرابط.', true);
  }
}

async function importCanvaFile(file) {
  if (!file) return;
  $('#canva-status').textContent = '⏳ جارٍ استيراد ملف كانفا…';
  try {
    if (/\.(pptx|potx)$/i.test(file.name)) {
      await importTemplate(file, false);
    }
    const fd = new FormData();
    fd.append('file', file);
    fd.append('category', 'تصاميمي المجلوبة');
    const res = await fetch('/api/edu/canva/import_file', { method: 'POST', body: fd });
    const d = await res.json();
    if (!res.ok || !d.success) throw new Error(d.error || 'تعذّر استيراد ملف كانفا.');
    await loadCanvaCatalog(false);
    if (d.template && !/\.(pptx|potx)$/i.test(file.name)) applyCanvaTemplate(d.template);
    toast(`تم استيراد ملف كانفا «${file.name}» بنجاح.`);
  } catch (err) {
    toast(err.message || 'فشل استيراد ملف كانفا.', true);
  } finally {
    $('#canva-file-input').value = '';
  }
}

async function syncCanvaToken() {
  const token = ($('#canva-token-input').value || '').trim();
  if (!token) return toast('أدخل Canva API Token أولًا.', true);
  await loadCanvaCatalog(true, { access_token: token, canva_token: token });
}

// ---------- JSON Modal & Mixed-Direction/Visual Lab ----------
function openJsonModal() {
  const payload = {
    title: state.deck[0]?.title || 'عرض جديد',
    template: state.template,
    slides: state.deck
  };
  $('#json-editor').value = JSON.stringify(payload, null, 2);
  $('#json-modal').hidden = false;
}

function updateDirectionLab() {
  const txt = $('#direction-input').value || '';
  const runs = splitMixedText(txt);
  const dom = direction(txt);
  $('#runs-output').innerHTML = `<span class="run-pill">الاتجاه السائد: <b>${dom.toUpperCase()}</b></span>` +
    runs.map(r => `<span class="run-pill ${r.lang}"><b>${r.lang.toUpperCase()}:</b> ${esc(r.text)}</span>`).join('');
}

function updateVisualLab() {
  const txt = $('#visual-input').value || '';
  const cat = chooseVisualCategory({ title: txt, bullets: [txt] });
  const iconHtml = cat.iconUri
    ? `<img src="${esc(cat.iconUri)}" alt="" style="width:22px;height:22px;vertical-align:middle" />`
    : `<span style="font-size:18px">${esc(cat.symbol)}</span>`;
  $('#visual-test-output').innerHTML = `${iconHtml}<strong>التصنيف المكتشف: ${esc(cat.label)}</strong><small style="color:#6c7a71">(${esc(cat.key)} · ${esc(cat.symbol)})</small>`;
}

// ---------- Event Bindings ----------
$$('.source-tab').forEach(button => button.addEventListener('click', () => activateSource(button.dataset.source)));
$('#template-options').addEventListener('click', event => {
  const button = event.target.closest('[data-template]');
  if (button) setTemplate(button.dataset.template);
});
$('#template-input').addEventListener('change', event => importTemplate(event.target.files?.[0]));
$('#remove-template').addEventListener('click', removeCustomTemplate);
$('#create-deck').addEventListener('click', convert);
$('#export-top').addEventListener('click', exportDeck);
$('#export-workspace').addEventListener('click', exportDeck);
$('#export-canva').addEventListener('click', exportDeck);
$('#load-demo').addEventListener('click', loadDemo);

$('#add-slide').addEventListener('click', () => {
  state.deck.push({ layout: 'bullets', title: 'شريحة جديدة', subtitle: '', bullets: ['أضف فكرتك هنا'] });
  state.current = state.deck.length - 1;
  renderAll();
});

document.querySelector('.quick-insert-bar').addEventListener('click', event => {
  const btn = event.target.closest('[data-quick-layout]');
  if (!btn) return;
  const l = btn.dataset.quickLayout;
  let newSlide;
  if (l === 'table') {
    newSlide = { layout: 'table', title: 'جدول مقارنة', subtitle: 'عرض منظم للبيانات', table: { headers: ['المعيار', 'القيمة', 'الملاحظات'], rows: [['البند الأول', '85%', 'ممتاز'], ['البند الثاني', '92%', 'مستمر']] } };
  } else if (l === 'code') {
    newSlide = { layout: 'code', title: 'نموذج الكود البرمجي', subtitle: 'كتلة LTR منسّقة', code: 'function buildPresentation(title: string) {\n  return { title, rtl: true };\n}' };
  } else if (l === 'chart') {
    newSlide = { layout: 'chart', title: 'رسم بياني للمؤشرات', subtitle: 'تحليل مرئي للأداء', chart: { type: 'bar', title: 'النتائج الربعية', labels: ['Q1', 'Q2', 'Q3', 'Q4'], values: [30, 52, 74, 95] } };
  } else {
    newSlide = { layout: 'bullets', title: 'شريحة نقاط جديدة', subtitle: '', bullets: ['النقطة الأولى', 'النقطة الثانية'] };
  }
  state.deck.push(newSlide);
  state.current = state.deck.length - 1;
  renderAll();
  toast('تمت إضافة الشريحة الجديدة.');
});

$('#delete-slide').addEventListener('click', () => {
  if (state.deck.length < 2) return;
  state.deck.splice(state.current, 1);
  state.current = Math.max(0, state.current - 1);
  renderAll();
});
$('#prev-slide').addEventListener('click', () => { if (state.deck.length) { state.current = Math.max(0, state.current - 1); renderAll(); } });
$('#next-slide').addEventListener('click', () => { if (state.deck.length) { state.current = Math.min(state.deck.length - 1, state.current + 1); renderAll(); } });
$('#slides-list').addEventListener('click', event => {
  const button = event.target.closest('[data-slide]');
  if (button) { state.current = Number(button.dataset.slide); renderAll(); }
});

$('#inspector-form').addEventListener('input', event => {
  const field = event.target.dataset.field;
  const slide = state.deck[state.current];
  if (!field || !slide) return;
  if (field === 'bullets') {
    slide.bullets = event.target.value.split('\n').filter(item => item.trim());
  } else if (field === 'tableHeaders') {
    slide.table = slide.table || { headers: [], rows: [] };
    slide.table.headers = event.target.value.split('|').map(x => x.trim());
  } else if (field === 'tableRows') {
    slide.table = slide.table || { headers: [], rows: [] };
    slide.table.rows = event.target.value.split('\n').filter(r => r.trim()).map(r => r.split('|').map(c => c.trim()));
  } else if (field === 'chartTitle') {
    slide.chart = slide.chart || { type: 'bar', labels: [], values: [] };
    slide.chart.title = event.target.value;
  } else if (field === 'chartLabels') {
    slide.chart = slide.chart || { type: 'bar', labels: [], values: [] };
    slide.chart.labels = event.target.value.split(/[,،]/).map(x => x.trim()).filter(Boolean);
  } else if (field === 'chartValues') {
    slide.chart = slide.chart || { type: 'bar', labels: [], values: [] };
    slide.chart.values = event.target.value.split(/[,،]/).map(x => Number(x.trim()) || 0);
  } else {
    slide[field] = event.target.value;
  }
  renderCanvas(true);
});

$('#inspector-form').addEventListener('change', event => {
  const field = event.target.dataset.field;
  const slide = state.deck[state.current];
  if (!field || !slide) return;
  if (field === 'layout') {
    slide.layout = event.target.value;
    if (slide.layout === 'table' && !slide.table) slide.table = { headers: ['البند', 'التفاصيل'], rows: [['عنصر 1', 'قيمة 1']] };
    if (slide.layout === 'code' && !slide.code) slide.code = '// Example code\nconsole.log("Hello Slides");';
    if (slide.layout === 'chart' && !slide.chart) slide.chart = { type: 'bar', title: 'بيانات العرض', labels: ['A', 'B', 'C'], values: [40, 65, 90] };
    if (slide.layout === 'image-left') { slide.visual = typeof slide.visual === 'object' && slide.visual ? slide.visual : {}; slide.visual.position = 'left'; }
    if (slide.layout === 'image-right') { slide.visual = typeof slide.visual === 'object' && slide.visual ? slide.visual : {}; slide.visual.position = 'right'; }
    if (slide.layout === 'full') { slide.visual = typeof slide.visual === 'object' && slide.visual ? slide.visual : {}; slide.visual.position = 'full'; }
    renderAll();
  } else if (field === 'chartType') {
    slide.chart = slide.chart || { type: 'bar', labels: ['A', 'B'], values: [40, 70] };
    slide.chart.type = event.target.value;
    renderCanvas(true);
  } else if (field === 'visualType') {
    slide.visual = typeof slide.visual === 'object' && slide.visual ? slide.visual : {};
    slide.visual.type = event.target.value;
    slide.visualIntent = event.target.value;
    renderCanvas(true);
  } else if (field === 'visualPosition') {
    slide.visual = typeof slide.visual === 'object' && slide.visual ? slide.visual : {};
    slide.visual.position = event.target.value;
    if (state.current > 0) {
      if (event.target.value === 'full') slide.layout = 'full';
      else if (event.target.value === 'right') slide.layout = 'image-right';
      else if (event.target.value === 'left') slide.layout = 'image-left';
    }
    renderCanvas(true);
  } else if (field === 'visualFit') {
    slide.visual = typeof slide.visual === 'object' && slide.visual ? slide.visual : {};
    slide.visual.fit = event.target.value;
    renderCanvas(true);
  } else if (field === 'iconName') {
    const design = getDesign();
    const meta = design ? design.detectVisualAndIcon(slide, state.current, activeTheme()) : { icon: { color: activeTheme().accent } };
    slide.icon = { name: event.target.value, color: slide.icon?.color || meta.icon.color };
    renderCanvas(true);
  }
});

$('#pdf-input').addEventListener('change', async event => {
  const file = event.target.files?.[0];
  if (!file) return;
  if (file.size > 15 * 1024 * 1024) {
    toast('حجم PDF يجب ألا يتجاوز 15 ميغابايت.', true);
    event.target.value = '';
    return;
  }
  try {
    let fileCached = false;
    try { await storeUpload('pdf', file); fileCached = true; try { localStorage.setItem('slideforge-pdf-present', '1'); } catch {} } catch {}
    state.pdfData = await fileData(file);
    state.pdfFileName = file.name;
    $('#pdf-file-name').textContent = `${file.name} · ${(file.size / 1024 / 1024).toFixed(1)} MB`;
    $('#clear-pdf').hidden = false;
    activateSource('pdf');
    toast(fileCached ? 'تم حفظ ملف PDF محليًا.' : 'تم تحميل PDF لهذه الجلسة.');
  } catch { toast('تعذّر قراءة ملف PDF.', true); }
});
$('#clear-pdf').addEventListener('click', async () => {
  state.pdfData = ''; state.pdfFileName = ''; $('#pdf-input').value = '';
  $('#pdf-file-name').textContent = 'PDF حتى 15 ميغابايت'; $('#clear-pdf').hidden = true;
  try { localStorage.removeItem('slideforge-pdf-present'); await deleteStoredUpload('pdf'); } catch {}
  toast('تمت إزالة ملف PDF.');
});

$('#pptx-view-input').addEventListener('change', e => uploadPptxForView(e.target.files?.[0]));
$('#pptx-viewer-thumbs').addEventListener('click', e => {
  const btn = e.target.closest('[data-vslide]');
  if (btn) { state.pptxViewIndex = Number(btn.dataset.vslide); renderPptxViewer(); }
});
$('#pptx-viewer-close').addEventListener('click', () => {
  state.pptxView = null;
  $('#pptx-view-file-name').textContent = 'PPTX أو POTX حتى 25 ميغابايت';
  renderPptxViewer();
});
$('#pptx-import-to-editor').addEventListener('click', () => {
  if (!state.pptxView?.slides?.length) return;
  state.deck = state.pptxView.slides.slice(0, 30).map((s, idx) => {
    const firstTbl = s.tables?.[0];
    if (firstTbl && firstTbl.rows?.length) {
      return {
        layout: 'table',
        title: s.title || `شريحة ${idx + 1}`,
        subtitle: '',
        table: {
          headers: firstTbl.rows[0].map(c => c.text),
          rows: firstTbl.rows.slice(1).map(r => r.map(c => c.text))
        }
      };
    }
    return {
      ...(idx === 0 ? { type: 'cover' } : { layout: 'bullets' }),
      title: s.title || `شريحة ${idx + 1}`,
      subtitle: idx === 0 ? (s.bullets?.[0] || '') : '',
      bullets: idx === 0 ? [] : (s.bullets || []),
      ...(s.images?.[0]?.dataUrl ? { visual_data: s.images[0].dataUrl } : {})
    };
  });
  state.current = 0;
  renderAll();
  $('#workspace').scrollIntoView({ behavior: 'smooth' });
  toast('تم استيراد شرائح PPTX إلى مساحة التحرير.');
});

$('#image-input').addEventListener('change', async event => {
  const files = [...(event.target.files || [])].slice(0, 10);
  for (const file of files) {
    if (!file.type.startsWith('image/')) continue;
    if (file.size > 2 * 1024 * 1024) { toast(`الصورة ${file.name} أكبر من 2 ميغابايت.`, true); continue; }
    state.assets.push({ name: file.name, dataUrl: await imageData(file), targetSlide: 'auto', position: 'left', fit: 'contain' });
  }
  state.assets = state.assets.slice(0, 10);
  renderSelectedAssets();
  assignUserImages();
  if (state.deck.length) renderAll();
  event.target.value = '';
});
$('#selected-images').addEventListener('change', event => {
  const chip = event.target.closest('[data-asset-index]');
  const prop = event.target.dataset.assetProp;
  if (!chip || !prop) return;
  const idx = Number(chip.dataset.assetIndex);
  if (state.assets[idx]) {
    state.assets[idx][prop] = event.target.value;
    assignUserImages();
    if (state.deck.length) renderAll();
  }
});
$('#selected-images').addEventListener('click', event => {
  const button = event.target.closest('[data-remove]');
  if (!button) return;
  state.assets.splice(Number(button.dataset.remove), 1);
  $('#image-input').value = '';
  renderSelectedAssets();
  assignUserImages();
  if (state.deck.length) renderAll();
});

$('#close-download').addEventListener('click', () => { $('#download-modal').hidden = true; });
$('#download-modal').addEventListener('click', event => { if (event.target.id === 'download-modal') event.currentTarget.hidden = true; });

$('#open-json-modal').addEventListener('click', openJsonModal);
$('#close-json-modal').addEventListener('click', () => { $('#json-modal').hidden = true; });
$('#json-modal').addEventListener('click', e => { if (e.target.id === 'json-modal') e.currentTarget.hidden = true; });
$('#format-json').addEventListener('click', () => {
  try {
    const parsed = JSON.parse($('#json-editor').value);
    $('#json-editor').value = JSON.stringify(parsed, null, 2);
    toast('تم تنسيق JSON.');
  } catch (err) { toast(`خطأ في صيغة JSON: ${err.message}`, true); }
});
$('#copy-json').addEventListener('click', async () => {
  try { await navigator.clipboard.writeText($('#json-editor').value); toast('تم نسخ JSON.'); } catch { toast('تعذّر النسخ.', true); }
});
$('#load-sample-json').addEventListener('click', async () => {
  try {
    const res = await fetch('/api/sample');
    const data = await res.json();
    $('#json-editor').value = JSON.stringify(data, null, 2);
    toast('تم تحميل النموذج الجاهز.');
  } catch { toast('تعذّر جلب النموذج.', true); }
});
$('#apply-json').addEventListener('click', () => {
  try {
    const parsed = JSON.parse($('#json-editor').value);
    const slides = Array.isArray(parsed) ? parsed : parsed?.slides;
    validateDeck(slides);
    state.deck = slides;
    if (parsed?.template && defaultThemes[parsed.template]) setTemplate(parsed.template);
    state.current = 0;
    renderAll();
    $('#json-modal').hidden = true;
    toast('تم تطبيق هيكل JSON على العرض.');
  } catch (err) { toast(err.message || 'تعذّر تطبيق JSON.', true); }
});

$('#open-tools-modal').addEventListener('click', () => {
  updateDirectionLab();
  updateVisualLab();
  $('#tools-modal').hidden = false;
});
$('#close-tools-modal').addEventListener('click', () => { $('#tools-modal').hidden = true; });
$('#tools-modal').addEventListener('click', e => { if (e.target.id === 'tools-modal') e.currentTarget.hidden = true; });
$('#direction-input').addEventListener('input', updateDirectionLab);
$('#visual-input').addEventListener('input', updateVisualLab);

$('#source-text').addEventListener('input', event => { $('#text-count').textContent = `${event.target.value.trim() ? event.target.value.trim().split(/\s+/).length : 0} كلمة`; });
$('#auto-visuals').addEventListener('change', renderCanvas);
document.addEventListener('keydown', event => {
  if (event.key === 'Escape') {
    $('#download-modal').hidden = true;
    $('#json-modal').hidden = true;
    $('#tools-modal').hidden = true;
  }
});

// Canva Event Bindings (Educational Services Hub Logic)
$('#canva-refresh').addEventListener('click', () => loadCanvaCatalog(true));
$('#canva-search-button').addEventListener('click', () => { renderCanvaGallery(); loadCanvaCatalog(false); });
$('#canva-search').addEventListener('input', () => renderCanvaGallery());
$('#canva-search').addEventListener('keydown', event => { if (event.key === 'Enter') loadCanvaCatalog(false); });
$('#canva-cat-chips').addEventListener('click', event => {
  const chip = event.target.closest('.canva-cat-chip');
  if (!chip) return;
  state.canvaCategory = chip.dataset.cat || 'all';
  $$('#canva-cat-chips .canva-cat-chip').forEach(c => c.classList.toggle('active', c === chip));
  renderCanvaGallery();
});
$('#canva-gallery').addEventListener('click', event => {
  const card = event.target.closest('[data-canva-id]');
  if (!card) return;
  const tpl = state.canvaTemplates.find(t => t.id === card.dataset.canvaId);
  if (tpl) applyCanvaTemplate(tpl);
});
$('#canva-import-url-btn').addEventListener('click', importCanvaUrl);
$('#canva-file-input').addEventListener('change', e => importCanvaFile(e.target.files?.[0]));
$('#canva-sync-token-btn').addEventListener('click', syncCanvaToken);

renderTemplatePicker();
restoreUploadedState();
loadCanvaCatalog(false);
