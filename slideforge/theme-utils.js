'use strict';

const JSZip = require('jszip');

const palettes = {
  azure: { name: 'أفق', bg: 'F0F5FB', ink: '183451', accent: '2F80ED', soft: 'D7E7F8', white: 'FFFFFF', headFont: 'Cairo', bodyFont: 'IBM Plex Sans Arabic', latinFont: 'Inter' },
  midnight: { name: 'ليل', bg: '17243A', ink: 'F5F4EC', accent: '67B9A7', soft: '2E4051', white: 'FFFFFF', headFont: 'Changa', bodyFont: 'Cairo', latinFont: 'Montserrat' },
  coral: { name: 'مرجان', bg: 'FFF3EE', ink: '503328', accent: 'E9825F', soft: 'F6D7CA', white: 'FFFFFF', headFont: 'Tajawal', bodyFont: 'Amiri', latinFont: 'Lora' },
  minimal: { name: 'مساحة', bg: 'F5F5F1', ink: '29342D', accent: '668170', soft: 'E4E9E1', white: 'FFFFFF', headFont: 'IBM Plex Sans Arabic', bodyFont: 'Tajawal', latinFont: 'DM Sans' },
  forest: { name: 'غابة', bg: 'EFF5EC', ink: '20382D', accent: '43815F', soft: 'D8E8D7', white: 'FFFFFF', headFont: 'Tajawal', bodyFont: 'IBM Plex Sans Arabic', latinFont: 'DM Sans' },
  lavender: { name: 'بنفسج', bg: 'F3F0FA', ink: '342B4F', accent: '8064B5', soft: 'E3DCF1', white: 'FFFFFF', headFont: 'Cairo', bodyFont: 'Tajawal', latinFont: 'Montserrat' },
  sunrise: { name: 'شروق', bg: 'FFF5E8', ink: '4B3223', accent: 'D97935', soft: 'F5DEC6', white: 'FFFFFF', headFont: 'Changa', bodyFont: 'IBM Plex Sans Arabic', latinFont: 'Lora' },
  ocean: { name: 'محيط', bg: 'EAF5F6', ink: '173B45', accent: '168697', soft: 'CFE7E8', white: 'FFFFFF', headFont: 'Amiri', bodyFont: 'Cairo', latinFont: 'Inter' }
};

const HEX = /^[0-9a-f]{6}$/i;

function validHex(value, fallback) {
  const color = String(value || '').replace(/^#/, '').trim();
  return HEX.test(color) ? color.toUpperCase() : fallback;
}

function safeFont(value, fallback) {
  const font = String(value || '').replace(/[\u0000-\u001f<>"`]/g, '').replace(/\s+/g, ' ').trim().slice(0, 64);
  if (!font || /^\+(?:mj|mn)-/i.test(font) || !/^[\p{L}\p{N} _.,&-]+$/u.test(font)) return fallback;
  return font;
}

function normalizeCustomTheme(input) {
  if (!input || typeof input !== 'object') return null;
  const base = palettes.azure;
  const name = String(input.name || 'قالب مخصص').replace(/[\u0000-\u001f<>]/g, '').trim().slice(0, 72) || 'قالب مخصص';
  return {
    name,
    bg: validHex(input.bg, base.bg),
    ink: validHex(input.ink, base.ink),
    accent: validHex(input.accent, base.accent),
    soft: validHex(input.soft, base.soft),
    white: 'FFFFFF',
    headFont: safeFont(input.headFont, base.headFont),
    bodyFont: safeFont(input.bodyFont, base.bodyFont),
    latinFont: safeFont(input.latinFont, base.latinFont)
  };
}

function paletteFor(template, customTheme) {
  if (template === 'custom') return normalizeCustomTheme(customTheme) || palettes.azure;
  return palettes[template] || palettes.azure;
}

function xmlColor(block, tag) {
  const re = new RegExp(`<a:${tag}\\b[^>]*>([\\s\\S]*?)<\\/a:${tag}>`, 'i');
  const match = block.match(re);
  if (!match) return null;
  const color = match[1].match(/<a:(?:srgbClr|sysClr)\b[^>]*?\b(?:lastClr|val)=["']([0-9a-f]{6})["']/i);
  return color ? color[1].toUpperCase() : null;
}

function fontFace(block, tag) {
  const re = new RegExp(`<a:${tag}\\b[^>]*?\\btypeface=["']([^"']*)["']`, 'i');
  const match = block.match(re);
  if (!match) return null;
  return match[1].replace(/&amp;/g, '&').replace(/&quot;/g, '"').trim();
}

function blend(hex, background, ratio = 0.7) {
  const a = hex.match(/.{2}/g).map(x => parseInt(x, 16));
  const b = background.match(/.{2}/g).map(x => parseInt(x, 16));
  return a.map((v, i) => Math.round(v * (1 - ratio) + b[i] * ratio).toString(16).padStart(2, '0')).join('').toUpperCase();
}

async function extractTheme(buffer, fileName = 'قالب مخصص') {
  if (!Buffer.isBuffer(buffer) || buffer.length < 128 || buffer.length > 15 * 1024 * 1024) {
    throw new Error('حجم قالب PowerPoint يجب أن يكون أقل من 15 ميغابايت.');
  }

  let zip;
  try {
    zip = await JSZip.loadAsync(buffer, { checkCRC32: false, createFolders: false });
  } catch {
    throw new Error('تعذّر فتح الملف كحزمة PowerPoint صالحة.');
  }

  const entries = Object.values(zip.files);
  if (entries.length > 2500) throw new Error('يحتوي ملف القالب على عدد كبير غير مسموح من العناصر.');
  const uncompressed = entries.reduce((sum, entry) => sum + (entry._data?.uncompressedSize || 0), 0);
  if (uncompressed > 100 * 1024 * 1024) throw new Error('حجم محتوى القالب بعد فك الضغط يتجاوز الحد المسموح.');
  if (!zip.file('[Content_Types].xml') || !zip.file('ppt/presentation.xml')) {
    throw new Error('ارفع عرضًا أو قالب PowerPoint بصيغة PPTX أو POTX.');
  }

  const themePath = entries.map(entry => entry.name)
    .filter(name => /^ppt\/theme\/theme\d+\.xml$/i.test(name))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))[0];
  if (!themePath) throw new Error('لم نعثر على ألوان وخطوط نسق PowerPoint داخل الملف.');
  const xml = await zip.file(themePath).async('string');
  if (xml.length > 5 * 1024 * 1024) throw new Error('ملف النسق داخل القالب أكبر من الحد المسموح.');
  const scheme = xml.match(/<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/i)?.[1] || '';
  const fontScheme = xml.match(/<a:fontScheme\b[^>]*>([\s\S]*?)<\/a:fontScheme>/i)?.[1] || '';
  const major = fontScheme.match(/<a:majorFont\b[^>]*>([\s\S]*?)<\/a:majorFont>/i)?.[1] || '';
  const minor = fontScheme.match(/<a:minorFont\b[^>]*>([\s\S]*?)<\/a:minorFont>/i)?.[1] || '';
  const base = palettes.azure;
  const bg = xmlColor(scheme, 'lt1') || base.bg;
  const accent = xmlColor(scheme, 'accent1') || base.accent;
  const altAccent = xmlColor(scheme, 'accent2') || blend(accent, bg);
  const titleFont = safeFont(fontFace(major, 'cs') || fontFace(major, 'latin'), base.headFont);
  const bodyFont = safeFont(fontFace(minor, 'cs') || fontFace(minor, 'latin'), base.bodyFont);
  const latinFont = safeFont(fontFace(major, 'latin'), base.latinFont);
  const rawName = String(fileName).split(/[\\/]/).pop().replace(/\.(pptx|potx)$/i, '').trim();
  const name = (rawName || 'قالب مخصص').replace(/[\u0000-\u001f<>]/g, '').slice(0, 72);
  return normalizeCustomTheme({
    name, bg, ink: xmlColor(scheme, 'dk1') || base.ink, accent, soft: altAccent,
    headFont: titleFont, bodyFont, latinFont
  });
}

module.exports = { palettes, normalizeCustomTheme, paletteFor, extractTheme };
