import crypto from 'crypto';
import type { Express, NextFunction, Request, Response } from 'express';
import fs from 'fs';
import { createRequire } from 'module';
import path from 'path';
import { spawn } from 'child_process';
import { fileURLToPath } from 'url';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';
import { extractFileContent } from './studio_engine.ts';

import * as cheerio from 'cheerio';

const require = createRequire(import.meta.url);
const JSZip = require('jszip');
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, '..');

const { palettes, normalizeCustomTheme, paletteFor, extractTheme } = require('../slideforge/theme-utils.js');
const { createPptx } = require('../slideforge/pptx-builder.js');
const { detectVisualAndIcon } = require('../slideforge/icons.js');
const { CanvaClient } = require('../slideforge/canva-connect.js');
const { handleCanvaRoute } = require('../slideforge/canva-routes.js');

const SLIDEFORGE_PUBLIC = path.join(ROOT_DIR, 'public', 'slideforge');
const SLIDEFORGE_SHARED_ICONS = path.join(ROOT_DIR, 'slideforge', 'icons.js');
const SLIDEFORGE_OUT = path.join(ROOT_DIR, 'data', 'slideforge_generated');
const MAX_BODY = 48 * 1024 * 1024;
const CLEANUP_TTL_MS = 2 * 60 * 60 * 1000;

fs.mkdirSync(SLIDEFORGE_OUT, { recursive: true });
const canva = new CanvaClient();

function cleanupGenerated(): void {
  try {
    const now = Date.now();
    for (const entry of fs.readdirSync(SLIDEFORGE_OUT, { withFileTypes: true })) {
      const fullPath = path.join(SLIDEFORGE_OUT, entry.name);
      try {
        const st = fs.statSync(fullPath);
        if (now - st.mtimeMs > CLEANUP_TTL_MS) {
          fs.rmSync(fullPath, { recursive: true, force: true });
        }
      } catch {
        // ignore individual entry errors
      }
    }
  } catch {
    // ignore cleanup scan errors
  }
}

cleanupGenerated();
setInterval(cleanupGenerated, 30 * 60 * 1000).unref();

const SLIDEFORGE_MIME: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
};

function send(res: Response, status: number, data: unknown, headers: Record<string, string> = {}) {
  res.writeHead(status, {
    'Content-Type': typeof data === 'string' ? 'text/plain; charset=utf-8' : 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
    ...headers,
  });
  res.end(typeof data === 'string' ? data : JSON.stringify(data));
}

function readBody(req: Request): Promise<string> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    let n = 0;
    let failed = false;
    req.on('data', (c: Buffer) => {
      n += c.length;
      if (n > MAX_BODY) {
        if (!failed) reject(new Error('إجمالي حجم الملفات والمحتوى أكبر من الحد المسموح (48MB).'));
        failed = true;
        return;
      }
      if (!failed) chunks.push(c);
    });
    req.on('end', () => {
      if (!failed) resolve(Buffer.concat(chunks).toString('utf8'));
    });
    req.on('error', (e) => {
      if (!failed) reject(e);
    });
  });
}

function safeName(v: unknown): string {
  return (
    String(v || 'presentation')
      .replace(/[^\w\u0600-\u06FF-]+/g, '-')
      .replace(/^-+|-+$/g, '')
      .slice(0, 65) || 'presentation'
  );
}

interface SlideforgeIcon {
  name: string;
  color?: string;
  label?: string;
}

interface SlideforgeVisualPlan {
  type?: string;
  subject?: string;
  style?: string;
  sourceRequired?: boolean;
  searchQuery?: string;
  aspectRatio?: string;
  position?: string;
  fit?: string;
}

interface SlideforgeUserAsset {
  assetId?: string;
  name?: string;
  dataUrl?: string;
  targetSlide?: number | string;
  position?: string;
  fit?: string;
  keywords?: string[];
}

interface VisualStatus {
  requested: number;
  generated: number;
  failed: number;
  configured: boolean;
  mode: string;
  errors: string[];
}

interface SlideforgeSlide {
  type?: string;
  layout?: string;
  title: string;
  subtitle?: string;
  bullets?: string[];
  code?: string;
  note?: string;
  table?: {
    headers?: string[];
    rows?: string[][];
  };
  chart?: {
    type?: string;
    title?: string;
    labels?: string[];
    values?: number[];
  };
  keywords?: string[];
  icon?: SlideforgeIcon;
  visualIntent?: string;
  visual_data?: string;
  visual?: SlideforgeVisualPlan | string;
}

function validateDeck(input: unknown): SlideforgeSlide[] {
  const obj = input as { slides?: unknown };
  const slides = Array.isArray(input) ? input : obj?.slides;
  if (!Array.isArray(slides) || !slides.length || slides.length > 30) {
    throw Error('يجب أن يحتوي العرض على شريحة واحدة إلى 30 شريحة.');
  }
  for (const [i, s] of slides.entries()) {
    if (!s || typeof s !== 'object' || typeof (s as SlideforgeSlide).title !== 'string') {
      throw Error(`عنوان الشريحة ${i + 1} غير صالح.`);
    }
    const slide = s as SlideforgeSlide;
    if (slide.bullets !== undefined && (!Array.isArray(slide.bullets) || slide.bullets.some((x) => typeof x !== 'string'))) {
      throw Error(`نقاط الشريحة ${i + 1} غير صالحة.`);
    }
    if (slide.code !== undefined && typeof slide.code !== 'string') {
      throw Error(`كتلة الكود في الشريحة ${i + 1} غير صالحة.`);
    }
    if (slide.note !== undefined && typeof slide.note !== 'string') {
      throw Error(`الملاحظة السفلية في الشريحة ${i + 1} غير صالحة.`);
    }
    if (slide.table !== undefined) {
      if (!slide.table || typeof slide.table !== 'object') {
        throw Error(`بيانات الجدول في الشريحة ${i + 1} غير صالحة.`);
      }
      if (slide.table.headers !== undefined && (!Array.isArray(slide.table.headers) || slide.table.headers.some((h) => typeof h !== 'string'))) {
        throw Error(`عناوين الجدول في الشريحة ${i + 1} غير صالحة.`);
      }
      if (
        slide.table.rows !== undefined &&
        (!Array.isArray(slide.table.rows) ||
          slide.table.rows.some((r) => !Array.isArray(r) || r.some((cell) => typeof cell !== 'string')))
      ) {
        throw Error(`صفوف الجدول في الشريحة ${i + 1} غير صالحة.`);
      }
    }
    if (slide.chart !== undefined) {
      if (!slide.chart || typeof slide.chart !== 'object') {
        throw Error(`بيانات الرسم البياني في الشريحة ${i + 1} غير صالحة.`);
      }
      if (slide.chart.labels !== undefined && !Array.isArray(slide.chart.labels)) {
        throw Error(`تسميات الرسم البياني في الشريحة ${i + 1} غير صالحة.`);
      }
      if (slide.chart.values !== undefined && !Array.isArray(slide.chart.values)) {
        throw Error(`قيم الرسم البياني في الشريحة ${i + 1} غير صالحة.`);
      }
    }
  }
  return slides as SlideforgeSlide[];
}

function stripHtml(s: string): string {
  return String(s || '')
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&#(x[0-9a-f]+|[0-9]+);?/gi, (_, n: string) => {
      const c = n[0].toLowerCase() === 'x' ? parseInt(n.slice(1), 16) : parseInt(n, 10);
      return Number.isFinite(c) && c >= 0 && c <= 0x10ffff ? String.fromCodePoint(c) : ' ';
    })
    .replace(/&([a-z]+);/gi, (m: string, n: string) => {
      const map: Record<string, string> = {
        amp: '&',
        lt: '<',
        gt: '>',
        quot: '"',
        apos: "'",
        nbsp: ' ',
        mdash: '—',
        ndash: '–',
        copy: '©',
        reg: '®',
        hellip: '…',
        lsquo: '‘',
        rsquo: '’',
        ldquo: '“',
        rdquo: '”',
        bull: '•',
        middot: '·',
        euro: '€',
      };
      return map[n.toLowerCase()] ?? m;
    })
    .replace(/[ \t]+/g, ' ')
    .trim();
}

function htmlToText(html: string): string {
  let src = String(html || '')
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, ' ');
  src = src
    .replace(/<(h[1-6]|p|li|tr|blockquote|section|article|br)\b[^>]*>/gi, '\n')
    .replace(/<\/(h[1-6]|p|li|tr|blockquote|section|article)\s*>/gi, '\n');
  return stripHtml(src).replace(/\n\s*\n\s*\n/g, '\n\n').trim();
}

function parseMarkdownTableBlock(lines: string[]): { headers: string[]; rows: string[][] } | null {
  const tableLines = lines.filter((l) => l.includes('|'));
  if (tableLines.length < 2) return null;
  const parseRow = (line: string) =>
    line
      .replace(/^\|/, '')
      .replace(/\|$/, '')
      .split('|')
      .map((c) => c.trim());
  const headers = parseRow(tableLines[0]).filter(Boolean);
  if (headers.length < 2) return null;
  const bodyLines = tableLines.slice(1).filter((l) => !/^[\s|:-]+$/.test(l));
  const rows = bodyLines.map((l) => parseRow(l)).filter((r) => r.some(Boolean));
  if (!rows.length) return null;
  return { headers, rows };
}

function cleanBulletUnit(s: string): string {
  return String(s || '')
    .replace(/^[-*•●▪◆◇✅✔➤▸▹→←]\s*/, '')
    .replace(/^\d+\s*[.)]\s+/, '')
    .trim();
}

function extractKeywordsFromText(text: string): string[] {
  const stop = new Set([
    'من', 'في', 'على', 'إلى', 'الى', 'عن', 'مع', 'هذا', 'هذه', 'التي', 'الذي', 'أن', 'ان', 'كان', 'يكون', 'تم', 'بعد', 'قبل', 'بين', 'خلال', 'حول', 'كما', 'أو', 'او', 'ثم', 'قد',
    'the', 'and', 'for', 'with', 'that', 'this', 'from', 'into', 'are', 'was', 'were',
  ]);
  const words = String(text || '')
    .replace(/[^\p{L}\p{N}\s-]/gu, ' ')
    .split(/\s+/)
    .map((w) => w.trim())
    .filter((w) => w.length >= 3 && !stop.has(w.toLowerCase()));
  return [...new Set(words)].slice(0, 5);
}

function deriveSlideTitle(units: string[], index: number): string {
  const first = String(units[0] || '').trim();
  const colonIdx = first.search(/[:：]/);
  if (colonIdx > 2 && colonIdx <= 52) {
    return first.slice(0, colonIdx).trim();
  }
  if (first && first.length <= 58) {
    return first.replace(/[.!?؟،؛]+$/, '').trim();
  }
  const words = first.split(/\s+/).filter(Boolean);
  if (words.length >= 3) {
    return `${words.slice(0, 6).join(' ')}…`;
  }
  return `الفكرة ${index + 1}`;
}

function extractChartFromLines(lines: string[]): SlideforgeSlide['chart'] | null {
  const labels: string[] = [];
  const values: number[] = [];
  let chartTitle = 'المؤشرات والأرقام المستخلصة';

  for (const line of lines) {
    // Inline comma-separated chart line e.g. "مؤشرات حركة السفن: 2022 = 21000, 2023 = 18500, 2024 = 12400"
    if (/[,،]/.test(line) && /[=:]/.test(line)) {
      const colonIdx = line.search(/[:：]/);
      let bodyPart = line;
      if (colonIdx > 2 && colonIdx <= 48 && !/^\s*\d+\s*$/.test(line.slice(0, colonIdx))) {
        chartTitle = line.slice(0, colonIdx).trim();
        bodyPart = line.slice(colonIdx + 1);
      }
      const pairs = bodyPart.split(/[,،؛;]/).map((s) => s.trim()).filter(Boolean);
      const inlineLabels: string[] = [];
      const inlineValues: number[] = [];
      for (const pair of pairs) {
        const pm = pair.match(/^(.{1,28}?)\s*[=:：-]\s*(\d+(?:\.\d+)?)\s*%?$/);
        if (pm) {
          inlineLabels.push(cleanBulletUnit(pm[1]).slice(0, 22));
          inlineValues.push(Number(pm[2]));
        }
      }
      if (inlineLabels.length >= 3) {
        return { type: 'bar', title: chartTitle, labels: inlineLabels.slice(0, 8), values: inlineValues.slice(0, 8) };
      }
    }

    const m = line.match(/^([^:：\d-][^:：]{1,36}?)\s*[:：=-]\s*(\d+(?:\.\d+)?)\s*%?$/);
    if (m) {
      labels.push(cleanBulletUnit(m[1]).slice(0, 22));
      values.push(Number(m[2]));
    }
  }
  if (labels.length >= 3) {
    return { type: 'bar', title: chartTitle, labels: labels.slice(0, 8), values: values.slice(0, 8) };
  }
  return null;
}

function detectSections(lines: string[]): Array<{ title: string; body: string[] }> {
  const sections: Array<{ title: string; body: string[] }> = [];
  let current: { title: string; body: string[] } | null = null;
  const explicitHeadingRe = /^(?:#{1,4}\s+|(?:المحور|القسم|الفصل|البند|أول[اًا]|ثاني[اًا]|ثالث[اًا]|رابع[اًا]|خامس[اًا])\s*[:：-]|\d+\s*[-–.)]\s+[^:：]{2,65}[:：]?$)/;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const next = lines[i + 1] || '';
    const isBullet = /^[-*•●▪◆◇✅✔]/.test(line);
    const endsSentence = /[.!؟،؛]$/.test(line);

    if (line.includes('|')) {
      if (current && current.body.length && !current.body.some((b) => b.includes('|'))) {
        current = { title: 'جدول البيانات والمقارنة', body: [line] };
        sections.push(current);
      } else {
        if (!current) {
          current = { title: 'جدول البيانات والمقارنة', body: [] };
          sections.push(current);
        }
        current.body.push(line);
      }
      continue;
    }

    // Inline "Heading: paragraph..." pattern
    const inlineHeading = !isBullet ? line.match(/^([^:：]{4,56})[:：]\s+(.{12,})$/) : null;
    if (inlineHeading) {
      const cleanTitle = inlineHeading[1].replace(/^#{1,4}\s+/, '').trim();
      const restBody = inlineHeading[2].trim();
      // Preserve full "Title: a=1, b=2, c=3" line for chart extraction if it looks like key=val series
      const isSeries = /[,،]/.test(restBody) && /[=:]\s*\d+/.test(restBody);
      current = { title: cleanTitle, body: [isSeries ? line : restBody] };
      sections.push(current);
      continue;
    }

    const hasHeadingPrefix = explicitHeadingRe.test(line);
    const isColonHeading = /[:：]$/.test(line) && line.length <= 75 && !isBullet;
    const isShortStandaloneHeading =
      !isBullet &&
      !endsSentence &&
      line.length >= 4 &&
      line.length <= 72 &&
      line.split(/\s+/).length <= 10 &&
      (next.length > line.length || /^[-*•●▪\d]/.test(next) || endsSentence);

    if (hasHeadingPrefix || isColonHeading || isShortStandaloneHeading) {
      const cleanTitle = line.replace(/^#{1,4}\s+/, '').replace(/[:：]\s*$/, '').trim();
      current = { title: cleanTitle, body: [] };
      sections.push(current);
    } else {
      if (!current) {
        current = { title: '', body: [] };
        sections.push(current);
      }
      current.body.push(line);
    }
  }

  return sections.filter((s) => s.title || s.body.length);
}

function enrichDeckDesign(slides: SlideforgeSlide[], theme = palettes.azure): SlideforgeSlide[] {
  return slides.map((s, idx) => {
    const keywords = Array.isArray(s.keywords) && s.keywords.length
      ? s.keywords
      : extractKeywordsFromText([s.title, s.subtitle, ...(s.bullets || []).slice(0, 2)].filter(Boolean).join(' '));
    const slideWithKw: SlideforgeSlide = { ...s, keywords };
    const plan = detectVisualAndIcon(slideWithKw, idx, theme);
    return {
      ...slideWithKw,
      icon: plan.icon,
      visual: plan.visual,
      visualIntent: plan.visualIntent,
    };
  });
}

function fallbackDeck(raw: string, source = 'text', targetSlides = 8): SlideforgeSlide[] {
  const normalized = String(raw || '')
    .replace(/\r\n?/g, '\n')
    .replace(/\f/g, '\n\n')
    .trim();
  const maxTotal = Math.max(2, Math.min(20, Number(targetSlides) || 8));
  const allLines = normalized
    .split('\n')
    .map((x) => x.trim())
    .filter(Boolean);

  if (!allLines.length) {
    return enrichDeckDesign([{ type: 'cover', title: source === 'pdf' ? 'عرض من ملف PDF' : 'عرض جديد', subtitle: 'عرض تقديمي ذكي منظم' }]);
  }

  const rawFirstLine = allLines[0].replace(/^#{1,6}\s+/, '').replace(/[:：]\s*$/, '').trim();
  const hasMultipleLines = allLines.length > 1;
  const firstLooksLikeTitle =
    hasMultipleLines &&
    rawFirstLine.length > 0 &&
    rawFirstLine.length <= 105 &&
    !/^[-*•●▪]/.test(allLines[0]) &&
    !allLines[0].includes('|');

  const coverTitle = firstLooksLikeTitle
    ? rawFirstLine
    : source === 'pdf'
      ? 'عرض من ملف PDF'
      : rawFirstLine.length <= 80
        ? rawFirstLine
        : deriveSlideTitle([normalized], 0);

  const bodyLines = firstLooksLikeTitle ? allLines.slice(1) : allLines.length > 1 ? allLines : [normalized];
  const firstSentenceSummary = bodyLines[0] && bodyLines[0].length <= 115 && !bodyLines[0].includes('|')
    ? cleanBulletUnit(bodyLines[0])
    : 'تحليل منظم للمحاور والبيانات الرئيسية';
  const slides: SlideforgeSlide[] = [{ type: 'cover', title: coverTitle, subtitle: firstSentenceSummary }];
  if (!bodyLines.length) return enrichDeckDesign(slides);

  const limit = Math.max(1, Math.min(19, maxTotal - 1));

  const codeMatches: string[] = [];
  const withoutCode = bodyLines
    .join('\n')
    .replace(/```[\w-]*\n([\s\S]*?)```/g, (_m, codeBody: string) => {
      const cleaned = String(codeBody || '').trim();
      if (cleaned) codeMatches.push(cleaned);
      return '\n';
    });

  const cleanBodyLines = withoutCode.split('\n').map((l) => l.trim()).filter(Boolean);
  const detectedSections = detectSections(cleanBodyLines);
  const titledSections = detectedSections.filter((s) => s.title && s.body.length);

  if (titledSections.length >= 2) {
    for (const sec of detectedSections) {
      if (slides.length >= maxTotal) break;
      const tbl = parseMarkdownTableBlock(sec.body);
      if (tbl) {
        slides.push({ layout: 'table', title: sec.title || `بيانات ${slides.length}`, subtitle: '', table: tbl });
        continue;
      }
      const chart = extractChartFromLines(sec.body);
      if (chart) {
        slides.push({
          layout: 'chart',
          title: sec.title || chart.title || 'مؤشرات الأداء',
          subtitle: '',
          chart,
          bullets: sec.body.slice(0, 3).map(cleanBulletUnit),
        });
        continue;
      }
      const secUnits = sec.body
        .flatMap((l) => l.split(/(?<=[.!?؟])\s+/))
        .map(cleanBulletUnit)
        .filter(Boolean);
      const summary = secUnits.length > 1 && secUnits[0].length <= 75 ? secUnits[0] : '';
      slides.push({
        layout: 'bullets',
        title: sec.title || deriveSlideTitle(secUnits, slides.length - 1),
        subtitle: summary,
        bullets: (secUnits.length ? secUnits : [sec.title]).slice(0, 5),
      });
    }
  } else {
    const tableBlock = parseMarkdownTableBlock(cleanBodyLines);
    const chartBlock = !tableBlock ? extractChartFromLines(cleanBodyLines) : null;
    const nonTableBody = tableBlock ? cleanBodyLines.filter((l) => !l.includes('|')).join('\n') : withoutCode;

    let units = nonTableBody
      .split(/\n+|(?<=[.!?؟])\s+/)
      .map(cleanBulletUnit)
      .filter(Boolean);

    if (units.length < limit) {
      const clauseUnits = nonTableBody
        .split(/\n+|(?<=[.!?؟])\s+|(?<=[،,؛;])\s+/)
        .map(cleanBulletUnit)
        .filter(Boolean);
      if (clauseUnits.length > units.length) units = clauseUnits;
    }

    if (units.length < limit) {
      const words = nonTableBody.split(/\s+/).filter(Boolean);
      if (words.length >= limit * 3) {
        units = [];
        const size = Math.ceil(words.length / limit);
        for (let i = 0; i < words.length; i += size) units.push(words.slice(i, i + size).join(' '));
      }
    }

    const reservedExtra = (tableBlock ? 1 : 0) + (chartBlock ? 1 : 0) + Math.min(2, codeMatches.length);
    const bulletSlideBudget = Math.max(1, limit - reservedExtra);
    const count = Math.min(bulletSlideBudget, units.length);
    for (let i = 0; i < count; i++) {
      const start = Math.floor((i * units.length) / count);
      const end = Math.floor(((i + 1) * units.length) / count);
      const slice = units.slice(start, end).slice(0, 5);
      const bullets = slice.length ? slice : [units[start]].filter(Boolean);
      slides.push({
        layout: 'bullets',
        title: deriveSlideTitle(bullets, i),
        subtitle: '',
        bullets,
      });
    }

    if (chartBlock && slides.length < maxTotal) {
      slides.push({ layout: 'chart', title: chartBlock.title || 'مؤشرات رقمية', subtitle: '', chart: chartBlock });
    }
    if (tableBlock && slides.length < maxTotal) {
      slides.push({ layout: 'table', title: 'جدول البيانات والمقارنة', subtitle: '', table: tableBlock });
    }
  }

  for (const code of codeMatches.slice(0, 2)) {
    if (slides.length >= maxTotal) break;
    slides.push({ layout: 'code', title: 'نموذج الكود البرمجي', subtitle: '', code });
  }

  return enrichDeckDesign(slides.slice(0, maxTotal));
}

function safeParseJson(text: string): { slides: SlideforgeSlide[] } {
  const s = String(text || '')
    .trim()
    .replace(/^```(?:json)?\s*/i, '')
    .replace(/\s*```$/, '');
  try {
    return JSON.parse(s);
  } catch {
    // ignore and try substring
  }
  const i = s.indexOf('{');
  const j = s.lastIndexOf('}');
  if (i >= 0 && j > i) return JSON.parse(s.slice(i, j + 1));
  throw Error('تعذّر قراءة مخطط الشرائح الذي أنشأه النموذج.');
}

let cachedAiModel: { id: string; fetchedAt: number } | null = null;
let sharedGeminiClient: GoogleGenAI | null = null;

function getSlideforgeGeminiClient(): GoogleGenAI | null {
  const key = String(process.env.GEMINI_API_KEY || '').trim();
  if (!key || key === 'MY_GEMINI_API_KEY') return null;
  if (!sharedGeminiClient) {
    sharedGeminiClient = new GoogleGenAI({
      apiKey: key,
      httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
    });
  }
  return sharedGeminiClient;
}

const SLIDE_DECK_JSON_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['slides'],
  properties: {
    slides: {
      type: 'array',
      items: {
        type: 'object',
        additionalProperties: false,
        required: ['title', 'bullets', 'visual', 'icon'],
        properties: {
          type: { type: 'string' },
          layout: { type: 'string' },
          title: { type: 'string' },
          subtitle: { type: 'string' },
          bullets: { type: 'array', items: { type: 'string' } },
          keywords: { type: 'array', items: { type: 'string' } },
          note: { type: 'string' },
          icon: {
            type: 'object',
            required: ['name', 'color'],
            properties: {
              name: { type: 'string' },
              color: { type: 'string' },
            },
          },
          visual: {
            type: 'object',
            required: ['type', 'subject', 'aspectRatio', 'position', 'fit'],
            properties: {
              type: { type: 'string', enum: ['photo', 'map', 'chart', 'diagram', 'illustration', 'icon-only'] },
              subject: { type: 'string' },
              style: { type: 'string' },
              sourceRequired: { type: 'boolean' },
              searchQuery: { type: 'string' },
              aspectRatio: { type: 'string' },
              position: { type: 'string', enum: ['left', 'right', 'full', 'cover'] },
              fit: { type: 'string', enum: ['cover', 'contain'] },
            },
          },
        },
      },
    },
  },
};

async function requestGeminiDeck(raw: string, source: string, template: string, targetSlides: number): Promise<SlideforgeSlide[]> {
  const ai = getSlideforgeGeminiClient();
  if (!ai) throw Error('GEMINI_API_KEY غير مهيأ');
  const prompt = `أنت محرر عروض تقديمية محترف بالعربية والإنجليزية. حوّل النص إلى ${targetSlides} شرائح (الغلاف أولاً type:"cover"). لكل شريحة حدد: title، subtitle، bullets (2-5 نقاط أمينة للمصدر)، keywords، وأيقونة دلالية icon.name من القائمة [shield-alert, map-pin, compass, bar-chart-3, trending-up, code-2, table-2, book-open, cpu, target, globe, briefcase, heart-pulse, building-2, users, layers, clock, award, check-circle, sparkles] وvisual ({type: photo|map|chart|diagram|illustration|icon-only, subject, style, sourceRequired, searchQuery, aspectRatio: "3:2"|"16:9"|"4:3", position: left|right|cover, fit: cover|contain}). المصدر: ${source}، القالب: ${template}.\nالنص:\n${String(raw).slice(0, 28000)}`;

  const callPromise = ai.models.generateContent({
    model: 'gemini-4-hydrogen',
    contents: prompt,
    config: {
      thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        required: ['slides'],
        properties: {
          slides: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              required: ['title', 'bullets'],
              properties: {
                type: { type: Type.STRING },
                layout: { type: Type.STRING },
                title: { type: Type.STRING },
                subtitle: { type: Type.STRING },
                bullets: { type: Type.ARRAY, items: { type: Type.STRING } },
                keywords: { type: Type.ARRAY, items: { type: Type.STRING } },
                note: { type: Type.STRING },
                icon: {
                  type: Type.OBJECT,
                  properties: { name: { type: Type.STRING }, color: { type: Type.STRING } },
                },
                visual: {
                  type: Type.OBJECT,
                  properties: {
                    type: { type: Type.STRING },
                    subject: { type: Type.STRING },
                    style: { type: Type.STRING },
                    sourceRequired: { type: Type.BOOLEAN },
                    searchQuery: { type: Type.STRING },
                    aspectRatio: { type: Type.STRING },
                    position: { type: Type.STRING },
                    fit: { type: Type.STRING },
                  },
                },
              },
            },
          },
        },
      },
    },
  });

  const timeoutPromise = new Promise<never>((_resolve, reject) =>
    setTimeout(() => reject(new Error('انتهت مهلة الترتيب الذكي السريع')), 4200)
  );
  const resp = await Promise.race([callPromise, timeoutPromise]);
  const parsed = safeParseJson(resp.text || '{}');
  validateDeck(parsed.slides);
  return parsed.slides.slice(0, targetSlides);
}

async function requestAiDeck(raw: string, source: string, template: string, targetSlides: number): Promise<SlideforgeSlide[]> {
  if (process.env.MANUS_API_URL && process.env.MANUS_API_KEY) {
    const base = process.env.MANUS_API_URL.replace(/\/$/, '');
    let preferred = cachedAiModel && Date.now() - cachedAiModel.fetchedAt < 10 * 60 * 1000 ? cachedAiModel.id : '';
    if (!preferred) {
      const modelResponse = await fetch(`${base}/v1/models`, {
        headers: { Authorization: `Bearer ${process.env.MANUS_API_KEY}` },
        signal: AbortSignal.timeout(2200),
      });
      if (!modelResponse.ok) throw Error('قائمة نماذج الذكاء الاصطناعي غير متاحة');
      const catalog = (await modelResponse.json()) as { data?: Array<{ id?: string; name?: string }>; models?: Array<{ id?: string; name?: string }> };
      const models = catalog.data || catalog.models || [];
      preferred = models.map((item) => item.id || item.name || '').find((id) => /gpt-(4|5)|claude|gemini/i.test(id)) || models[0]?.id || '';
      if (!preferred) throw Error('لا يوجد نموذج متاح لتنظيم الشرائح');
      cachedAiModel = { id: preferred, fetchedAt: Date.now() };
    }
    const prompt = `أنت محرر عروض تقديمية محترف وخبير بالعربية والإنجليزية. حوّل النص المصدر إلى عرض واضح وأمين للمصدر ومتوازن بصريًا. أنشئ بالضبط ${targetSlides} شرائح (شريحة الغلاف أولًا type:"cover"). لكل شريحة حدد icon دلالي وvisual ({type, subject, style, sourceRequired, searchQuery, aspectRatio, position, fit}) وkeywords. مصدر المادة: ${source}. هوية القالب: ${template}.\nالمحتوى:\n${String(raw).slice(0, 32000)}`;
    const response = await fetch(`${base}/v1/chat/completions`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${process.env.MANUS_API_KEY}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        model: preferred,
        temperature: 0.3,
        max_tokens: 4500,
        response_format: {
          type: 'json_schema',
          json_schema: {
            name: 'slide_deck',
            strict: true,
            schema: SLIDE_DECK_JSON_SCHEMA,
          },
        },
        messages: [{ role: 'user', content: prompt }],
      }),
      signal: AbortSignal.timeout(4500),
    });
    if (!response.ok) throw Error('تعذّر ترتيب المحتوى بواسطة الذكاء الاصطناعي');
    const result = (await response.json()) as { error?: { message?: string }; choices?: Array<{ message?: { content?: string } }> };
    if (result.error) throw Error(result.error.message || 'تعذّر إنشاء الشرائح');
    const content = result.choices?.[0]?.message?.content;
    if (!content) throw Error('لم يرجع النموذج شرائح');
    const deck = safeParseJson(content).slides;
    validateDeck(deck);
    return deck.slice(0, targetSlides);
  }

  return await requestGeminiDeck(raw, source, template, targetSlides);
}

let hasPdftotextBinary: boolean | null = null;

function runPdfWithPoppler(file: string): Promise<string> {
  return new Promise((resolve, reject) => {
    const c = spawn('pdftotext', ['-layout', file, '-']);
    let out = '';
    let err = '';
    c.stdout.on('data', (x) => {
      out += x;
    });
    c.stderr.on('data', (x) => {
      err += x;
    });
    c.on('error', (e) => {
      hasPdftotextBinary = false;
      reject(e);
    });
    c.on('close', (code) => {
      if (code === 0) {
        hasPdftotextBinary = true;
        resolve(out);
      } else {
        reject(Error(err || 'تعذّر استخراج النص من PDF.'));
      }
    });
  });
}

async function runPdfBuffer(buf: Buffer): Promise<string> {
  if (hasPdftotextBinary !== false) {
    const tmpFile = path.join(SLIDEFORGE_OUT, `pdf-${crypto.randomUUID()}.pdf`);
    try {
      fs.writeFileSync(tmpFile, buf);
      const txt = await runPdfWithPoppler(tmpFile);
      if (txt && txt.trim()) return txt;
    } catch {
      // Fall back to fast in-memory unpdf extraction
    } finally {
      try {
        fs.unlinkSync(tmpFile);
      } catch {
        // ignore
      }
    }
  }
  const extracted = await extractFileContent(buf, 'document.pdf');
  return extracted.full_text || '';
}

let cachedImageModel: { id: string; fetchedAt: number } | null = null;

function imageModels() {
  const base = process.env.MANUS_API_URL || '';
  return fetch(`${base.replace(/\/$/, '')}/images.v1.ImageService/ListModels`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${process.env.MANUS_API_KEY}`,
      'Content-Type': 'application/json',
      'connect-protocol-version': '1',
    },
    body: '{}',
    signal: AbortSignal.timeout(2500),
  }).then((r) => (r.ok ? r.json() : Promise.reject(Error('image models unavailable'))));
}

async function generateVisual(prompt: string): Promise<string> {
  if (!process.env.MANUS_API_URL || !process.env.MANUS_API_KEY) {
    throw new Error('خدمة توليد الصور الخارجية غير مهيأة على الخادم.');
  }
  let model = cachedImageModel && Date.now() - cachedImageModel.fetchedAt < 10 * 60 * 1000 ? cachedImageModel.id : '';
  if (!model) {
    const catalog = (await imageModels()) as { models?: Array<{ model?: string }> };
    const models = catalog.models || [];
    model = models[0]?.model || '';
    if (!model) throw new Error('لا يوجد نموذج متاح في خدمة توليد الصور.');
    cachedImageModel = { id: model, fetchedAt: Date.now() };
  }
  const base = process.env.MANUS_API_URL.replace(/\/$/, '');
  const r = await fetch(`${base}/images.v1.ImageService/GenerateImage`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${process.env.MANUS_API_KEY}`,
      'Content-Type': 'application/json',
      'connect-protocol-version': '1',
    },
    body: JSON.stringify({ model, prompt, quality: 'medium' }),
    signal: AbortSignal.timeout(5500),
  });
  if (!r.ok) {
    throw new Error(`فشل طلب توليد الصورة (HTTP ${r.status}).`);
  }
  const d = (await r.json()) as { image?: { b64Json?: string; mimeType?: string; url?: string } };
  const img = d.image;
  if (img?.b64Json) return `data:${img.mimeType || 'image/png'};base64,${img.b64Json}`;
  if (img?.url) {
    const downloaded = await fetch(img.url, { signal: AbortSignal.timeout(4000) });
    if (!downloaded.ok) throw new Error(`تعذّر تنزيل الصورة المولدة (HTTP ${downloaded.status}).`);
    const b = Buffer.from(await downloaded.arrayBuffer());
    if (b.length >= 4 * 1024 * 1024) throw new Error('تجاوزت الصورة المولدة الحد المسموح (4MB).');
    return `data:${downloaded.headers.get('content-type') || 'image/png'};base64,${b.toString('base64')}`;
  }
  throw new Error('استجابة خدمة الصور لا تحتوي على بيانات صورة.');
}

async function addVisuals(
  slides: SlideforgeSlide[],
  theme = palettes.azure,
  options: { generateAiImages?: boolean } = {}
): Promise<VisualStatus> {
  const targets = slides
    .map((slide, index) => ({ slide, index }))
    .filter(({ slide }) => {
      if (slide.visual_data) return false;
      const vType = typeof slide.visual === 'object' ? slide.visual?.type : '';
      return slide.type === 'cover' || Boolean(slide.keywords?.length) || Boolean(slide.visualIntent) || vType !== 'icon-only';
    });

  const configured = Boolean(process.env.MANUS_API_URL && process.env.MANUS_API_KEY);
  const errors: string[] = [];

  if (!options.generateAiImages) {
    return {
      requested: targets.length,
      generated: targets.length,
      failed: 0,
      configured,
      mode: 'local-svg',
      errors: [],
    };
  }

  if (!configured) {
    const msg = 'خدمة توليد الصور الخارجية (MANUS_API_URL / MANUS_API_KEY) غير مهيأة على الخادم؛ تم استخدام الرسوم والأيقونات المتجهة الفورية (SVG).';
    return {
      requested: targets.length,
      generated: 0,
      failed: targets.length,
      configured: false,
      mode: 'local-svg',
      errors: [msg],
    };
  }

  let generated = 0;
  let failed = 0;
  await Promise.all(
    targets.map(async ({ slide, index }) => {
      const vObj = typeof slide.visual === 'object' ? slide.visual : undefined;
      const vType = vObj?.type || 'illustration';
      const subject = [vObj?.subject || slide.title, ...(slide.keywords || []), ...(slide.bullets || []).slice(0, 2)].filter(Boolean).join(', ');
      const prompt =
        vType === 'map'
          ? `Clean editorial vector cartographic map illustration focusing on: ${subject}. Clear geographic lines and focal marker, palette #${theme.bg}, #${theme.accent}, #${theme.soft}, no cluttered text, 3:2 framing.`
          : vType === 'photo'
            ? `Editorial presentation visual scene about: ${subject}. Realistic documentary framing, harmonious tones matching #${theme.accent}, no watermarks or overlaid text, 3:2 aspect.`
            : `Polished flat editorial vector artwork for presentation slide: ${subject}. Clean geometric motif using #${theme.bg}, #${theme.accent}, #${theme.soft}, ample negative space, no text, 3:2 visual.`;
      try {
        const image = await generateVisual(prompt);
        slide.visual_data = image;
        generated++;
      } catch (err) {
        failed++;
        const msg = err instanceof Error ? err.message : 'خطأ غير معروف في توليد الصورة';
        console.error({ stage: 'generateVisual', slideIndex: index + 1, title: slide.title, error: msg });
        if (errors.length < 4) errors.push(`شريحة ${index + 1}: ${msg}`);
      }
    })
  );

  return {
    requested: targets.length,
    generated,
    failed,
    configured: true,
    mode: generated > 0 ? 'ai-images' : 'local-svg',
    errors,
  };
}

function scoreAssetSlideMatch(asset: SlideforgeUserAsset, slide: SlideforgeSlide): number {
  const haystack = `${asset.name || ''} ${(asset.keywords || []).join(' ')}`.toLowerCase();
  if (!haystack.trim()) return 0;
  const slideText = `${slide.title || ''} ${(slide.keywords || []).join(' ')} ${(slide.bullets || []).join(' ')}`.toLowerCase();
  let score = 0;
  for (const token of haystack.split(/[^\p{L}\p{N}]+/u).filter((t) => t.length >= 3)) {
    if (slideText.includes(token)) score++;
  }
  return score;
}

function applyUserAssets(deck: SlideforgeSlide[], rawAssets: unknown): void {
  const assets = Array.isArray(rawAssets) ? (rawAssets as SlideforgeUserAsset[]).slice(0, 12) : [];
  if (!assets.length || !deck.length) return;
  const usedSlides = new Set<number>();

  assets.forEach((asset, idx) => {
    const dataUrl = typeof asset?.dataUrl === 'string' ? asset.dataUrl : '';
    if (!/^data:image\/(png|jpeg|jpg|webp|svg\+xml);base64,/i.test(dataUrl)) return;

    let targetIdx = -1;
    if (asset.targetSlide !== undefined && asset.targetSlide !== null && asset.targetSlide !== '' && asset.targetSlide !== 'auto') {
      const parsed = Number(asset.targetSlide);
      if (Number.isInteger(parsed) && parsed >= 0 && parsed < deck.length) {
        targetIdx = parsed;
      }
    }

    if (targetIdx < 0) {
      let bestIdx = -1;
      let bestScore = 0;
      deck.forEach((sl, sIdx) => {
        if (usedSlides.has(sIdx)) return;
        const sc = scoreAssetSlideMatch(asset, sl);
        if (sc > bestScore) {
          bestScore = sc;
          bestIdx = sIdx;
        }
      });
      if (bestIdx >= 0) {
        targetIdx = bestIdx;
      } else {
        const nextUnused = deck.findIndex((_s, sIdx) => sIdx > 0 && !usedSlides.has(sIdx));
        targetIdx = nextUnused >= 0 ? nextUnused : Math.min(idx + 1, deck.length - 1);
      }
    }

    usedSlides.add(targetIdx);
    const slide = deck[targetIdx];
    if (!slide) return;
    slide.visual_data = dataUrl;
    const prevVis = typeof slide.visual === 'object' && slide.visual ? slide.visual : {};
    slide.visual = {
      ...prevVis,
      position: asset.position && ['left', 'right', 'full', 'cover'].includes(asset.position) ? asset.position : (targetIdx === 0 ? 'cover' : prevVis.position || 'left'),
      fit: asset.fit && ['cover', 'contain'].includes(asset.fit) ? asset.fit : prevVis.fit || 'contain',
    };
    if (asset.position === 'full' && targetIdx > 0) slide.layout = 'full';
    else if (asset.position === 'right' && targetIdx > 0) slide.layout = 'image-right';
    else if (asset.position === 'left' && targetIdx > 0) slide.layout = 'image-left';
  });
}

async function exportDeckFiles(
  deck: SlideforgeSlide[],
  template: string,
  autoVisuals: boolean,
  customTheme: ReturnType<typeof normalizeCustomTheme>
): Promise<{ pptx: { url: string; fileName: string }; json: { url: string; fileName: string } }> {
  const id = `${Date.now()}-${crypto.randomBytes(4).toString('hex')}`;
  const dir = path.join(SLIDEFORGE_OUT, id);
  fs.mkdirSync(dir, { recursive: true });
  try {
    const title = safeName(deck[0].title);
    const pptxFile = `${title}.pptx`;
    const jsonFile = `${title}.json`;
    const pptxPath = path.join(dir, pptxFile);
    const jsonPath = path.join(dir, jsonFile);
    const pptx = await createPptx(deck, template, autoVisuals, customTheme);
    await pptx.writeFile({ fileName: pptxPath });
    const jsonSlides = deck.map((s) => {
      const c = { ...s };
      if (c.visual_data && !c.visual_data.startsWith('data:image/svg+xml')) {
        delete c.visual_data;
      }
      return c;
    });
    fs.writeFileSync(jsonPath, JSON.stringify({ title: deck[0].title, template, customTheme, slides: jsonSlides }, null, 2), 'utf8');
    setTimeout(() => fs.rmSync(dir, { recursive: true, force: true }), 60 * 60 * 1000).unref();
    return {
      pptx: { url: `/downloads/${id}/${encodeURIComponent(pptxFile)}`, fileName: pptxFile },
      json: { url: `/downloads/${id}/${encodeURIComponent(jsonFile)}`, fileName: jsonFile },
    };
  } catch (err) {
    try {
      fs.rmSync(dir, { recursive: true, force: true });
    } catch {
      // ignore
    }
    throw err;
  }
}

function serveAbsoluteFile(res: Response, file: string) {
  fs.stat(file, (err, st) => {
    if (err || !st.isFile()) return send(res, 404, 'Not found');
    const ext = path.extname(file);
    res.writeHead(200, {
      'Content-Type': SLIDEFORGE_MIME[ext] || 'application/octet-stream',
      'Cache-Control': ['.html', '.js', '.css', '.json'].includes(ext) ? 'no-store, must-revalidate' : 'public, max-age=3600',
    });
    fs.createReadStream(file).pipe(res);
  });
}

function serveSlideforgeStatic(res: Response, relativePath: string) {
  const file = path.resolve(SLIDEFORGE_PUBLIC, relativePath);
  if (!file.startsWith(SLIDEFORGE_PUBLIC + path.sep)) return send(res, 403, 'Forbidden');
  serveAbsoluteFile(res, file);
}

function downloadSlideforgeFile(res: Response, pathname: string) {
  const part = pathname.split('/').filter(Boolean);
  if (part.length !== 3) return send(res, 404, 'Not found');
  const file = path.resolve(SLIDEFORGE_OUT, part[1], part[2]);
  if (!file.startsWith(SLIDEFORGE_OUT + path.sep)) return send(res, 403, 'Forbidden');
  fs.stat(file, (err, st) => {
    if (err || !st.isFile()) return send(res, 404, 'الملف غير موجود أو انتهت صلاحيته.');
    const ext = path.extname(file);
    const type =
      ext === '.pptx'
        ? 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
        : 'application/json; charset=utf-8';
    const filename = path.basename(file);
    const fallback = filename.replace(/[^\x20-\x7E]/g, '_').replace(/["\\]/g, '_');
    res.writeHead(200, {
      'Content-Type': type,
      'Content-Disposition': `attachment; filename="${fallback}"; filename*=UTF-8''${encodeURIComponent(filename)}`,
      'Cache-Control': 'no-store',
    });
    fs.createReadStream(file).pipe(res);
  });
}

function detectTextDir(text: string): 'rtl' | 'ltr' {
  const ar = (text.match(/[\u0600-\u06FF]/g) || []).length;
  const en = (text.match(/[A-Za-z]/g) || []).length;
  if (ar === 0) return 'ltr';
  return ar >= en * 0.45 ? 'rtl' : 'ltr';
}

function resolveZipTarget(baseDir: string, target: string): string {
  const joined = path.posix.normalize(path.posix.join(baseDir, target));
  return joined.replace(/^\/+/, '');
}

const IMAGE_MIME_BY_EXT: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
};

async function parsePptxForViewer(buffer: Buffer, fileName: string) {
  if (buffer.length < 128 || buffer.length > 25 * 1024 * 1024) {
    throw Error('حجم ملف PowerPoint يجب أن يكون أقل من 25 ميغابايت.');
  }
  const zip = await JSZip.loadAsync(buffer, { checkCRC32: false, createFolders: false });
  if (!zip.file('[Content_Types].xml') || !zip.file('ppt/presentation.xml')) {
    throw Error('الملف المرفوع ليس ملف PowerPoint (.pptx) صالحًا.');
  }

  const presXml = await zip.file('ppt/presentation.xml').async('string');
  const $pres = cheerio.load(presXml, { xmlMode: true });
  const sldSz = $pres('p\\:sldSz, sldSz').first();
  const slideW = Number(sldSz.attr('cx') || 12192000) || 12192000;
  const slideH = Number(sldSz.attr('cy') || 6858000) || 6858000;

  const presRelsXml = zip.file('ppt/_rels/presentation.xml.rels')
    ? await zip.file('ppt/_rels/presentation.xml.rels').async('string')
    : '';
  const presRels = new Map<string, string>();
  if (presRelsXml) {
    const $rels = cheerio.load(presRelsXml, { xmlMode: true });
    $rels('Relationship').each((_i, el) => {
      const id = $rels(el).attr('Id');
      const target = $rels(el).attr('Target');
      if (id && target) presRels.set(id, resolveZipTarget('ppt', target));
    });
  }

  const orderedSlidePaths: string[] = [];
  $pres('p\\:sldIdLst p\\:sldId, sldIdLst sldId').each((_i, el) => {
    const rid = $pres(el).attr('r:id') || $pres(el).attr('id');
    const target = rid ? presRels.get(rid) : undefined;
    if (target && zip.file(target)) orderedSlidePaths.push(target);
  });

  if (!orderedSlidePaths.length) {
    Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
      .forEach((name) => orderedSlidePaths.push(name));
  }

  let defaultBg = '#FFFFFF';
  const themeEntry = Object.keys(zip.files).find((n) => /^ppt\/theme\/theme\d+\.xml$/i.test(n));
  if (themeEntry) {
    const themeXml = await zip.file(themeEntry).async('string');
    const m = themeXml.match(/<a:lt1\b[^>]*>[\s\S]*?<a:(?:srgbClr|sysClr)\b[^>]*?\b(?:lastClr|val)=["']([0-9a-f]{6})["']/i);
    if (m) defaultBg = `#${m[1].toUpperCase()}`;
  }

  const pct = (emu: number, total: number) => Math.max(0, Math.min(100, Number(((emu / total) * 100).toFixed(2))));

  const parsedSlides = [];
  for (const [idx, slidePath] of orderedSlidePaths.slice(0, 40).entries()) {
    const xml = await zip.file(slidePath).async('string');
    const $s = cheerio.load(xml, { xmlMode: true });
    const slideDir = path.posix.dirname(slidePath);
    const relsPath = path.posix.join(slideDir, '_rels', `${path.posix.basename(slidePath)}.rels`);
    const slideRels = new Map<string, string>();
    if (zip.file(relsPath)) {
      const $sr = cheerio.load(await zip.file(relsPath).async('string'), { xmlMode: true });
      $sr('Relationship').each((_i, el) => {
        const id = $sr(el).attr('Id');
        const target = $sr(el).attr('Target');
        if (id && target) slideRels.set(id, resolveZipTarget(slideDir, target));
      });
    }

    let bgHex = defaultBg;
    const bgClr = $s('p\\:bg a\\:srgbClr, bg srgbClr').first().attr('val');
    if (bgClr && /^[0-9a-f]{6}$/i.test(bgClr)) bgHex = `#${bgClr.toUpperCase()}`;

    const texts: Array<{
      x: number;
      y: number;
      w: number;
      h: number;
      paragraphs: Array<{ text: string; dir: 'rtl' | 'ltr'; bold: boolean; fontSize: number; color: string }>;
    }> = [];

    $s('p\\:spTree > p\\:sp, spTree > sp').each((_i, sp) => {
      const $sp = $s(sp);
      const off = $sp.find('p\\:spPr a\\:xfrm a\\:off, spPr xfrm off').first();
      const ext = $sp.find('p\\:spPr a\\:xfrm a\\:ext, spPr xfrm ext').first();
      const x = Number(off.attr('x') || 0);
      const y = Number(off.attr('y') || 0);
      const w = Number(ext.attr('cx') || slideW * 0.8);
      const h = Number(ext.attr('cy') || slideH * 0.15);

      const paragraphs: Array<{ text: string; dir: 'rtl' | 'ltr'; bold: boolean; fontSize: number; color: string }> = [];
      $sp.find('p\\:txBody a\\:p, txBody p').each((_pi, pEl) => {
        const $p = $s(pEl);
        let pText = '';
        let bold = false;
        let fontSize = 14;
        let color = '#19261F';
        $p.find('a\\:r, r').each((_ri, rEl) => {
          const $r = $s(rEl);
          const t = $r.find('a\\:t, t').text();
          pText += t;
          const rPr = $r.find('a\\:rPr, rPr').first();
          if (rPr.attr('b') === '1') bold = true;
          const sz = Number(rPr.attr('sz'));
          if (sz > 0) fontSize = Math.round(sz / 100);
          const clr = rPr.find('a\\:solidFill a\\:srgbClr, solidFill srgbClr').first().attr('val');
          if (clr && /^[0-9a-f]{6}$/i.test(clr)) color = `#${clr.toUpperCase()}`;
        });
        const clean = pText.replace(/\s+/g, ' ').trim();
        if (clean) {
          paragraphs.push({
            text: clean,
            dir: detectTextDir(clean),
            bold,
            fontSize,
            color,
          });
        }
      });

      if (paragraphs.length) {
        texts.push({
          x: pct(x, slideW),
          y: pct(y, slideH),
          w: Math.max(8, pct(w, slideW)),
          h: Math.max(5, pct(h, slideH)),
          paragraphs,
        });
      }
    });

    const images: Array<{ x: number; y: number; w: number; h: number; dataUrl: string }> = [];
    const picNodes = $s('p\\:spTree > p\\:pic, spTree > pic').toArray();
    for (const pic of picNodes.slice(0, 12)) {
      const $pic = $s(pic);
      const blip = $pic.find('a\\:blip, blip').first();
      const rid = blip.attr('r:embed') || blip.attr('embed');
      const mediaPath = rid ? slideRels.get(rid) : undefined;
      if (!mediaPath || !zip.file(mediaPath)) continue;
      const ext = path.extname(mediaPath).toLowerCase();
      const mime = IMAGE_MIME_BY_EXT[ext];
      if (!mime) continue;
      const off = $pic.find('a\\:xfrm a\\:off, xfrm off').first();
      const extEl = $pic.find('a\\:xfrm a\\:ext, xfrm ext').first();
      const mediaBuf: Buffer = await zip.file(mediaPath).async('nodebuffer');
      if (mediaBuf.length > 4 * 1024 * 1024) continue;
      images.push({
        x: pct(Number(off.attr('x') || 0), slideW),
        y: pct(Number(off.attr('y') || 0), slideH),
        w: Math.max(8, pct(Number(extEl.attr('cx') || slideW * 0.3), slideW)),
        h: Math.max(8, pct(Number(extEl.attr('cy') || slideH * 0.3), slideH)),
        dataUrl: `data:${mime};base64,${mediaBuf.toString('base64')}`,
      });
    }

    const tables: Array<{
      x: number;
      y: number;
      w: number;
      h: number;
      rows: Array<Array<{ text: string; dir: 'rtl' | 'ltr' }>>;
    }> = [];
    $s('p\\:graphicFrame, graphicFrame').each((_gi, gf) => {
      const $gf = $s(gf);
      const tbl = $gf.find('a\\:tbl, tbl').first();
      if (!tbl.length) return;
      const off = $gf.find('p\\:xfrm a\\:off, xfrm off').first();
      const extEl = $gf.find('p\\:xfrm a\\:ext, xfrm ext').first();
      const rows: Array<Array<{ text: string; dir: 'rtl' | 'ltr' }>> = [];
      tbl.find('a\\:tr, tr').each((_ri, trEl) => {
        const cells: Array<{ text: string; dir: 'rtl' | 'ltr' }> = [];
        $s(trEl)
          .find('a\\:tc, tc')
          .each((_ci, tcEl) => {
            const cellText = $s(tcEl)
              .find('a\\:t, t')
              .map((_ti, tEl) => $s(tEl).text())
              .get()
              .join(' ')
              .replace(/\s+/g, ' ')
              .trim();
            cells.push({ text: cellText, dir: detectTextDir(cellText) });
          });
        if (cells.length) rows.push(cells);
      });
      if (rows.length) {
        tables.push({
          x: pct(Number(off.attr('x') || slideW * 0.06), slideW),
          y: pct(Number(off.attr('y') || slideH * 0.2), slideH),
          w: Math.max(20, pct(Number(extEl.attr('cx') || slideW * 0.85), slideW)),
          h: Math.max(15, pct(Number(extEl.attr('cy') || slideH * 0.5), slideH)),
          rows,
        });
      }
    });

    const flatParagraphs = texts.flatMap((box) => box.paragraphs.map((p) => p.text));
    parsedSlides.push({
      index: idx + 1,
      background: bgHex,
      title: flatParagraphs[0] || `شريحة ${idx + 1}`,
      bullets: flatParagraphs.slice(1, 6),
      texts,
      images,
      tables,
    });
  }

  return {
    fileName,
    slideWidth: Number((slideW / 914400).toFixed(2)),
    slideHeight: Number((slideH / 914400).toFixed(2)),
    slideCount: parsedSlides.length,
    slides: parsedSlides,
  };
}

export function mountSlideforgeRoutes(app: Express): void {
  // Redirect /slideforge -> /slideforge/ (matching exam_editor pattern)
  app.use('/slideforge', (req: Request, res: Response, next: NextFunction) => {
    const rawPath = req.originalUrl.split('?')[0];
    if (rawPath === '/slideforge') {
      const qsIndex = req.originalUrl.indexOf('?');
      const qs = qsIndex >= 0 ? req.originalUrl.slice(qsIndex) : '';
      res.redirect(302, `/slideforge/${qs}`);
      return;
    }
    next();
  });

  // Static pages & assets for Slideforge (exact original URLs and /slideforge/*)
  app.get(['/slideforge/', '/slideforge/index.html', '/studio', '/studio/'], (_req, res) => {
    serveSlideforgeStatic(res, 'index.html');
  });

  app.get(['/styles.css', '/slideforge/styles.css'], (_req, res) => {
    serveSlideforgeStatic(res, 'styles.css');
  });
  app.get(['/app.js', '/slideforge/app.js'], (_req, res) => {
    serveSlideforgeStatic(res, 'app.js');
  });
  app.get(['/icons.js', '/slideforge/icons.js'], (_req, res) => {
    serveAbsoluteFile(res, SLIDEFORGE_SHARED_ICONS);
  });
  app.get(['/sample-deck.json', '/slideforge/sample-deck.json'], (_req, res) => {
    serveSlideforgeStatic(res, 'sample-deck.json');
  });
  app.get(['/slideforge-logo.svg', '/slideforge/slideforge-logo.svg'], (_req, res) => {
    serveSlideforgeStatic(res, 'slideforge-logo.svg');
  });
  app.get(['/manus-routes.json', '/slideforge/manus-routes.json'], (_req, res) => {
    serveSlideforgeStatic(res, 'manus-routes.json');
  });

  // Slideforge Canva Service App routes (/api/canva/*)
  app.use('/api/canva', async (req: Request, res: Response, next: NextFunction) => {
    let pathname: string;
    try {
      pathname = decodeURIComponent(new URL(req.originalUrl, 'http://localhost').pathname);
    } catch {
      send(res, 400, { ok: false, error: 'رابط غير صالح.' });
      return;
    }
    const handled = await handleCanvaRoute(req, res, pathname, {
      canva,
      readBody,
      send,
      OUT: SLIDEFORGE_OUT,
      safeName,
      validateDeck,
    });
    if (handled === false) {
      next();
    }
  });

  // Slideforge /api/health
  app.get('/api/health', (_req, res) => {
    send(res, 200, { ok: true, service: 'slideforge', time: new Date().toISOString() });
  });

  // Slideforge /api/sample
  app.get('/api/sample', (_req, res) => {
    serveSlideforgeStatic(res, 'sample-deck.json');
  });

  // Slideforge /api/view-pptx (inspect & preview any uploaded PPTX up to 25MB)
  app.post('/api/view-pptx', async (req, res) => {
    try {
      const p = JSON.parse(await readBody(req));
      const rawB64 = String(p.pptxBase64 || '').trim();
      const base64 = rawB64.includes(',') ? rawB64.split(',')[1] : rawB64;
      if (!base64 || base64.length > 36 * 1024 * 1024) {
        throw Error('ملف PowerPoint غير صالح أو يتجاوز الحد المسموح (25MB).');
      }
      const buf = Buffer.from(base64, 'base64');
      const result = await parsePptxForViewer(buf, String(p.fileName || 'presentation.pptx'));
      send(res, 200, { ok: true, ...result });
    } catch (e) {
      const msg = e instanceof Error ? e.message : 'تعذّر قراءة ملف PowerPoint.';
      send(res, 400, { ok: false, error: msg || 'تعذّر قراءة ملف PowerPoint.' });
    }
  });

  // Slideforge /api/theme (reads raw body before express.json)
  app.post('/api/theme', async (req, res) => {
    try {
      const p = JSON.parse(await readBody(req));
      const encoded = String(p.pptxBase64 || '').trim();
      if (!/^[A-Za-z0-9+/]+={0,2}$/.test(encoded) || encoded.length % 4 !== 0 || encoded.length > 21 * 1024 * 1024) {
        throw Error('ملف قالب PowerPoint غير صالح أو كبير جدًا.');
      }
      const theme = await extractTheme(Buffer.from(encoded, 'base64'), p.fileName || 'قالب مخصص');
      send(res, 200, { ok: true, theme });
    } catch (e) {
      const msg = e instanceof Error ? e.message : 'تعذّر قراءة نسق القالب.';
      send(res, 400, { ok: false, error: msg || 'تعذّر قراءة نسق القالب.' });
    }
  });

  // Slideforge /api/convert (fast local + schema AI + unified visual/icon + immediate PPTX export)
  app.post('/api/convert', async (req, res) => {
    try {
      const p = JSON.parse(await readBody(req));
      const source = p.sourceType || 'text';
      const targetSlides = Math.min(20, Math.max(3, Math.round(Number(p.targetSlides) || 8)));
      const template = p.template === 'custom' ? 'custom' : palettes[p.template] ? p.template : 'azure';
      const customTheme = template === 'custom' ? normalizeCustomTheme(p.customTheme) : null;
      if (template === 'custom' && !customTheme) throw Error('أعد رفع قالب PowerPoint قبل استخدامه.');
      const resolvedTheme = paletteFor(template, customTheme);
      let raw = String(p.text || '');
      if (source === 'html') raw = htmlToText(p.html);
      if (source === 'pdf') {
        if (typeof p.pdfBase64 !== 'string' || !/^data:application\/pdf;base64,/.test(p.pdfBase64)) {
          throw Error('ارفع ملف PDF صالحًا أولًا.');
        }
        const buf = Buffer.from(p.pdfBase64.split(',')[1], 'base64');
        if (buf.length > 15 * 1024 * 1024) throw Error('حجم ملف PDF يجب ألا يتجاوز 15MB.');
        raw = await runPdfBuffer(buf);
      }
      if (!raw.trim()) {
        throw Error(
          source === 'pdf'
            ? 'لم نعثر على نص داخل PDF. إذا كان المستند ممسوحًا ضوئيًا فجرّب نسخة قابلة للبحث.'
            : 'لم يتم العثور على محتوى قابل للتحويل.'
        );
      }
      let ai = false;
      let aiWarning = '';
      let deck: SlideforgeSlide[];
      const hasAnyAi = Boolean((process.env.MANUS_API_URL && process.env.MANUS_API_KEY) || getSlideforgeGeminiClient());
      if (hasAnyAi && p.fastMode !== true) {
        try {
          deck = await requestAiDeck(raw, source, template, targetSlides);
          ai = true;
        } catch (aiErr) {
          aiWarning = aiErr instanceof Error ? aiErr.message : 'تم استخدام المنظم المحلي السريع.';
          console.error({ stage: 'requestAiDeck', error: aiWarning });
          deck = fallbackDeck(raw, source, targetSlides);
        }
      } else {
        deck = fallbackDeck(raw, source, targetSlides);
      }
      deck = enrichDeckDesign(deck.slice(0, 30), resolvedTheme);

      // Link manual user assets by targetSlide / keyword match before visuals check
      applyUserAssets(deck, p.images);

      let visualStatus: VisualStatus = {
        requested: 0,
        generated: 0,
        failed: 0,
        configured: Boolean(process.env.MANUS_API_URL && process.env.MANUS_API_KEY),
        mode: p.autoVisuals === false ? 'disabled' : 'local-svg',
        errors: [],
      };
      if (p.autoVisuals !== false) {
        visualStatus = await addVisuals(deck, resolvedTheme, { generateAiImages: p.generateAiImages === true });
      }

      validateDeck(deck);

      // Generate ready-to-download PowerPoint & JSON in the exact same request so the file appears immediately
      let exported: { pptx: { url: string; fileName: string }; json: { url: string; fileName: string } } | null = null;
      if (p.autoExport !== false) {
        exported = await exportDeckFiles(deck, template, p.autoVisuals !== false, customTheme);
      }

      send(res, 200, {
        ok: true,
        deck,
        template,
        customTheme,
        targetSlides,
        ai,
        ...(aiWarning ? { aiWarning } : {}),
        visualStatus,
        source,
        ...(exported ? exported : {}),
      });
    } catch (e) {
      const msg = e instanceof Error ? e.message : 'تعذّر تحويل المحتوى.';
      send(res, 400, { ok: false, error: msg || 'تعذّر تحويل المحتوى.' });
    }
  });

  // Slideforge /api/export (reads raw body before express.json)
  app.post('/api/export', async (req, res) => {
    try {
      const p = JSON.parse(await readBody(req));
      const deck = validateDeck(p);
      const template = p.template === 'custom' ? 'custom' : palettes[p.template] ? p.template : 'azure';
      const customTheme = template === 'custom' ? normalizeCustomTheme(p.customTheme) : null;
      if (template === 'custom' && !customTheme) throw Error('أعد رفع قالب PowerPoint قبل التصدير.');
      const resolvedTheme = paletteFor(template, customTheme);
      const enriched = enrichDeckDesign(deck, resolvedTheme);
      // Apply user assets server-side inside /api/export too!
      applyUserAssets(enriched, p.assets || p.images);
      const exported = await exportDeckFiles(enriched, template, p.autoVisuals !== false, customTheme);
      send(res, 200, {
        ok: true,
        ...exported,
      });
    } catch (e) {
      const msg = e instanceof Error ? e.message : 'فشل تصدير العرض.';
      send(res, 400, { ok: false, error: msg || 'فشل تصدير العرض.' });
    }
  });

  // Slideforge /downloads/:id/:filename
  app.get('/downloads/:id/:filename', (req, res) => {
    let pathname: string;
    try {
      pathname = decodeURIComponent(new URL(req.originalUrl, 'http://localhost').pathname);
    } catch {
      send(res, 400, { ok: false, error: 'رابط غير صالح.' });
      return;
    }
    downloadSlideforgeFile(res, pathname);
  });
}
