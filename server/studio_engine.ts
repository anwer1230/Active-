import fs from 'fs';
import path from 'path';
import { createHash } from 'crypto';
import { execFile, spawn } from 'child_process';
import { once } from 'events';
import { promisify } from 'util';
import { MsEdgeTTS, OUTPUT_FORMAT, ProsodyOptions } from 'msedge-tts';
import PptxGenJS from 'pptxgenjs';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import * as cheerio from 'cheerio';
import { getDocumentProxy } from 'unpdf';
import { createCanvas, GlobalFonts, loadImage } from '@napi-rs/canvas';
import { PDFDocument } from 'pdf-lib';
import { GoogleGenAI } from '@google/genai';

const execFileAsync = promisify(execFile);

export interface SlideDiagram {
  kind: 'dns' | 'url' | 'html_element';
  headerText?: string;
  urlText?: string;
  nodes?: Array<{ label: string; icon?: string; color?: string; bg?: string }>;
  footerLeft?: string;
  footerRight?: string;
}

export interface HtmlExtractedTheme {
  name: string;
  colors: ThemeColors;
  fontName: string;
  coverSubtitleColor?: string;
  iconBg?: string;
  iconColor?: string;
  bulletIconColor?: string;
  footerColor?: string;
  borderTopColor?: string;
}

export interface SlideChartSeries {
  name: string;
  values: number[];
}

export interface SlideItem {
  title: string;
  bullets: string[];
  slide_type?: string;
  subtitle?: string;
  icon?: string;
  footer_left?: string;
  footer_number?: string;
  cover_meta?: string[];
  diagram?: SlideDiagram;
  image_data?: string;
  table_data?: string[][];
  chart_type?: 'bar' | 'line' | 'pie' | string;
  chart_labels?: string[];
  chart_values?: number[];
  chart_series?: SlideChartSeries[];
  chart_title?: string;
  notes?: string;
  adjusted_title_font_pt?: number;
  adjusted_body_font_pt?: number;
  adjusted_para_space_pt?: number;
  overflow_fixed?: boolean;
}

export interface OverflowReportItem {
  slide_index: number;
  title: string;
  area: 'title' | 'body';
  estimated_height_in: number;
  available_height_in: number;
  estimated_lines: number;
  max_lines: number;
  action: 'none' | 'scaled_font' | 'split_slide';
  original_font_pt: number;
  final_font_pt: number;
}

export interface OverflowReport {
  enabled: boolean;
  checked_slides: number;
  overflows_detected: number;
  font_adjustments: number;
  auto_splits: number;
  all_clear: boolean;
  items: OverflowReportItem[];
}

export interface ThemeColors {
  primary: string;
  secondary: string;
  accent: string;
  bg: string;
  card_bg: string;
  text_dark: string;
  text_light: string;
}

export interface StudioCanvaTemplate {
  id: string;
  canva_id?: string;
  name: string;
  category: string;
  source: string;
  theme_color?: string;
  layout: string;
  font_name?: string;
  font_family?: string;
  heading_font?: string;
  description: string;
  colors: ThemeColors;
  canva_url?: string;
  preview_image?: string;
  safe_preview_data_url?: string;
  fallback_preview_data_url?: string;
  badge_text?: string;
}

export const PRESENTATION_CANVA_TEMPLATES: StudioCanvaTemplate[] = [
  {
    id: 'canva_exec_navy',
    name: 'كانفا — العرض التنفيذي الكلاسيكي',
    category: 'أعمال',
    source: 'Canva Presentations',
    theme_color: 'blue',
    layout: 'split_accent',
    font_name: 'Dubai',
    description: 'تصميم مؤسسي أنيق بدرجات الكحلي والذهبي الدافئ مثالي لتقارير الإدارة والخطط الاستراتيجية.',
    colors: {
      primary: '#0F2942',
      secondary: '#1D4E89',
      accent: '#F59E0B',
      bg: '#F8FAFC',
      card_bg: '#FFFFFF',
      text_dark: '#0F172A',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/templates/business/',
  },
  {
    id: 'canva_coral_pitch',
    name: 'كانفا — عرض الشركات الناشئة المرجاني',
    category: 'تسويق',
    source: 'Canva Pitch Deck',
    theme_color: 'red',
    layout: 'modern_card',
    font_name: 'Dubai',
    description: 'أسلوب Pitch Deck حيوي ومقنع مناسب للعروض التسويقية وإطلاق المنتجات والخدمات.',
    colors: {
      primary: '#E11D48',
      secondary: '#9F1239',
      accent: '#FB7185',
      bg: '#FFF1F2',
      card_bg: '#FFFFFF',
      text_dark: '#1F2937',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/templates/pitch-deck/',
  },
  {
    id: 'canva_sage_academic',
    name: 'كانفا — الأكاديمي الهادئ (Sage)',
    category: 'تعليمي',
    source: 'Canva Education',
    theme_color: 'green',
    layout: 'minimal_clean',
    font_name: 'Traditional Arabic',
    description: 'تنسيق تعليمي وبحثي مريح للعين مع وضوح عالٍ للنصوص والجداول الأكاديمية.',
    colors: {
      primary: '#166534',
      secondary: '#14532D',
      accent: '#10B981',
      bg: '#F2FBF5',
      card_bg: '#FFFFFF',
      text_dark: '#14261C',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/templates/education/',
  },
  {
    id: 'canva_teal_modern',
    name: 'كانفا — كانفا فيروزي تقني حديث',
    category: 'تقنية',
    source: 'Canva Creative',
    theme_color: 'blue',
    layout: 'modern_card',
    font_name: 'Dubai',
    description: 'هوية كانفا الفيروزية الممزوجة بالأزرق العميق للعروض التقنية والتحول الرقمي.',
    colors: {
      primary: '#008B94',
      secondary: '#0F3D5E',
      accent: '#00C4CC',
      bg: '#F0FDFA',
      card_bg: '#FFFFFF',
      text_dark: '#0F172A',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/templates/technology/',
  },
  {
    id: 'canva_dark_midnight',
    name: 'كانفا — الليلي الاحترافي (Dark Pitch)',
    category: 'تقنية',
    source: 'Canva Dark Studio',
    theme_color: 'purple',
    layout: 'dark_pitch',
    font_name: 'Dubai',
    description: 'خلفية داكنة فاخرة تبرز النصوص البيضاء والبنفسجية بوضوح درامي مبهر.',
    colors: {
      primary: '#6366F1',
      secondary: '#1E1B4B',
      accent: '#38BDF8',
      bg: '#0F172A',
      card_bg: '#1E293B',
      text_dark: '#F8FAFC',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/templates/modern/',
  },
  {
    id: 'canva_royal_gold',
    name: 'كانفا — الملكي الفاخر والذهبي',
    category: 'فاخر',
    source: 'Canva Luxury',
    theme_color: 'purple',
    layout: 'split_accent',
    font_name: 'Traditional Arabic',
    description: 'تنسيق رسمي راقٍ بالبنفسجي العميق ولمسات ذهبية للمناسبات والتقارير العليا.',
    colors: {
      primary: '#4C1D95',
      secondary: '#2E1065',
      accent: '#F59E0B',
      bg: '#FAF5FF',
      card_bg: '#FFFFFF',
      text_dark: '#1E1B4B',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/templates/creative/',
  },
  {
    id: 'canva_minimal_editorial',
    name: 'كانفا — المينيمال التحريري الأنيق',
    category: 'أعمال',
    source: 'Canva Minimalist',
    theme_color: 'blue',
    layout: 'minimal_clean',
    font_name: 'Simplified Arabic',
    description: 'مساحات بيضاء واسعة مع خطوط عربية واضحة وشريط جانبي هادئ للتركيز على الأفكار.',
    colors: {
      primary: '#1E293B',
      secondary: '#334155',
      accent: '#2563EB',
      bg: '#FFFFFF',
      card_bg: '#F8FAFC',
      text_dark: '#0F172A',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/templates/minimalist/',
  },
  {
    id: 'canva_sunset_creative',
    name: 'كانفا — الإبداعي الدافئ (Sunset)',
    category: 'إبداعي',
    source: 'Canva Creative',
    theme_color: 'red',
    layout: 'modern_card',
    font_name: 'Dubai',
    description: 'ألوان دافئة مشرقة بالبرتقالي والمرجاني تجذب الانتباه في ورش العمل والمبادرات.',
    colors: {
      primary: '#EA580C',
      secondary: '#9A3412',
      accent: '#FBBF24',
      bg: '#FFF7ED',
      card_bg: '#FFFFFF',
      text_dark: '#27150A',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/templates/aesthetic/',
  },
  {
    id: 'canva_data_infographic',
    name: 'كانفا — تحليل البيانات والإنفوجرافيك',
    category: 'أعمال',
    source: 'Canva Data Deck',
    theme_color: 'blue',
    layout: 'modern_card',
    font_name: 'Dubai',
    description: 'مخصص لعرض الإحصائيات والجداول والمؤشرات المالية والرسوم البيانية بوضوح فائق.',
    colors: {
      primary: '#2563EB',
      secondary: '#1E40AF',
      accent: '#06B6D4',
      bg: '#EFF6FF',
      card_bg: '#FFFFFF',
      text_dark: '#0F172A',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/templates/infographic/',
  },
  {
    id: 'canva_islamic_heritage',
    name: 'كانفا — التراث العربي والوقار',
    category: 'تعليمي',
    source: 'Canva Arabic',
    theme_color: 'green',
    layout: 'split_accent',
    font_name: 'Traditional Arabic',
    description: 'مستوحى من الزمردي والذهبي العربي للبحوث الإسلامية والتاريخية والأدبية.',
    colors: {
      primary: '#065F46',
      secondary: '#064E3B',
      accent: '#D97706',
      bg: '#FBFBF7',
      card_bg: '#FFFFFF',
      text_dark: '#1C241E',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/presentations/',
  },
  {
    id: 'canva_edu_royal_emerald',
    name: 'كانفا — التوثيق الملكي الزمردي والذهبي',
    category: 'شواهد وتقارير',
    source: 'Canva Education Studio',
    theme_color: 'green',
    layout: 'split_accent',
    font_name: 'Cairo',
    description: 'تصميم رسمي فاخر بالزمردي السعودي والذهبي مثالي لملفات الشواهد والتقارير المدرسية.',
    colors: {
      primary: '#14532D',
      secondary: '#0F766E',
      accent: '#D97706',
      bg: '#F4FBF7',
      card_bg: '#FFFFFF',
      text_dark: '#14261C',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/templates/s/education-report/',
  },
  {
    id: 'canva_edu_saudi_emerald',
    name: 'كانفا — الأخضر التعليمي الرسمي (المملكة)',
    category: 'شواهد وتقارير',
    source: 'Canva Education KSA',
    theme_color: 'green',
    layout: 'split_accent',
    font_name: 'Cairo',
    description: 'تصميم رسمي فاخر بالزمردي السعودي والذهبي مثالي لملفات الشواهد والتقارير المدرسية.',
    colors: {
      primary: '#14532D',
      secondary: '#0F766E',
      accent: '#D97706',
      bg: '#F4FBF7',
      card_bg: '#FFFFFF',
      text_dark: '#14261C',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/templates/s/education-report/',
  },
  {
    id: 'canva_edu_lavender_charm',
    name: 'كانفا — اللافندر التربوي الراقي',
    category: 'شواهد وتقارير',
    source: 'Canva Portfolio',
    theme_color: 'purple',
    layout: 'modern_card',
    font_name: 'Cairo',
    description: 'ألوان اللافندر والبنفسجي الهادئ المصممة خصيصاً لسجلات شواهد الأداء الوظيفي.',
    colors: {
      primary: '#6D28D9',
      secondary: '#4C1D95',
      accent: '#C084FC',
      bg: '#FAF7FF',
      card_bg: '#FFFFFF',
      text_dark: '#1E1B4B',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/templates/s/teacher-portfolio/',
  },
  {
    id: 'canva_edu_navy_ceremony',
    name: 'كانفا — التقرير المدرسي الرسمي (الكحلي والذهبي)',
    category: 'شواهد وتقارير',
    source: 'Canva Reports',
    theme_color: 'blue',
    layout: 'split_accent',
    font_name: 'Cairo',
    description: 'هوية رسمية متوازنة بالكحلي العميق مع لمسات ذهبية لتقارير الأنشطة والمبادرات.',
    colors: {
      primary: '#1E3A8A',
      secondary: '#0F172A',
      accent: '#F59E0B',
      bg: '#F8FAFC',
      card_bg: '#FFFFFF',
      text_dark: '#0F172A',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/templates/s/school-report/',
  },
  {
    id: 'canva_edu_rose_bloom',
    name: 'كانفا — الإبداع التربوي الوردي الناعم',
    category: 'تعليمي',
    source: 'Canva Creative Edu',
    theme_color: 'red',
    layout: 'modern_card',
    font_name: 'Cairo',
    description: 'تدرجات وردية وعنابية أنيقة تمنح ملفات المعلمات طابعاً جمالياً مرتباً للطباعة.',
    colors: {
      primary: '#9D174D',
      secondary: '#831843',
      accent: '#EC4899',
      bg: '#FDF2F8',
      card_bg: '#FFFFFF',
      text_dark: '#3B0764',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/templates/s/aesthetic-report/',
  },
  {
    id: 'canva_edu_turquoise_modern',
    name: 'كانفا — ملف الإنجاز الفيروزي العصري',
    category: 'تعليمي',
    source: 'Canva Modern',
    theme_color: 'blue',
    layout: 'modern_card',
    font_name: 'Cairo',
    description: 'تصميم عصري بالفيروزي والأزرق السماوي يبرز الصور والباركود بوضوح عالٍ.',
    colors: {
      primary: '#0F766E',
      secondary: '#134E4A',
      accent: '#14B8A6',
      bg: '#F0FDFA',
      card_bg: '#FFFFFF',
      text_dark: '#132A2E',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/templates/s/modern-portfolio/',
  },
  {
    id: 'canva_edu_sand_classic',
    name: 'كانفا — الكلاسيكي الدافئ والذهبي للوثائق',
    category: 'فاخر',
    source: 'Canva Classic Docs',
    theme_color: 'red',
    layout: 'minimal_clean',
    font_name: 'Amiri',
    description: 'إطارات تراثية دافئة بالذهبي والعسلي تمنح الشواهد والتقارير فخامة كلاسيكية عند الطباعة.',
    colors: {
      primary: '#92400E',
      secondary: '#78350F',
      accent: '#D97706',
      bg: '#FFFBEB',
      card_bg: '#FFFFFF',
      text_dark: '#291807',
      text_light: '#FFFFFF',
    },
    canva_url: 'https://www.canva.com/templates/s/certificate-document/',
  },
];

const CLASSIC_THEMES: Record<string, ThemeColors & { name: string; font_name: string }> = {
  blue: {
    name: 'أزرق احترافي',
    primary: '#1E3A8A',
    secondary: '#1D4ED8',
    accent: '#F59E0B',
    bg: '#F5F7FF',
    card_bg: '#FFFFFF',
    text_dark: '#1A1A2E',
    text_light: '#FFFFFF',
    font_name: 'Traditional Arabic',
  },
  green: {
    name: 'أخضر طبيعي',
    primary: '#119955',
    secondary: '#007A3D',
    accent: '#D97706',
    bg: '#F0FBF4',
    card_bg: '#FFFFFF',
    text_dark: '#1A2E1A',
    text_light: '#FFFFFF',
    font_name: 'Traditional Arabic',
  },
  red: {
    name: 'أحمر حيوي',
    primary: '#E53935',
    secondary: '#B71C1C',
    accent: '#FFCC02',
    bg: '#FDF2F2',
    card_bg: '#FFFFFF',
    text_dark: '#2E1A1A',
    text_light: '#FFFFFF',
    font_name: 'Traditional Arabic',
  },
  purple: {
    name: 'بنفسجي ملكي',
    primary: '#6A1B9A',
    secondary: '#4A148C',
    accent: '#FFD700',
    bg: '#F8F0FF',
    card_bg: '#FFFFFF',
    text_dark: '#1A1A2E',
    text_light: '#FFFFFF',
    font_name: 'Traditional Arabic',
  },
};

export function resolveColors(
  themeId: string,
  customTemplates: StudioCanvaTemplate[] = []
): { name: string; colors: ThemeColors; fontName: string; layout: string } {
  const canva = [...customTemplates, ...PRESENTATION_CANVA_TEMPLATES].find((t) => t.id === themeId);
  if (canva) {
    return {
      name: canva.name,
      colors: canva.colors,
      fontName: canva.font_name || canva.font_family || 'Dubai',
      layout: canva.layout || 'modern_card',
    };
  }
  const classic = CLASSIC_THEMES[themeId] || CLASSIC_THEMES.blue;
  return { name: classic.name, colors: classic, fontName: classic.font_name, layout: 'modern_card' };
}

function stripHash(hex: string): string {
  return (hex || '#1E3A8A').replace('#', '').toUpperCase();
}

let _cachedGeminiKey = '';
let _cachedGeminiClient: GoogleGenAI | null = null;

export function getGeminiClient(): GoogleGenAI | null {
  const key = (process.env.GEMINI_API_KEY || '').trim();
  if (!key || key === 'MY_GEMINI_API_KEY') return null;
  if (_cachedGeminiClient && _cachedGeminiKey === key) return _cachedGeminiClient;
  try {
    _cachedGeminiClient = new GoogleGenAI({
      apiKey: key,
      httpOptions: { headers: { 'User-Agent': 'aistudio-build' }, timeout: 5500 },
    });
    _cachedGeminiKey = key;
    return _cachedGeminiClient;
  } catch {
    return null;
  }
}

async function withTimeout<T>(promise: Promise<T>, timeoutMs: number): Promise<T> {
  let timer: NodeJS.Timeout | undefined;
  try {
    return await Promise.race([
      promise,
      new Promise<T>((_resolve, reject) => {
        timer = setTimeout(() => reject(new Error(`Timeout after ${timeoutMs}ms`)), timeoutMs);
      }),
    ]);
  } finally {
    if (timer) clearTimeout(timer);
  }
}

export function buildPipelineMetrics(opts: {
  operation: string;
  stages: Array<{ key: string; stage: string; shortName: string; duration_ms: number }>;
  wordCount: number;
  itemsCount: number;
  provider: string;
}) {
  const total_ms = opts.stages.reduce((acc, s) => acc + Math.max(1, s.duration_ms), 0);
  const words_per_sec = total_ms > 0 ? Math.round((opts.wordCount / (total_ms / 1000)) * 10) / 10 : 0;
  return {
    operation: opts.operation,
    provider: opts.provider,
    status: 'done',
    total_ms,
    word_count: opts.wordCount,
    words_per_sec,
    items_count: opts.itemsCount,
    stages: opts.stages.map((s) => ({ ...s, status: 'done' })),
  };
}

function normalizeArabicDigits(input: string): string {
  const arabicNums = '٠١٢٣٤٥٦٧٨٩';
  const easternNums = '۰۱۲۳۴۵۶۷۸۹';
  return String(input || '')
    .replace(/[٠-٩]/g, (d) => String(arabicNums.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String(easternNums.indexOf(d)))
    .replace(/٫/g, '.')
    .replace(/٬/g, '');
}

function inferChartType(labels: string[], values: number[], preferred?: string): 'bar' | 'line' | 'pie' {
  const pref = String(preferred || 'auto').toLowerCase();
  if (pref === 'bar' || pref === 'line' || pref === 'pie') return pref;
  const joined = labels.join(' ');
  const isTimeSeries =
    labels.length >= 3 &&
    (/^(20\d{2}|19\d{2}|14\d{2})$/.test(labels[0].trim()) ||
      /ربع|شهر|يناير|فبراير|مارس|أبريل|مايو|يونيو|يوليو|أغسطس|سبتمبر|أكتوبر|نوفمبر|ديسمبر|Q[1-4]|عام|سنة/i.test(joined));
  if (isTimeSeries) return 'line';
  const sum = values.reduce((a, b) => a + Math.abs(b), 0);
  if (labels.length >= 2 && labels.length <= 6 && sum >= 95 && sum <= 105) return 'pie';
  return 'bar';
}

export function extractEditableChartsFromText(
  text: string,
  preferredChartType: string = 'auto',
  titleHint: string = ''
): SlideItem[] {
  const normalized = normalizeArabicDigits(text);
  const lines = normalized
    .split(/\r?\n+/)
    .map((l) => l.trim())
    .filter(Boolean);

  const charts: SlideItem[] = [];

  // 1) Check pipe/tab-delimited numeric tables first (supports multi-series)
  let tableBlock: string[][] = [];
  let blockHeading = titleHint || 'تحليل البيانات والمؤشرات';
  const flushTableBlock = () => {
    if (tableBlock.length >= 3) {
      const header = tableBlock[0];
      const dataRows = tableBlock.slice(1).filter((r) => r.length >= 2);
      const labels: string[] = [];
      const seriesCount = Math.min(4, Math.max(1, (header.length || 2) - 1));
      const seriesValues: number[][] = Array.from({ length: seriesCount }, () => []);
      for (const row of dataRows.slice(0, 10)) {
        const lbl = row[0].trim();
        if (!lbl) continue;
        const nums = Array.from({ length: seriesCount }, (_v, idx) => {
          const raw = (row[idx + 1] || '').replace(/[^\d.-]/g, '');
          const n = parseFloat(raw);
          return Number.isFinite(n) ? n : NaN;
        });
        if (nums.some((n) => Number.isFinite(n))) {
          labels.push(lbl.slice(0, 32));
          nums.forEach((n, si) => seriesValues[si].push(Number.isFinite(n) ? n : 0));
        }
      }
      if (labels.length >= 2) {
        const series: SlideChartSeries[] = seriesValues.map((vals, si) => ({
          name: (header[si + 1] || `السلسلة ${si + 1}`).trim().slice(0, 28),
          values: vals,
        }));
        const cType = inferChartType(labels, series[0].values, preferredChartType);
        charts.push({
          title: blockHeading.slice(0, 64),
          bullets: [],
          slide_type: 'chart',
          chart_type: cType,
          chart_title: blockHeading.slice(0, 48),
          chart_labels: labels,
          chart_values: series[0].values,
          chart_series: series,
        });
      }
    }
    tableBlock = [];
  };

  for (const line of lines) {
    if (/^[|].*[|]$/.test(line) || (line.includes('|') && line.split('|').length >= 2) || line.includes('\t')) {
      const sep = line.includes('|') ? '|' : '\t';
      const cols = line
        .split(sep)
        .map((c) => c.trim())
        .filter((c, i, arr) => !(c === '' && (i === 0 || i === arr.length - 1)));
      if (cols.every((c) => /^[-:]+$/.test(c))) continue;
      if (cols.length >= 2) {
        tableBlock.push(cols);
        continue;
      }
    }
    flushTableBlock();
    if (!/\d/.test(line) && line.length <= 65) {
      blockHeading = line.replace(/[:：\-•●]+$/, '').trim() || blockHeading;
    }
  }
  flushTableBlock();
  if (charts.length > 0) return charts.slice(0, 2);

  // 2) Extract Label: Number / Label - 85% / Label (42) pairs grouped by heading
  interface MetricGroup {
    heading: string;
    labels: string[];
    values: number[];
  }
  const groups: MetricGroup[] = [];
  let currentGroup: MetricGroup = {
    heading: titleHint || 'المؤشرات الرقمية والتمثيل البياني',
    labels: [],
    values: [],
  };

  const pushGroup = () => {
    if (currentGroup.labels.length >= 2) {
      groups.push(currentGroup);
    }
    currentGroup = {
      heading: 'مؤشرات الأداء والمقارنة',
      labels: [],
      values: [],
    };
  };

  const candidateClauses = lines.flatMap((ln) =>
    ln.length > 90 ? ln.split(/[،؛]\s*/).map((s) => s.trim()).filter(Boolean) : [ln]
  );

  for (const clause of candidateClauses) {
    const clean = clause.replace(/^[-•●▪\d.)]+\s*/, '').trim();
    if (!clean) continue;

    // Heading candidate without digits
    if (!/\d/.test(clean) && clean.length >= 4 && clean.length <= 68) {
      if (currentGroup.labels.length >= 2) {
        pushGroup();
      }
      currentGroup.heading = clean.replace(/[:：]+$/, '').trim();
      continue;
    }

    // Match: "Label: 85.5%" or "Label - 120" or "Label = 450" or "Label بنسبة 78%" or "Label (88%)"
    const m =
      clean.match(/^([^\d:：=\-—–()]{2,48}?)\s*(?:[:：=\-—–]|بنسبة|بمقدار|بلغت|بلغ|تصل إلى|بقيمة|نحو)\s*(-?\d+(?:\.\d+)?)\s*(?:%|٪|ألف|مليون|ريال|دولار|نقطة|طالب|مشروع)?\b/i) ||
      clean.match(/^([^\d()]{2,44}?)\s*\((-?\d+(?:\.\d+)?)\s*(?:%|٪)?\)/i) ||
      clean.match(/^((?:20\d{2}|14\d{2}|Q[1-4]))\s*[:：\-—–]\s*(-?\d+(?:\.\d+)?)/i);

    if (m) {
      const label = m[1].replace(/[:：\-—–]+$/, '').trim();
      const val = parseFloat(m[2]);
      if (label.length >= 2 && Number.isFinite(val)) {
        if (currentGroup.labels.length >= 8) {
          pushGroup();
        }
        currentGroup.labels.push(label.slice(0, 32));
        currentGroup.values.push(val);
      }
    }
  }
  pushGroup();

  for (const g of groups.slice(0, 2)) {
    const cType = inferChartType(g.labels, g.values, preferredChartType);
    charts.push({
      title: g.heading.slice(0, 64),
      bullets: [],
      slide_type: 'chart',
      chart_type: cType,
      chart_title: g.heading.slice(0, 48),
      chart_labels: g.labels,
      chart_values: g.values,
      chart_series: [{ name: g.heading.slice(0, 28) || 'القيم', values: g.values }],
    });
  }

  return charts;
}

function wrapMeasureLineCount(text: string, boxWidthIn: number, fontSizePt: number): number {
  const clean = String(text || '').trim();
  if (!clean) return 1;
  // Average glyph width in inches calibrated for Arabic + Latin proportional fonts (Dubai/Cairo/Arial)
  const avgCharWIn = Math.max(0.055, (fontSizePt * 0.49) / 72);
  const usableWIn = Math.max(1.2, boxWidthIn - 0.14);
  const maxCharsPerLine = Math.max(8, Math.floor(usableWIn / avgCharWIn));

  const hardLines = clean.split(/\r?\n/);
  let totalLines = 0;
  for (const hl of hardLines) {
    const words = hl.trim().split(/\s+/).filter(Boolean);
    if (words.length === 0) {
      totalLines += 1;
      continue;
    }
    let curLen = 0;
    let linesForPara = 1;
    for (const w of words) {
      const wLen = w.length;
      if (curLen === 0) {
        if (wLen > maxCharsPerLine) {
          linesForPara += Math.floor((wLen - 1) / maxCharsPerLine);
          curLen = wLen % maxCharsPerLine || maxCharsPerLine;
        } else {
          curLen = wLen;
        }
      } else if (curLen + 1 + wLen <= maxCharsPerLine) {
        curLen += 1 + wLen;
      } else {
        linesForPara += 1;
        if (wLen > maxCharsPerLine) {
          linesForPara += Math.floor((wLen - 1) / maxCharsPerLine);
          curLen = wLen % maxCharsPerLine || maxCharsPerLine;
        } else {
          curLen = wLen;
        }
      }
    }
    totalLines += linesForPara;
  }
  return Math.max(1, totalLines);
}

function estimateBulletsHeightIn(
  bullets: string[],
  boxWidthIn: number,
  fontSizePt: number,
  paraSpacePt: number
): { totalHeightIn: number; totalLines: number } {
  const lineHeightIn = (fontSizePt * 1.34) / 72;
  const spaceAfterIn = paraSpacePt / 72;
  let totalLines = 0;
  let totalHeightIn = 0.12; // top/bottom text box margin
  for (const b of bullets) {
    const lineCnt = wrapMeasureLineCount(`◆ ${b}`, boxWidthIn, fontSizePt);
    totalLines += lineCnt;
    totalHeightIn += lineCnt * lineHeightIn + spaceAfterIn;
  }
  return {
    totalHeightIn: Math.round(totalHeightIn * 100) / 100,
    totalLines,
  };
}

function splitLongBulletIfNeeded(bullet: string, maxChars: number = 220): string[] {
  const clean = bullet.trim();
  if (clean.length <= maxChars) return [clean];
  const parts = clean
    .split(/(?<=[.،؛!?])\s+/)
    .map((s) => s.trim())
    .filter(Boolean);
  if (parts.length <= 1) {
    const mid = Math.ceil(clean.length / 2);
    const sp = clean.indexOf(' ', mid);
    if (sp > 20 && sp < clean.length - 15) {
      return [clean.slice(0, sp).trim(), clean.slice(sp + 1).trim()];
    }
    return [clean];
  }
  const merged: string[] = [];
  let acc = '';
  for (const p of parts) {
    if (!acc) acc = p;
    else if (acc.length + 1 + p.length <= maxChars) acc += ' ' + p;
    else {
      merged.push(acc);
      acc = p;
    }
  }
  if (acc) merged.push(acc);
  return merged;
}

export function runSlideOverflowGuard(
  slides: SlideItem[],
  opts?: {
    enabled?: boolean;
    bodyFontSize?: number;
    hasImages?: boolean;
    titleBoxW?: number;
    titleBoxH?: number;
    bodyBoxW?: number;
    bodyBoxH?: number;
  }
): { slides: SlideItem[]; report: OverflowReport } {
  const enabled = opts?.enabled !== false;
  const baseBodyPt = Math.max(12, Math.min(34, opts?.bodyFontSize || 18));
  const titleBoxW = opts?.titleBoxW || 8.3;
  const titleBoxH = opts?.titleBoxH || 0.72;
  const defaultBodyW = opts?.bodyBoxW || 8.55;
  const defaultBodyH = opts?.bodyBoxH || 3.55;

  const reportItems: OverflowReportItem[] = [];
  const outSlides: SlideItem[] = [];
  let overflowsDetected = 0;
  let fontAdjustments = 0;
  let autoSplits = 0;

  if (!enabled) {
    return {
      slides: slides.map((s) => ({ ...s })),
      report: {
        enabled: false,
        checked_slides: slides.length,
        overflows_detected: 0,
        font_adjustments: 0,
        auto_splits: 0,
        all_clear: true,
        items: [],
      },
    };
  }

  for (let idx = 0; idx < slides.length; idx++) {
    const s = { ...slides[idx] };
    const isCover = idx === 0 || s.slide_type === 'title';

    // 1) Check Title Box Overflow
    const baseTitlePt = isCover ? 30 : 21;
    const titleLinesAtBase = wrapMeasureLineCount(s.title || '', isCover ? 8.3 : titleBoxW, baseTitlePt);
    const titleLineHIn = (baseTitlePt * 1.28) / 72;
    const availTitleH = isCover ? 1.05 : titleBoxH;
    const estTitleH = Math.round(titleLinesAtBase * titleLineHIn * 100) / 100;
    if (estTitleH > availTitleH) {
      let scaledTitlePt = baseTitlePt;
      const minTitlePt = isCover ? 22 : 16;
      while (scaledTitlePt > minTitlePt) {
        scaledTitlePt -= 1;
        const lc = wrapMeasureLineCount(s.title || '', isCover ? 8.3 : titleBoxW, scaledTitlePt);
        if (lc * ((scaledTitlePt * 1.28) / 72) <= availTitleH) break;
      }
      s.adjusted_title_font_pt = scaledTitlePt;
      s.overflow_fixed = true;
      overflowsDetected += 1;
      fontAdjustments += 1;
      reportItems.push({
        slide_index: outSlides.length + 1,
        title: s.title || `شريحة ${idx + 1}`,
        area: 'title',
        estimated_height_in: estTitleH,
        available_height_in: availTitleH,
        estimated_lines: titleLinesAtBase,
        max_lines: Math.max(1, Math.floor(availTitleH / titleLineHIn)),
        action: 'scaled_font',
        original_font_pt: baseTitlePt,
        final_font_pt: scaledTitlePt,
      });
    }

    // 2) Skip body overflow checks on cover/table/chart (or check bullets if non-chart/non-table)
    const isTable = s.slide_type === 'table' && Array.isArray(s.table_data) && s.table_data.length > 0;
    const isChart =
      s.slide_type === 'chart' &&
      ((Array.isArray(s.chart_series) && s.chart_series.length > 0) ||
        (Array.isArray(s.chart_labels) && s.chart_labels.length > 0));

    if (isCover || isTable || isChart || !Array.isArray(s.bullets) || s.bullets.length === 0) {
      outSlides.push(s);
      continue;
    }

    const hasDiagram = Boolean(s.diagram);
    const hasImg = Boolean(s.image_data || (opts?.hasImages && !hasDiagram));
    const boxW = hasImg ? Math.min(defaultBodyW, 5.4) : defaultBodyW;
    const boxH = hasDiagram ? Math.min(defaultBodyH, 1.08) : defaultBodyH;
    const rawBullets = s.bullets.map((b) => String(b || '').trim()).filter(Boolean);
    const normalizedBullets = rawBullets.flatMap((b) => splitLongBulletIfNeeded(b, hasImg ? 160 : 230));

    const startFont = hasDiagram
      ? Math.min(16, baseBodyPt)
      : normalizedBullets.length >= 7
        ? Math.max(13, baseBodyPt - 3)
        : normalizedBullets.length >= 5
          ? Math.max(14, baseBodyPt - 2)
          : baseBodyPt;
    const startSpace = normalizedBullets.length >= 6 ? 6 : 10;

    const initialMeasure = estimateBulletsHeightIn(normalizedBullets, boxW, startFont, startSpace);
    const maxLinesAtStart = Math.max(1, Math.floor((boxH - 0.12) / ((startFont * 1.34) / 72)));

    if (initialMeasure.totalHeightIn <= boxH) {
      s.bullets = normalizedBullets;
      s.adjusted_body_font_pt = startFont;
      s.adjusted_para_space_pt = startSpace;
      outSlides.push(s);
      continue;
    }

    overflowsDetected += 1;

    // Stage 2: Attempt clean font & paragraph-spacing step-down down to min readable 12pt
    let fittedFont = startFont;
    let fittedSpace = startSpace;
    let fitsWithScaling = false;
    for (let pt = startFont; pt >= 12; pt -= 1) {
      const sp = pt <= 14 ? 4 : 6;
      const m = estimateBulletsHeightIn(normalizedBullets, boxW, pt, sp);
      if (m.totalHeightIn <= boxH) {
        fittedFont = pt;
        fittedSpace = sp;
        fitsWithScaling = true;
        break;
      }
    }

    if (fitsWithScaling) {
      s.bullets = normalizedBullets;
      s.adjusted_body_font_pt = fittedFont;
      s.adjusted_para_space_pt = fittedSpace;
      s.overflow_fixed = true;
      fontAdjustments += 1;
      reportItems.push({
        slide_index: outSlides.length + 1,
        title: s.title || `شريحة ${idx + 1}`,
        area: 'body',
        estimated_height_in: initialMeasure.totalHeightIn,
        available_height_in: Math.round(boxH * 100) / 100,
        estimated_lines: initialMeasure.totalLines,
        max_lines: maxLinesAtStart,
        action: 'scaled_font',
        original_font_pt: startFont,
        final_font_pt: fittedFont,
      });
      outSlides.push(s);
      continue;
    }

    // Stage 3: Still overflows at 12pt -> Split cleanly into balanced continuation slides
    const splitTargetFont = Math.max(13, Math.min(startFont, 15));
    const splitSpace = 6;
    const chunks: string[][] = [];
    let currentChunk: string[] = [];
    for (const item of normalizedBullets) {
      const candidate = [...currentChunk, item];
      const est = estimateBulletsHeightIn(candidate, boxW, splitTargetFont, splitSpace);
      if (currentChunk.length > 0 && est.totalHeightIn > boxH) {
        chunks.push(currentChunk);
        currentChunk = [item];
      } else {
        currentChunk = candidate;
      }
    }
    if (currentChunk.length > 0) chunks.push(currentChunk);

    autoSplits += Math.max(1, chunks.length - 1);
    const firstOutIdx = outSlides.length + 1;
    chunks.forEach((chunk, ci) => {
      outSlides.push({
        ...s,
        title: ci === 0 ? s.title : `${s.title || `شريحة ${idx + 1}`} (تابع ${ci + 1})`,
        bullets: chunk,
        slide_type: ci === 0 ? s.slide_type || 'content' : 'content',
        diagram: ci === 0 ? s.diagram : undefined,
        adjusted_body_font_pt: splitTargetFont,
        adjusted_para_space_pt: splitSpace,
        overflow_fixed: true,
      });
    });

    reportItems.push({
      slide_index: firstOutIdx,
      title: s.title || `شريحة ${idx + 1}`,
      area: 'body',
      estimated_height_in: initialMeasure.totalHeightIn,
      available_height_in: Math.round(boxH * 100) / 100,
      estimated_lines: initialMeasure.totalLines,
      max_lines: maxLinesAtStart,
      action: 'split_slide',
      original_font_pt: startFont,
      final_font_pt: splitTargetFont,
    });
  }

  return {
    slides: outSlides,
    report: {
      enabled: true,
      checked_slides: outSlides.length,
      overflows_detected: overflowsDetected,
      font_adjustments: fontAdjustments,
      auto_splits: autoSplits,
      all_clear: overflowsDetected === 0,
      items: reportItems,
    },
  };
}

async function buildNativeChartBundle(opts: {
  chartType: 'bar' | 'line' | 'pie' | string;
  chartTitle: string;
  labels: string[];
  series: SlideChartSeries[];
  paletteHex: string[];
  fontFace: string;
}): Promise<{
  chartXml: string;
  chartRelsXml: string;
  xlsxBuffer: Buffer;
}> {
  const PptxCtor = (PptxGenJS as unknown as { default?: typeof PptxGenJS }).default || PptxGenJS;
  const tmpPptx = new PptxCtor();
  tmpPptx.layout = 'LAYOUT_16x9';
  const tmpSlide = tmpPptx.addSlide();

  const cTypeKey = String(opts.chartType || 'bar').toLowerCase();
  const pptxChartType =
    cTypeKey === 'pie'
      ? tmpPptx.ChartType.pie
      : cTypeKey === 'line'
        ? tmpPptx.ChartType.line
        : tmpPptx.ChartType.bar;

  const cleanLabels = opts.labels.slice(0, 10).map((l) => String(l || '').trim() || 'فئة');
  const seriesForPptx = (opts.series.length ? opts.series : [{ name: opts.chartTitle || 'القيم', values: [] }]).map(
    (sr) => ({
      name: String(sr.name || 'القيم').slice(0, 32),
      labels: cleanLabels,
      values: cleanLabels.map((_l, i) => {
        const v = Number(sr.values?.[i]);
        return Number.isFinite(v) ? v : 0;
      }),
    })
  );

  const colors = opts.paletteHex
    .map((h) => stripHash(h))
    .filter((h) => /^[0-9A-Fa-f]{6}$/.test(h));
  const chartColors = colors.length >= 2 ? colors : ['1E3A8A', 'F59E0B', '0EA5E9', '10B981', '8B5CF6', 'EF4444'];

  tmpSlide.addChart(pptxChartType, seriesForPptx, {
    x: 0.65,
    y: 1.25,
    w: 8.7,
    h: 3.75,
    title: opts.chartTitle || '',
    showTitle: Boolean(opts.chartTitle),
    titleFontFace: opts.fontFace || 'Cairo',
    titleFontSize: 13,
    catAxisLabelFontFace: opts.fontFace || 'Cairo',
    valAxisLabelFontFace: opts.fontFace || 'Cairo',
    legendFontFace: opts.fontFace || 'Cairo',
    chartColors,
    showLegend: seriesForPptx.length > 1 || cTypeKey === 'pie',
    legendPos: 'b',
    showValue: cTypeKey !== 'line',
    showPercent: cTypeKey === 'pie',
    dataLabelFontFace: opts.fontFace || 'Cairo',
    dataLabelFontSize: 10,
  });

  const buf = (await tmpPptx.write({ outputType: 'nodebuffer' })) as Buffer;
  const zip = await JSZip.loadAsync(buf);
  const chartEntry = Object.keys(zip.files).find((k) => /^ppt\/charts\/chart\d+\.xml$/i.test(k));
  const chartRelsEntry = Object.keys(zip.files).find((k) => /^ppt\/charts\/_rels\/chart\d+\.xml\.rels$/i.test(k));
  const xlsxEntry = Object.keys(zip.files).find((k) => /^ppt\/embeddings\/.*\.xlsx$/i.test(k));
  if (!chartEntry || !xlsxEntry) {
    throw new Error('تعذر بناء حزمة الرسم البياني الأصلية (chart.xml / xlsx).');
  }
  const chartXml = await zip.files[chartEntry].async('string');
  const chartRelsXml = chartRelsEntry
    ? await zip.files[chartRelsEntry].async('string')
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet1.xlsx"/></Relationships>';
  const xlsxBuffer = await zip.files[xlsxEntry].async('nodebuffer');
  return { chartXml, chartRelsXml, xlsxBuffer };
}

export async function generateSlidesStructure(params: {
  text: string;
  numSlides: number;
  ptype: string;
  titleOverride?: string;
  incCharts?: boolean;
  chartType?: string;
  fastMode?: boolean;
  preStructuredSlides?: SlideItem[];
}): Promise<{ slides: SlideItem[]; provider: string }> {
  const cleanText = params.text.trim();
  const targetCount = Math.max(3, Math.min(24, params.numSlides || 7));
  const preferredChartType = String(params.chartType || 'auto');
  const extractedCharts = params.incCharts
    ? extractEditableChartsFromText(cleanText, preferredChartType, params.titleOverride || '')
    : [];

  if (Array.isArray(params.preStructuredSlides) && params.preStructuredSlides.length >= 2) {
    const pre: SlideItem[] = params.preStructuredSlides.slice(0, Math.max(targetCount, params.preStructuredSlides.length)).map((s, idx) => ({
      ...s,
      slide_type: idx === 0 ? 'title' : s.slide_type || 'content',
    }));
    if (params.titleOverride && pre[0]) {
      pre[0] = { ...pre[0], title: params.titleOverride };
    }
    if (params.incCharts && !pre.some((sl) => sl.slide_type === 'chart') && extractedCharts.length > 0) {
      const insertPos = Math.max(1, pre.length - 1);
      pre.splice(insertPos, 0, ...extractedCharts);
    }
    return { slides: pre, provider: 'المهيكل الفوري السريع' };
  }

  const ai = params.fastMode ? null : getGeminiClient();

  if (ai && cleanText.length > 20) {
    try {
      const chartInstruction = params.incCharts
        ? `\nإذا تضمن النص أرقاماً أو إحصائيات أو نسباً أو مقارنات زمنية، فأدرج شريحة أو شريحتين من نوع "chart" ببيانات حقيقية مستخرجة من النص بالصيغة:
{"title": "عنوان الرسم", "slide_type": "chart", "chart_type": "${preferredChartType === 'auto' ? 'bar | line | pie' : preferredChartType}", "chart_title": "عنوان فرعي", "chart_labels": ["فئة1", "فئة2"], "chart_series": [{"name": "السلسلة", "values": [10, 20]}], "bullets": []}`
        : '';
      const prompt = `أنت مصمم عروض تقديمية احترافي باللغة العربية. حوّل النص التالي إلى هيكل عرض تقديمي من ${targetCount} شريحة لنوع (${params.ptype}).
${params.titleOverride ? `العنوان الرئيسي المطلوب: ${params.titleOverride}` : ''}${chartInstruction}
أعد النتيجة بصيغة JSON فقط على هيئة مصفوفة كائنات:
[{"title": "عنوان الشريحة", "bullets": ["نقطة 1", "نقطة 2", "نقطة 3"]}]
النص:
${cleanText.slice(0, 12000)}`;
      const resp = await withTimeout(
        ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: prompt,
          config: { responseMimeType: 'application/json' },
        }),
        3200
      );
      const parsed = JSON.parse(resp.text || '[]');
      if (Array.isArray(parsed) && parsed.length > 0) {
        const slides: SlideItem[] = parsed.slice(0, targetCount).map((s: Record<string, unknown>, idx: number) => {
          const isChart = String(s.slide_type || '') === 'chart' && Array.isArray(s.chart_labels) && s.chart_labels.length >= 2;
          if (isChart) {
            const labels = (s.chart_labels as unknown[]).map((l) => String(l || '').trim()).slice(0, 10);
            const rawSeries = Array.isArray(s.chart_series) ? (s.chart_series as Array<Record<string, unknown>>) : [];
            const rawVals = Array.isArray(s.chart_values) ? (s.chart_values as unknown[]).map((v) => Number(v) || 0) : [];
            const series: SlideChartSeries[] = rawSeries.length
              ? rawSeries.map((sr, si) => ({
                  name: String(sr.name || `السلسلة ${si + 1}`),
                  values: Array.isArray(sr.values) ? (sr.values as unknown[]).map((v) => Number(v) || 0).slice(0, labels.length) : [],
                }))
              : [{ name: String(s.chart_title || 'القيم'), values: rawVals.slice(0, labels.length) }];
            const firstVals = series[0]?.values || [];
            return {
              title: String(s.title || `تحليل بياني ${idx + 1}`).trim(),
              bullets: [],
              slide_type: 'chart',
              chart_type: preferredChartType !== 'auto' ? preferredChartType : inferChartType(labels, firstVals),
              chart_title: String(s.chart_title || s.title || 'مؤشر').trim(),
              chart_labels: labels,
              chart_values: firstVals,
              chart_series: series,
            };
          }
          return {
            title: String(s.title || `شريحة ${idx + 1}`).trim(),
            bullets: Array.isArray(s.bullets) ? s.bullets.map((b) => String(b).trim()).filter(Boolean) : [],
            slide_type: idx === 0 ? 'title' : 'content',
          };
        });
        if (params.incCharts && !slides.some((sl) => sl.slide_type === 'chart') && extractedCharts.length > 0) {
          const insertPos = Math.max(1, slides.length - 1);
          slides.splice(insertPos, 0, ...extractedCharts);
        }
        return { slides, provider: 'Gemini Flash' };
      }
    } catch {
      // Fallback to local structuring
    }
  }

  // Smart local Arabic/English structuring (handles both multi-line & long paragraph inputs)
  let lines = cleanText
    .split(/\r?\n+/)
    .map((l) => l.trim())
    .filter(Boolean);
  if (lines.length <= 2 && cleanText.length > 140) {
    const sentences = cleanText
      .split(/(?<=[.،؛!?\n])\s+|\s*[-•●▪]\s+/)
      .map((s) => s.trim())
      .filter((s) => s.length > 3);
    if (sentences.length > 2) {
      lines = sentences;
    }
  }
  const firstTitle = params.titleOverride || (lines[0] ? lines[0].slice(0, 75) : 'عرض تقديمي احترافي');
  const contentLines = params.titleOverride ? lines : lines.slice(1);
  const slides: SlideItem[] = [
    {
      title: firstTitle,
      bullets: contentLines.slice(0, 3).length ? contentLines.slice(0, 3).map((b) => b.slice(0, 110)) : ['نظرة عامة على العرض التقديمي', 'المحاور والأهداف الرئيسية'],
      slide_type: 'title',
    },
  ];

  const chartBudget = params.incCharts ? Math.max(1, extractedCharts.length) : 0;
  const remainingSlots = Math.max(1, targetCount - 2 - chartBudget);
  if (contentLines.length > 0) {
    const chunkSize = Math.max(1, Math.ceil(contentLines.length / remainingSlots));
    for (let i = 0; i < contentLines.length && slides.length < targetCount - 1 - chartBudget; i += chunkSize) {
      const chunk = contentLines.slice(i, i + chunkSize);
      const slideTitle = chunk[0].length <= 58 ? chunk[0] : `المحور ${slides.length}`;
      const bullets = chunk.length > 1 ? chunk.slice(1, 16) : chunk;
      slides.push({
        title: slideTitle,
        bullets: bullets.map((b) => b.slice(0, 260)),
        slide_type: 'content',
      });
    }
  } else {
    for (let i = 1; i < targetCount - 1 - chartBudget; i++) {
      slides.push({
        title: `المحور الرئيسي ${i}`,
        bullets: ['تفاصيل وعناصر المحور', 'أبرز النقاط التنفيذية والنتائج'],
        slide_type: 'content',
      });
    }
  }

  if (params.incCharts) {
    if (extractedCharts.length > 0) {
      slides.push(...extractedCharts);
    } else {
      // Content-derived metric chart when incCharts is checked even without explicit numbers
      const contentSl = slides.filter((sl) => sl.slide_type !== 'title');
      const labels = contentSl.length >= 2
        ? contentSl.slice(0, 6).map((sl, i) => (sl.title || `المحور ${i + 1}`).slice(0, 24))
        : ['المقدمة والأهداف', 'المحتوى الرئيسي', 'التنفيذ', 'النتائج'];
      const vals = contentSl.length >= 2
        ? contentSl.slice(0, 6).map((sl) => Math.max(1, (sl.bullets || []).length))
        : [2, 4, 3, 2];
      const cType = preferredChartType === 'pie' || preferredChartType === 'line' ? preferredChartType : 'bar';
      slides.push({
        title: 'توزيع محاور العرض وكثافة العناصر',
        bullets: [],
        slide_type: 'chart',
        chart_type: cType,
        chart_title: 'عدد النقاط لكل محور في العرض',
        chart_labels: labels,
        chart_values: vals,
        chart_series: [{ name: 'عدد النقاط الرئيسية', values: vals }],
      });
    }
  }

  slides.push({
    title: 'الخلاصة والتوصيات',
    bullets: ['تلخيص أبرز النتائج والمخرجات', 'الخطوات التنفيذية القادمة', 'شكراً لحسن استماعكم'],
    slide_type: 'closing',
  });

  return { slides, provider: 'المعالج الذكي المحلي' };
}

function renderSlideDiagram(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  diagram: SlideDiagram,
  c: ThemeColors,
  fontFace: string,
  preserveNativeColors: boolean,
  yTop: number,
  heightAvail: number
) {
  const boxBg = preserveNativeColors ? 'F8F9FA' : stripHash(c.card_bg);
  const boxBorder = preserveNativeColors ? 'E2E8F0' : stripHash(c.accent);
  const primaryHex = stripHash(c.primary);
  const accentHex = stripHash(c.accent);
  const darkHex = stripHash(c.text_dark);

  // Outer .visual-box
  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.5,
    y: yTop,
    w: 9.0,
    h: heightAvail,
    fill: { color: boxBg },
    line: { color: boxBorder, width: 1 },
  });

  if (diagram.kind === 'dns' && Array.isArray(diagram.nodes) && diagram.nodes.length > 0) {
    const nodes = diagram.nodes.slice(0, 5);
    const count = nodes.length;
    const nodeW = 1.55;
    const arrowW = 0.55;
    const totalW = count * nodeW + Math.max(0, count - 1) * arrowW;
    const startX = (10 - totalW) / 2;
    const nodeY = yTop + Math.max(0.25, (heightAvail - 1.55) / 2);

    nodes.forEach((nd, i) => {
      const nx = startX + i * (nodeW + arrowW);
      const nBg = preserveNativeColors && nd.bg ? stripHash(nd.bg) : stripHash(c.bg);
      const nCol = preserveNativeColors && nd.color ? stripHash(nd.color) : primaryHex;
      slide.addShape(pptx.ShapeType.roundRect, {
        x: nx + 0.25,
        y: nodeY,
        w: 1.05,
        h: 0.95,
        fill: { color: nBg },
        line: { color: nCol, width: 1.2 },
      });
      slide.addText(nd.icon || '🖥️', {
        x: nx + 0.25,
        y: nodeY + 0.14,
        w: 1.05,
        h: 0.68,
        fontSize: 24,
        color: nCol,
        align: 'center',
        valign: 'middle',
      });
      slide.addText(nd.label || '', {
        x: nx - 0.08,
        y: nodeY + 1.02,
        w: nodeW + 0.16,
        h: 0.42,
        fontSize: 11.5,
        bold: true,
        color: darkHex,
        fontFace,
        align: 'center',
        rtlMode: false,
      });
      if (i < count - 1) {
        const ax = nx + nodeW + 0.04;
        slide.addText(i === count - 2 ? '→' : '⇄', {
          x: ax,
          y: nodeY + 0.22,
          w: arrowW - 0.08,
          h: 0.5,
          fontSize: 22,
          bold: true,
          color: preserveNativeColors ? 'E67E22' : accentHex,
          align: 'center',
        });
      }
    });
    return;
  }

  if (diagram.kind === 'url') {
    const urlStr = diagram.urlText || 'http://www.example.com/path/page.html';
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 1.15,
      y: yTop + 0.22,
      w: 7.7,
      h: 0.54,
      fill: { color: 'FFFFFF' },
      line: { color: primaryHex, width: 1 },
    });
    slide.addText(urlStr, {
      x: 1.25,
      y: yTop + 0.26,
      w: 7.5,
      h: 0.46,
      fontSize: 15,
      bold: true,
      color: darkHex,
      fontFace: 'Courier New',
      align: 'center',
      valign: 'middle',
      rtlMode: false,
    });

    const parts = (diagram.nodes || []).slice(0, 5);
    const pCount = parts.length || 4;
    const pillW = 1.65;
    const gap = 0.22;
    const totalW = pCount * pillW + (pCount - 1) * gap;
    const startX = (10 - totalW) / 2;
    const lineY = yTop + 0.82;
    const pillY = lineY + 0.38;

    parts.forEach((pt, i) => {
      const px = startX + i * (pillW + gap);
      slide.addShape(pptx.ShapeType.rect, {
        x: px + pillW / 2 - 0.02,
        y: lineY,
        w: 0.04,
        h: 0.34,
        fill: { color: primaryHex },
      });
      slide.addShape(pptx.ShapeType.roundRect, {
        x: px,
        y: pillY,
        w: pillW,
        h: 0.46,
        fill: { color: primaryHex },
      });
      slide.addText(pt.label || '', {
        x: px + 0.05,
        y: pillY + 0.04,
        w: pillW - 0.1,
        h: 0.38,
        fontSize: 11.5,
        bold: true,
        color: 'FFFFFF',
        fontFace,
        align: 'center',
        valign: 'middle',
        rtlMode: false,
      });
    });
    return;
  }

  if (diagram.kind === 'html_element') {
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 1.05,
      y: yTop + 0.18,
      w: 7.9,
      h: Math.max(1.5, heightAvail - 0.36),
      fill: { color: 'FFFFFF' },
      line: { color: 'CBD5E1', width: 1 },
    });
    slide.addText(diagram.headerText || 'HTML Element', {
      x: 1.2,
      y: yTop + 0.26,
      w: 7.6,
      h: 0.35,
      fontSize: 13,
      bold: true,
      color: '555555',
      align: 'center',
      rtlMode: false,
    });
    const tags = diagram.nodes || [];
    const tagStart = tags[0]?.label || '<p class="foo">';
    const innerContent = tags[1]?.label || 'This is a paragraph.';
    const tagEnd = tags[2]?.label || '</p>';
    const rowY = yTop + 0.72;
    const pillFill = preserveNativeColors ? 'FFE0B2' : stripHash(c.bg);
    const pillText = preserveNativeColors ? 'E65100' : primaryHex;

    slide.addShape(pptx.ShapeType.roundRect, {
      x: 1.45,
      y: rowY,
      w: 2.15,
      h: 0.46,
      fill: { color: pillFill },
      line: { color: pillText, width: 0.8 },
    });
    slide.addText(tagStart, {
      x: 1.48,
      y: rowY + 0.04,
      w: 2.09,
      h: 0.38,
      fontSize: 12.5,
      bold: true,
      color: pillText,
      fontFace: 'Courier New',
      align: 'center',
      valign: 'middle',
      rtlMode: false,
    });
    slide.addText(innerContent, {
      x: 3.7,
      y: rowY + 0.04,
      w: 2.95,
      h: 0.38,
      fontSize: 13.5,
      color: '333333',
      fontFace: 'Courier New',
      align: 'center',
      valign: 'middle',
      rtlMode: false,
    });
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 6.75,
      y: rowY,
      w: 1.75,
      h: 0.46,
      fill: { color: pillFill },
      line: { color: pillText, width: 0.8 },
    });
    slide.addText(tagEnd, {
      x: 6.78,
      y: rowY + 0.04,
      w: 1.69,
      h: 0.38,
      fontSize: 12.5,
      bold: true,
      color: pillText,
      fontFace: 'Courier New',
      align: 'center',
      valign: 'middle',
      rtlMode: false,
    });
    slide.addText(diagram.footerLeft || 'Start Tag', {
      x: 1.45,
      y: rowY + 0.56,
      w: 2.15,
      h: 0.34,
      fontSize: 11.5,
      bold: true,
      color: preserveNativeColors ? 'E74C3C' : accentHex,
      align: 'center',
      rtlMode: false,
    });
    slide.addText(diagram.footerRight || 'End Tag', {
      x: 6.75,
      y: rowY + 0.56,
      w: 1.75,
      h: 0.34,
      fontSize: 11.5,
      bold: true,
      color: preserveNativeColors ? 'E74C3C' : accentHex,
      align: 'center',
      rtlMode: false,
    });
  }
}

export async function buildPptxFile(params: {
  outputDir: string;
  slides: SlideItem[];
  themeColor: string;
  customTemplates?: StudioCanvaTemplate[];
  coverData?: Record<string, string> | null;
  templateImages?: string[];
  fontName?: string;
  bodyFontSize?: number;
  filenamePrefix?: string;
  layoutOverride?: string;
  htmlTheme?: HtmlExtractedTheme | null;
  preserveHtmlTheme?: boolean;
}): Promise<{ filename: string; filePath: string; themeName: string; layout: string }> {
  fs.mkdirSync(params.outputDir, { recursive: true });
  const PptxCtor = (PptxGenJS as unknown as { default?: typeof PptxGenJS }).default || PptxGenJS;
  const pptx = new PptxCtor();
  pptx.layout = 'LAYOUT_16x9';
  pptx.rtlMode = true;

  const useNativeHtml = Boolean(
    params.htmlTheme && (params.preserveHtmlTheme || params.themeColor === 'html_native')
  );
  const resolved = useNativeHtml && params.htmlTheme
    ? {
        name: params.htmlTheme.name || 'التصميم الأصلي للكود',
        colors: params.htmlTheme.colors,
        fontName: params.htmlTheme.fontName || 'Cairo',
        layout: 'html_native',
      }
    : resolveColors(params.themeColor, params.customTemplates || []);
  const c = resolved.colors;
  const layout = useNativeHtml ? 'html_native' : (params.layoutOverride || resolved.layout || 'modern_card');
  const fontFace = params.fontName && params.fontName !== 'auto' ? params.fontName : resolved.fontName;
  const bodySize = Math.max(12, Math.min(34, params.bodyFontSize || 18));
  const images = (params.templateImages || []).filter((img) => /^data:image\/(png|jpeg|jpg|webp|gif)/i.test(img));

  const cover = params.coverData || {};
  const hasCustomCover = Boolean(cover.org || cover.presenter || cover.subtitle || cover.date || cover.logo);

  const isHtmlNative = layout === 'html_native';
  const isLuxuryFrame = layout === 'royal_double' || layout === 'botanical_frame';
  const isRibbon = layout === 'modern_ribbon' || layout === 'gradient_arch';
  const isStripe = layout === 'clean_stripe' || layout === 'split_accent';
  const isGeometric = layout === 'geometric_split';
  const isPastelOrCard = layout === 'modern_card' || layout === 'dark_pitch' || layout === 'pastel_card';

  // Slide 1: Cover or Title (styled to match HTML native cover OR Canva template layout)
  const firstSlide = params.slides[0] || { title: params.filenamePrefix || 'عرض تقديمي', bullets: [] };
  const coverSlide = pptx.addSlide();
  coverSlide.background = { color: isHtmlNative ? stripHash(c.secondary) : stripHash(c.primary) };

  if (isHtmlNative) {
    // Rich warm gradient visual layers matching linear-gradient(135deg, #3e2723, #a0522d)
    coverSlide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 2.35,
      w: 10,
      h: 3.275,
      fill: { color: stripHash(c.primary), transparency: 35 },
    });
    coverSlide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 4.1,
      w: 10,
      h: 1.525,
      fill: { color: stripHash(c.primary), transparency: 15 },
    });
  } else if (isLuxuryFrame) {
    coverSlide.addShape(pptx.ShapeType.rect, {
      x: 0.25,
      y: 0.22,
      w: 9.5,
      h: 5.18,
      fill: { color: stripHash(c.secondary) },
      line: { color: stripHash(c.accent), width: 2.5 },
    });
    coverSlide.addShape(pptx.ShapeType.rect, {
      x: 0.37,
      y: 0.34,
      w: 9.26,
      h: 4.94,
      fill: { type: 'none' },
      line: { color: stripHash(c.accent), width: 0.75 },
    });
  } else if (isStripe || isGeometric) {
    coverSlide.addShape(pptx.ShapeType.rect, {
      x: 9.45,
      y: 0,
      w: 0.55,
      h: 5.625,
      fill: { color: stripHash(c.accent) },
    });
    coverSlide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: 9.45,
      h: 0.9,
      fill: { color: stripHash(c.secondary) },
    });
  } else if (isRibbon) {
    coverSlide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: 10,
      h: 0.22,
      fill: { color: stripHash(c.accent) },
    });
    coverSlide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 5.15,
      w: 10,
      h: 0.475,
      fill: { color: stripHash(c.secondary) },
    });
  } else {
    coverSlide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 5.15,
      w: 10,
      h: 0.475,
      fill: { color: stripHash(c.accent) },
    });
  }

  const coverImgSrc = images[0] || firstSlide.image_data;
  if (coverImgSrc) {
    try {
      coverSlide.addImage({ data: coverImgSrc, x: 0.48, y: 0.48, w: 1.45, h: 1.45 });
    } catch {
      // ignore invalid image data
    }
  } else if (firstSlide.icon) {
    coverSlide.addText(firstSlide.icon, {
      x: 4.3,
      y: 0.34,
      w: 1.4,
      h: 0.85,
      fontSize: 42,
      color: stripHash(c.accent),
      align: 'center',
      valign: 'middle',
    });
  }

  if (cover.org || cover.logo) {
    coverSlide.addText(`${cover.logo ? cover.logo + ' ' : ''}${cover.org || ''}`.trim(), {
      x: 0.6,
      y: 0.32,
      w: 8.65,
      h: 0.48,
      fontSize: 15,
      bold: true,
      color: stripHash(c.accent),
      align: 'right',
      fontFace,
      rtlMode: true,
    });
  }

  const firstSlideTitlePt = firstSlide.adjusted_title_font_pt || 30;
  const hasCoverMeta = Array.isArray(firstSlide.cover_meta) && firstSlide.cover_meta.length > 0;
  coverSlide.addText(firstSlide.title || params.filenamePrefix || 'عرض تقديمي احترافي', {
    x: 0.75,
    y: firstSlide.icon && !hasCustomCover ? 1.18 : 1.42,
    w: 8.5,
    h: 1.05,
    fontSize: firstSlideTitlePt,
    bold: true,
    color: stripHash(c.text_light),
    align: 'center',
    fontFace,
    rtlMode: true,
  });

  // Accent divider bar
  coverSlide.addShape(pptx.ShapeType.rect, {
    x: 3.1,
    y: firstSlide.icon && !hasCustomCover ? 2.28 : 2.6,
    w: 3.8,
    h: 0.05,
    fill: { color: stripHash(c.accent) },
  });

  const subText =
    cover.subtitle ||
    firstSlide.subtitle ||
    (hasCustomCover ? '' : (firstSlide.bullets || []).slice(0, 2).join(' • ')) ||
    '';
  if (subText) {
    const subColor = isHtmlNative && params.htmlTheme?.coverSubtitleColor
      ? stripHash(params.htmlTheme.coverSubtitleColor)
      : stripHash(c.text_light);
    coverSlide.addText(subText, {
      x: 0.9,
      y: firstSlide.icon && !hasCustomCover ? 2.4 : 2.75,
      w: 8.2,
      h: 0.65,
      fontSize: 18,
      color: subColor,
      align: 'center',
      fontFace,
      rtlMode: true,
    });
  }

  if (hasCoverMeta) {
    const metaLines = firstSlide.cover_meta!.slice(0, 4);
    const metaBoxY = 3.22;
    const metaBoxH = Math.min(1.85, Math.max(1.2, metaLines.length * 0.44 + 0.35));
    coverSlide.addShape(pptx.ShapeType.roundRect, {
      x: 1.85,
      y: metaBoxY,
      w: 6.3,
      h: metaBoxH,
      fill: { color: 'FFFFFF', transparency: 88 },
      line: { color: 'FFFFFF', width: 1, transparency: 65 },
    });
    const metaRuns: PptxGenJS.TextProps[] = [];
    metaLines.forEach((line) => {
      const colonIdx = line.indexOf(':');
      if (colonIdx > 0 && colonIdx < 30) {
        metaRuns.push({
          text: `${line.slice(0, colonIdx + 1)} `,
          options: { fontSize: 14, color: stripHash(c.text_light), fontFace },
        });
        metaRuns.push({
          text: line.slice(colonIdx + 1).trim(),
          options: { fontSize: 14.5, bold: true, color: stripHash(c.accent), fontFace, breakLine: true },
        });
      } else {
        metaRuns.push({
          text: line,
          options: { fontSize: 14, bold: true, color: stripHash(c.accent), fontFace, breakLine: true },
        });
      }
    });
    coverSlide.addText(metaRuns, {
      x: 2.05,
      y: metaBoxY + 0.14,
      w: 5.9,
      h: metaBoxH - 0.25,
      align: 'center',
      valign: 'middle',
      rtlMode: true,
    });
  }

  if (cover.presenter || cover.date) {
    coverSlide.addText([cover.presenter, cover.date].filter(Boolean).join('  |  '), {
      x: 0.8,
      y: hasCoverMeta ? 5.12 : 4.38,
      w: 8.4,
      h: 0.38,
      fontSize: 12.5,
      color: stripHash(c.accent),
      align: 'center',
      fontFace,
      rtlMode: true,
    });
  }

  // Subsequent slides (exact 1:1 with HTML slides)
  const restSlides = params.slides.slice(1);
  restSlides.forEach((s, idx) => {
    const slide = pptx.addSlide();
    slide.background = { color: stripHash(c.bg) };

    if (isHtmlNative) {
      // Top 8px border-top accent matching .slide { border-top: 8px solid #a0522d }
      const topBarCol = params.htmlTheme?.borderTopColor || c.primary;
      slide.addShape(pptx.ShapeType.rect, {
        x: 0,
        y: 0,
        w: 10,
        h: 0.11,
        fill: { color: stripHash(topBarCol) },
      });

      // Circular icon badge on right (.slide-header i)
      const iconBg = params.htmlTheme?.iconBg || '#FDF3E8';
      const iconCol = params.htmlTheme?.iconColor || c.primary;
      if (s.icon) {
        slide.addShape(pptx.ShapeType.ellipse, {
          x: 8.85,
          y: 0.24,
          w: 0.68,
          h: 0.68,
          fill: { color: stripHash(iconBg) },
        });
        slide.addText(s.icon, {
          x: 8.85,
          y: 0.24,
          w: 0.68,
          h: 0.68,
          fontSize: 21,
          color: stripHash(iconCol),
          align: 'center',
          valign: 'middle',
        });
      }

      slide.addText(s.title || `شريحة ${idx + 2}`, {
        x: 0.45,
        y: 0.28,
        w: s.icon ? 8.22 : 9.1,
        h: 0.6,
        fontSize: s.adjusted_title_font_pt || 22,
        bold: true,
        color: stripHash(c.secondary === '#3E2723' ? '#2C3E50' : c.text_dark),
        align: 'right',
        valign: 'middle',
        fontFace,
        rtlMode: true,
      });

      // Dashed separator line (.slide-header border-bottom)
      slide.addShape(pptx.ShapeType.line, {
        x: 0.45,
        y: 1.03,
        w: 9.1,
        h: 0,
        line: { color: 'BDC3C7', width: 1.2, dashType: 'dash' },
      });
    } else {
      if (isLuxuryFrame) {
        slide.addShape(pptx.ShapeType.rect, {
          x: 0.16,
          y: 0.14,
          w: 9.68,
          h: 5.34,
          fill: { type: 'none' },
          line: { color: stripHash(c.primary), width: 1.5 },
        });
      } else if (isStripe || isGeometric) {
        slide.addShape(pptx.ShapeType.rect, {
          x: 9.82,
          y: 0.95,
          w: 0.18,
          h: 4.675,
          fill: { color: stripHash(c.accent) },
        });
      }

      // Top header bar for Canva themes
      const headerBg = isPastelOrCard ? c.secondary : c.primary;
      slide.addShape(pptx.ShapeType.rect, {
        x: 0,
        y: 0,
        w: 10,
        h: 0.92,
        fill: { color: stripHash(headerBg) },
      });
      slide.addShape(pptx.ShapeType.rect, {
        x: 0,
        y: 0.92,
        w: 10,
        h: 0.06,
        fill: { color: stripHash(c.accent) },
      });

      if (s.icon) {
        slide.addShape(pptx.ShapeType.ellipse, {
          x: 8.92,
          y: 0.16,
          w: 0.6,
          h: 0.6,
          fill: { color: stripHash(c.card_bg) },
          line: { color: stripHash(c.accent), width: 1 },
        });
        slide.addText(s.icon, {
          x: 8.92,
          y: 0.16,
          w: 0.6,
          h: 0.6,
          fontSize: 18,
          color: stripHash(c.primary),
          align: 'center',
          valign: 'middle',
        });
      }

      slide.addText(s.title || `شريحة ${idx + 2}`, {
        x: 0.45,
        y: 0.12,
        w: s.icon ? 8.32 : 8.95,
        h: 0.68,
        fontSize: s.adjusted_title_font_pt || 21,
        bold: true,
        color: stripHash(c.text_light),
        align: 'right',
        valign: 'middle',
        fontFace,
        rtlMode: true,
      });
    }

    if (s.slide_type === 'table' && Array.isArray(s.table_data) && s.table_data.length > 0) {
      const tableRowsData = s.table_data.slice(0, 12);
      const tblFontSize = tableRowsData.length > 8 ? Math.max(10, bodySize - 8) : Math.max(11, bodySize - 6);
      const rows = tableRowsData.map((row, rIdx) =>
        row.slice(0, 7).map((cell) => ({
          text: String(cell || ''),
          options: {
            fill: { color: rIdx === 0 ? stripHash(c.primary) : rIdx % 2 === 0 ? stripHash(c.bg) : stripHash(c.card_bg) },
            color: rIdx === 0 ? stripHash(c.text_light) : stripHash(c.text_dark),
            bold: rIdx === 0,
            fontSize: tblFontSize,
            fontFace,
            align: 'right' as const,
            valign: 'middle' as const,
          },
        }))
      );
      slide.addTable(rows, {
        x: 0.45,
        y: 1.2,
        w: 9.1,
        border: { type: 'solid', color: stripHash(c.accent), pt: 1 },
      });
    } else if (
      s.slide_type === 'chart' &&
      Array.isArray(s.chart_labels) &&
      s.chart_labels.length > 0 &&
      ((Array.isArray(s.chart_series) && s.chart_series.length > 0) ||
        (Array.isArray(s.chart_values) && s.chart_values.length > 0))
    ) {
      const labels = s.chart_labels.slice(0, 10);
      const rawSeries =
        Array.isArray(s.chart_series) && s.chart_series.length > 0
          ? s.chart_series
          : [{ name: s.chart_title || 'القيم', values: s.chart_values || [] }];
      const chartData = rawSeries.map((sr, si) => ({
        name: String(sr.name || `السلسلة ${si + 1}`).slice(0, 32),
        labels,
        values: labels.map((_l, li) => {
          const v = Number(sr.values?.[li]);
          return Number.isFinite(v) ? v : 0;
        }),
      }));
      const cTypeKey = String(s.chart_type || 'bar').toLowerCase();
      const chartKind =
        cTypeKey === 'pie'
          ? pptx.ChartType.pie
          : cTypeKey === 'line'
            ? pptx.ChartType.line
            : pptx.ChartType.bar;
      slide.addChart(chartKind, chartData, {
        x: 0.65,
        y: 1.22,
        w: 8.7,
        h: 3.78,
        title: s.chart_title || s.title || '',
        showTitle: Boolean(s.chart_title),
        titleFontFace: fontFace,
        titleFontSize: 13,
        catAxisLabelFontFace: fontFace,
        valAxisLabelFontFace: fontFace,
        legendFontFace: fontFace,
        dataLabelFontFace: fontFace,
        dataLabelFontSize: 10,
        chartColors: [stripHash(c.primary), stripHash(c.accent), stripHash(c.secondary), '0EA5E9', '10B981', '8B5CF6'],
        showLegend: chartData.length > 1 || cTypeKey === 'pie',
        legendPos: 'b',
        showValue: cTypeKey !== 'line',
        showPercent: cTypeKey === 'pie',
      });
    } else {
      const slideImg =
        (s.image_data && /^data:image\/(png|jpeg|jpg|webp|gif)/i.test(s.image_data) ? s.image_data : undefined) ||
        (images.length > 1 ? images[(idx % (images.length - 1)) + 1] : undefined);
      const hasImg = Boolean(slideImg);
      const hasDiagram = Boolean(s.diagram);
      const contentW = hasImg ? 5.8 : (isStripe ? 8.75 : 9.05);
      const contentX = hasImg ? 3.7 : 0.45;
      const contentY = isHtmlNative ? 1.18 : 1.18;
      const bulletsH = hasDiagram ? 1.15 : 3.78;

      if (!isHtmlNative) {
        if (isPastelOrCard || isLuxuryFrame || isRibbon) {
          slide.addShape(pptx.ShapeType.roundRect, {
            x: contentX,
            y: contentY,
            w: contentW,
            h: hasDiagram ? 1.12 : 3.85,
            fill: { color: stripHash(c.card_bg) },
            line: { color: stripHash(c.accent), width: 1.2 },
          });
        } else {
          slide.addShape(pptx.ShapeType.rect, {
            x: contentX,
            y: contentY,
            w: contentW,
            h: hasDiagram ? 1.12 : 3.85,
            fill: { color: stripHash(c.card_bg) },
            line: { color: stripHash(c.primary), width: 0.75 },
          });
        }
      }

      const rawBullets = s.bullets && s.bullets.length ? s.bullets : ['محتوى الشريحة'];
      const effectiveSize =
        s.adjusted_body_font_pt ||
        (hasDiagram
          ? Math.min(16, bodySize)
          : (rawBullets.length >= 7 ? Math.max(12, bodySize - 4) : (rawBullets.length >= 5 ? Math.max(14, bodySize - 2) : bodySize)));
      const effectiveParaSpace = s.adjusted_para_space_pt ?? (rawBullets.length >= 6 ? 6 : 10);
      const bulletIconColor = isHtmlNative && params.htmlTheme?.bulletIconColor
        ? stripHash(params.htmlTheme.bulletIconColor)
        : stripHash(c.accent);

      const bulletsText: PptxGenJS.TextProps[] = [];
      rawBullets.forEach((b) => {
        const trimmed = b.trim();
        // Split optional leading icon symbol + optional "label: desc"
        const iconMatch = trimmed.match(/^(\S{1,4})\s+(.+)$/);
        const hasKnownSym = iconMatch && /[^\u0600-\u06FFa-zA-Z0-9\s]/.test(iconMatch[1]);
        const prefixSym = hasKnownSym ? iconMatch![1] : '◆';
        const rest = hasKnownSym ? iconMatch![2] : trimmed;

        bulletsText.push({
          text: `${prefixSym} `,
          options: { fontSize: effectiveSize, bold: true, color: bulletIconColor, fontFace },
        });
        const colonIdx = rest.indexOf(':');
        if (colonIdx > 1 && colonIdx < 42) {
          bulletsText.push({
            text: `${rest.slice(0, colonIdx + 1)} `,
            options: { fontSize: effectiveSize, bold: true, color: stripHash(c.text_dark), fontFace },
          });
          bulletsText.push({
            text: rest.slice(colonIdx + 1).trim(),
            options: {
              fontSize: effectiveSize,
              color: stripHash(c.text_dark),
              fontFace,
              breakLine: true,
              paraSpaceAfter: effectiveParaSpace,
            },
          });
        } else {
          bulletsText.push({
            text: rest,
            options: {
              fontSize: effectiveSize,
              color: stripHash(c.text_dark),
              fontFace,
              breakLine: true,
              paraSpaceAfter: effectiveParaSpace,
            },
          });
        }
      });

      slide.addText(bulletsText, {
        x: contentX + (isHtmlNative ? 0.12 : 0.25),
        y: contentY + (isHtmlNative ? 0.05 : 0.12),
        w: contentW - (isHtmlNative ? 0.24 : 0.5),
        h: bulletsH - 0.15,
        align: 'right',
        valign: 'top',
        rtlMode: true,
      });

      if (s.diagram) {
        renderSlideDiagram(pptx, slide, s.diagram, c, fontFace, isHtmlNative, 2.42, 2.5);
      }

      if (slideImg && !hasDiagram) {
        try {
          slide.addShape(pptx.ShapeType.roundRect, {
            x: 0.4,
            y: 1.25,
            w: 3.05,
            h: 3.8,
            fill: { color: stripHash(c.card_bg) },
            line: { color: stripHash(c.accent), width: 1.5 },
          });
          slide.addImage({ data: slideImg, x: 0.5, y: 1.35, w: 2.85, h: 3.6 });
        } catch {
          // ignore
        }
      }
    }

    // Slide footer (.slide-footer)
    const footY = 5.18;
    const footColor = isHtmlNative ? stripHash(params.htmlTheme?.footerColor || '#95A5A6') : stripHash(c.primary);
    slide.addShape(pptx.ShapeType.line, {
      x: 0.45,
      y: footY - 0.04,
      w: 9.1,
      h: 0,
      line: { color: isHtmlNative ? 'ECF0F1' : stripHash(c.accent), width: 0.75 },
    });
    slide.addText(s.footer_left || resolved.name, {
      x: 4.5,
      y: footY,
      w: 5.05,
      h: 0.28,
      fontSize: 9.5,
      color: footColor,
      align: 'right',
      fontFace,
      rtlMode: true,
    });
    slide.addText(s.footer_number || `${idx + 2}`, {
      x: 0.45,
      y: footY,
      w: 0.8,
      h: 0.28,
      fontSize: 10,
      bold: true,
      color: footColor,
      align: 'left',
    });
  });

  const safePrefix = (params.filenamePrefix || 'عرض_تقديمي')
    .replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, '_')
    .slice(0, 48);
  const filename = `${safePrefix || 'presentation'}_${Date.now()}.pptx`;
  const filePath = path.join(params.outputDir, filename);
  await pptx.writeFile({ fileName: filePath, compression: false });

  return { filename, filePath, themeName: resolved.name, layout };
}

const extractFileCache = new Map<
  string,
  { full_text: string; word_count: number; tables: string[][][]; slides: SlideItem[] }
>();

export async function extractFileContent(fileBuffer: Buffer, originalName: string): Promise<{
  full_text: string;
  word_count: number;
  tables: string[][][];
  slides: SlideItem[];
}> {
  const ext = path.extname(originalName || '').toLowerCase();
  const sha = createHash('sha256').update(fileBuffer).digest('hex') + ':' + ext;
  const cached = extractFileCache.get(sha);
  if (cached) {
    return {
      full_text: cached.full_text,
      word_count: cached.word_count,
      tables: cached.tables.map((t) => t.map((r) => [...r])),
      slides: cached.slides.map((s) => ({ ...s, bullets: [...(s.bullets || [])] })),
    };
  }

  let fullText = '';
  const tables: string[][][] = [];
  const slides: SlideItem[] = [];

  if (ext === '.pdf') {
    const doc = await getDocumentProxy(new Uint8Array(fileBuffer), { verbosity: 0 });
    const maxPages = Math.min(80, Math.max(1, doc.numPages || 1));
    const pageResults: Array<{ text: string; lines: string[]; tableRows: string[][] }> = new Array(maxPages);

    const BATCH = 8;
    for (let start = 1; start <= maxPages; start += BATCH) {
      const end = Math.min(maxPages, start + BATCH - 1);
      const batchIndices = Array.from({ length: end - start + 1 }, (_v, k) => start + k);
      await Promise.all(
        batchIndices.map(async (pNum) => {
          const pg = await doc.getPage(pNum);
          const tc = await pg.getTextContent();
          const rowBuckets: Array<{ y: number; items: Array<{ x: number; str: string }> }> = [];
          for (const raw of tc.items as any[]) {
            const str = String(raw?.str || '').trim();
            if (!str) continue;
            const tr = Array.isArray(raw.transform) ? raw.transform : [12, 0, 0, 12, 0, 0];
            const x = Number(tr[4] || 0);
            const y = Number(tr[5] || 0);
            let bucket = rowBuckets.find((b) => Math.abs(b.y - y) <= 4.5);
            if (!bucket) {
              bucket = { y, items: [] };
              rowBuckets.push(bucket);
            }
            bucket.items.push({ x, str });
          }
          // PDF coordinates have larger y at top; sort descending y
          rowBuckets.sort((a, b) => b.y - a.y);
          const lines: string[] = [];
          const tableRows: string[][] = [];
          for (const b of rowBuckets) {
            const hasArabic = b.items.some((it) => /[\u0600-\u06FF]/.test(it.str));
            b.items.sort((a, c) => (hasArabic ? c.x - a.x : a.x - c.x));
            const joined = b.items.map((it) => it.str).join(' ').replace(/\s+/g, ' ').trim();
            if (joined) lines.push(joined);

            // Group horizontally separated spans into columns for table detection
            const sortedAsc = [...b.items].sort((a, c) => a.x - c.x);
            const cols: string[] = [];
            let curCol = '';
            let lastX = -9999;
            for (const it of sortedAsc) {
              if (lastX > -9000 && it.x - lastX > 38) {
                if (curCol.trim()) cols.push(curCol.trim());
                curCol = it.str;
              } else {
                curCol = curCol ? `${curCol} ${it.str}` : it.str;
              }
              lastX = it.x + it.str.length * 4.5;
            }
            if (curCol.trim()) cols.push(curCol.trim());
            if (cols.length >= 2 && cols.length <= 8) {
              tableRows.push(hasArabic ? [...cols].reverse() : cols);
            }
          }
          pageResults[pNum - 1] = { text: lines.join('\n'), lines, tableRows };
        })
      );
    }

    const pageTexts: string[] = [];
    for (let i = 0; i < pageResults.length; i++) {
      const pr = pageResults[i];
      if (!pr) continue;
      if (pr.text) pageTexts.push(pr.text);
      if (pr.lines.length > 0) {
        const cleanLines = pr.lines.filter((ln) => !/^[\d٠-٩]{1,3}$/.test(ln));
        if (cleanLines.length > 0) {
          slides.push({
            title: cleanLines[0].slice(0, 85),
            bullets: cleanLines.slice(1, 10).map((b) => b.slice(0, 220)),
            slide_type: slides.length === 0 ? 'title' : 'content',
          });
        }
      }
      if (pr.tableRows.length >= 3 && tables.length < 6) {
        tables.push(pr.tableRows.slice(0, 14));
      }
    }
    fullText = pageTexts.join('\n\n').trim();
  } else if (ext === '.pptx') {
    const zip = await JSZip.loadAsync(fileBuffer);
    const slideFiles = Object.keys(zip.files)
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
      .sort((a, b) => {
        const na = Number(a.match(/\d+/)?.[0] || 0);
        const nb = Number(b.match(/\d+/)?.[0] || 0);
        return na - nb;
      });

    const xmlList = await Promise.all(slideFiles.map((sPath) => zip.files[sPath].async('string')));
    for (let i = 0; i < xmlList.length; i++) {
      const $ = cheerio.load(xmlList[i], { xmlMode: true });
      const texts: string[] = [];
      $('a\\:p, p').each((_i, el) => {
        const line = $(el).text().replace(/\s+/g, ' ').trim();
        if (line) texts.push(line);
      });
      const title = texts[0] || `شريحة ${slides.length + 1}`;
      const bullets = texts.slice(1);
      slides.push({ title, bullets, slide_type: slides.length === 0 ? 'title' : 'content' });
      fullText += `${title}\n${bullets.join('\n')}\n\n`;
    }
    fullText = fullText.trim();
  } else if (ext === '.docx') {
    const zip = await JSZip.loadAsync(fileBuffer);
    const docXml = zip.files['word/document.xml'];
    if (docXml) {
      const xml = await docXml.async('string');
      const $ = cheerio.load(xml, { xmlMode: true });
      const paras: string[] = [];
      $('w\\:p').each((_i, el) => {
        const line = $(el).text().replace(/\s+/g, ' ').trim();
        if (line) paras.push(line);
      });
      fullText = paras.join('\n');

      $('w\\:tbl').each((_ti, tblEl) => {
        const tblRows: string[][] = [];
        $(tblEl)
          .find('w\\:tr')
          .each((_ri, trEl) => {
            const rowCells: string[] = [];
            $(trEl)
              .find('w\\:tc')
              .each((_ci, tcEl) => {
                rowCells.push($(tcEl).text().replace(/\s+/g, ' ').trim());
              });
            if (rowCells.length) tblRows.push(rowCells);
          });
        if (tblRows.length) tables.push(tblRows);
      });
    }
  } else {
    fullText = fileBuffer.toString('utf-8').trim();
  }

  const words = fullText ? fullText.split(/\s+/).filter(Boolean).length : 0;
  const result = { full_text: fullText, word_count: words, tables, slides };
  if (extractFileCache.size >= 24) {
    const oldestKey = extractFileCache.keys().next().value;
    if (oldestKey) extractFileCache.delete(oldestKey);
  }
  extractFileCache.set(sha, result);
  return result;
}

export interface ParsedHtmlBlock {
  kind: 'banner' | 'card' | 'heading' | 'paragraph' | 'bullet' | 'table' | 'image';
  text?: string;
  subtext?: string;
  level?: number;
  bgHex?: string;
  fgHex?: string;
  borderHex?: string;
  table?: string[][];
  tableHeaderBg?: string;
  tableHeaderFg?: string;
  imageData?: string;
}

export function parseHtmlDocument(html: string): {
  title: string;
  sections: Array<{ heading: string; paragraphs: string[]; bullets: string[]; table?: string[][] }>;
  tables: string[][][];
  blocks: ParsedHtmlBlock[];
  tableNames: string[];
} {
  const $ = cheerio.load(html || '');
  const rawCss = $('style')
    .map((_i, el) => $(el).html() || '')
    .get()
    .join('\n');

  const normHex = (raw?: string, fb = ''): string => {
    if (!raw) return fb;
    const m = String(raw).match(/#([0-9a-fA-F]{3,6})\b/);
    if (!m) return fb;
    let h = m[1].toUpperCase();
    if (h.length === 3) h = `${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}`;
    return h.length === 6 ? h : fb;
  };
  const cssColor = (selRe: RegExp, propRe: RegExp, fb: string) => {
    const m = rawCss.match(selRe);
    if (!m) return fb;
    const pm = m[1].match(propRe);
    return pm ? normHex(pm[1], fb) : fb;
  };

  const thBg = cssColor(/(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*([^;]+)/i, '0F172A');
  const thFg = cssColor(/(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}/i, /(?:^|;)\s*color\s*:\s*([^;]+)/i, 'FFFFFF');
  const bannerBg = cssColor(/\.(?:header-banner|cover|hero|slide\.cover)\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*([^;]+)/i, '1E3A8A');
  const boxBg = cssColor(/\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*([^;]+)/i, 'EFF6FF');
  const boxBorder = cssColor(/\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}/i, /border(?:-[a-z]+)?\s*:[^;]*?(#[0-9a-fA-F]{3,6})/i, '2563EB');
  const hColor = cssColor(/(?:h1|h2|\.slide-header\s+h2)\s*\{([^}]*)\}/i, /(?:^|;)\s*color\s*:\s*([^;]+)/i, '1E3A8A');

  $('script, style, noscript, template').remove();
  const cleanTxt = (s: string) => s.replace(/\s+/g, ' ').trim();
  const title = cleanTxt($('title').text()) || cleanTxt($('h1').first().text()) || 'مستند احترافي';
  const tables: string[][][] = [];
  const tableNames: string[] = [];
  const blocks: ParsedHtmlBlock[] = [];
  const sections: Array<{ heading: string; paragraphs: string[]; bullets: string[]; table?: string[][] }> = [];
  const seen = new Set<string>();

  let current = { heading: title, paragraphs: [] as string[], bullets: [] as string[], table: undefined as string[][] | undefined };

  $('.header-banner, .slide.cover, h1, h2, h3, h4, .highlight-box, .card, .kpi, blockquote, ul, ol, table, img, p').each((_i, el) => {
    const $el = $(el);
    const tag = (el.tagName || '').toLowerCase();
    if (tag !== 'table' && $el.closest('table').length > 0) return;
    if ($el.closest('.header-banner, .slide.cover, .highlight-box, .card, .kpi, blockquote').length > 0 &&
        !$el.is('.header-banner, .slide.cover, .highlight-box, .card, .kpi, blockquote, table, img')) {
      return;
    }
    if (tag === 'p' && $el.closest('li').length > 0) return;

    const stAttr = $el.attr('style') || '';
    const inlineBg = normHex((stAttr.match(/background(?:-color)?\s*:\s*([^;]+)/i) || [])[1], '');
    const inlineFg = normHex((stAttr.match(/(?:^|;)\s*color\s*:\s*([^;]+)/i) || [])[1], '');
    const inlineBorder = normHex((stAttr.match(/border[^;]*?(#[0-9a-fA-F]{3,6})/i) || [])[1], '');

    if ($el.is('.header-banner, .slide.cover')) {
      const hTxt = cleanTxt($el.find('h1, h2').first().text());
      const pTxt = cleanTxt($el.find('h3, p').first().text());
      if (hTxt) seen.add(hTxt);
      if (pTxt) seen.add(pTxt);
      if (hTxt || pTxt) {
        blocks.push({ kind: 'banner', text: hTxt || title, subtext: pTxt !== hTxt ? pTxt : '', bgHex: inlineBg || bannerBg, fgHex: inlineFg || 'FFFFFF' });
        if (pTxt && pTxt !== hTxt) current.paragraphs.push(pTxt);
      }
      return;
    }

    if ($el.is('.highlight-box, .card, .kpi, blockquote')) {
      const cTitle = cleanTxt($el.find('h2, h3, h4, strong').first().text());
      const fullTxt = cleanTxt($el.text());
      if (!fullTxt || seen.has(fullTxt)) return;
      seen.add(fullTxt);
      const rest = cTitle && fullTxt.startsWith(cTitle) ? fullTxt.slice(cTitle.length).replace(/^[:\s-]+/, '') : fullTxt;
      blocks.push({
        kind: 'card',
        text: cTitle && rest !== fullTxt ? cTitle : '',
        subtext: rest,
        bgHex: inlineBg || boxBg,
        fgHex: inlineFg || '1E293B',
        borderHex: inlineBorder || boxBorder,
      });
      current.paragraphs.push(fullTxt);
      return;
    }

    if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
      const hTxt = cleanTxt($el.text());
      if (!hTxt || seen.has(hTxt)) return;
      seen.add(hTxt);
      if (current.paragraphs.length || current.bullets.length || current.table) {
        sections.push(current);
      }
      current = { heading: hTxt || title, paragraphs: [], bullets: [], table: undefined };
      blocks.push({ kind: 'heading', text: hTxt, level: Number(tag[1]) || 2, fgHex: inlineFg || hColor });
    } else if (tag === 'p') {
      const txt = cleanTxt($el.text());
      if (txt && !seen.has(txt)) {
        seen.add(txt);
        current.paragraphs.push(txt);
        blocks.push({ kind: 'paragraph', text: txt, fgHex: inlineFg || '1E293B' });
      }
    } else if (tag === 'ul' || tag === 'ol') {
      $el.children('li').each((idx, liEl) => {
        const txt = cleanTxt($(liEl).text());
        if (txt && !seen.has(txt)) {
          seen.add(txt);
          current.bullets.push(txt);
          blocks.push({ kind: 'bullet', text: tag === 'ol' ? `${idx + 1}. ${txt}` : `• ${txt}`, fgHex: '1E293B' });
        }
      });
    } else if (tag === 'img') {
      const src = ($el.attr('src') || '').trim();
      if (/^data:image\/(png|jpeg|jpg|gif|webp);base64,/i.test(src) && src.length > 140) {
        blocks.push({ kind: 'image', imageData: src });
      }
    } else if (tag === 'table') {
      const rows: string[][] = [];
      $el.find('tr').each((_ri, trEl) => {
        const row: string[] = [];
        $(trEl)
          .find('th, td')
          .each((_ci, cellEl) => {
            const cText = cleanTxt($(cellEl).text());
            const cs = Math.max(1, parseInt($(cellEl).attr('colspan') || '1', 10) || 1);
            row.push(cText);
            for (let k = 1; k < cs; k++) row.push('');
          });
        if (row.length && row.some(Boolean)) rows.push(row);
      });
      if (rows.length) {
        tables.push(rows);
        const cap = cleanTxt($el.find('caption').text()) || cleanTxt($el.prev('h2, h3, h4, .table-title').text()) || `جدول_${tables.length}`;
        tableNames.push(cap);
        current.table = rows;
        blocks.push({ kind: 'table', table: rows, tableHeaderBg: thBg, tableHeaderFg: thFg });
      }
    }
  });

  if (current.paragraphs.length || current.bullets.length || current.table) {
    sections.push(current);
  }

  if (!sections.length && !blocks.length) {
    const bodyText = cleanTxt($('body').text());
    if (bodyText) {
      sections.push({ heading: title, paragraphs: [bodyText], bullets: [] });
      blocks.push({ kind: 'paragraph', text: bodyText, fgHex: '0F172A' });
    }
  }

  return { title, sections, tables, blocks, tableNames };
}

const FA_ICON_SYMBOL_MAP: Record<string, string> = {
  'fa-laptop-code': '💻',
  'fa-bullseye': '🎯',
  'fa-check': '✔',
  'fa-globe': '🌐',
  'fa-network-wired': '🔗',
  'fa-clock-rotate-left': '🕒',
  'fa-server': '🖥️',
  'fa-hashtag': '#',
  'fa-layer-group': '📚',
  'fa-sitemap': '🗺️',
  'fa-language': '🔤',
  'fa-laptop': '💻',
  'fa-database': '🗄️',
  'fa-spider': '🕸️',
  'fa-code-compare': '⇄',
  'fa-file-code': '📄',
  'fa-link': '🔗',
  'fa-html5': '🌐',
  'fa-tags': '🏷️',
  'fa-code': '</>',
  'fa-toolbox': '🧰',
  'fa-keyboard': '⌨️',
  'fa-window-maximize': '🪟',
  'fa-triangle-exclamation': '⚠️',
  'fa-css3-alt': '🎨',
  'fa-palette': '🎨',
  'fa-brush': '🖌️',
  'fa-file-import': '📥',
  'fa-crosshairs': '⌖',
  'fa-js': '⚡',
  'fa-js-square': '⚡',
  'fa-bolt': '⚡',
  'fa-box-open': '📦',
  'fa-terminal': '>_',
  'fa-print': '🖨️',
  'fa-bell': '🔔',
  'fa-gears': '⚙️',
  'fa-code-branch': '⑂',
  'fa-rotate': '🔄',
  'fa-cube': '🧊',
  'fa-tree': '🌳',
  'fa-bootstrap': '🅱️',
};

function faClassToSymbol(classAttr?: string): string {
  if (!classAttr) return '';
  const tokens = classAttr.split(/\s+/);
  for (const tok of tokens) {
    if (FA_ICON_SYMBOL_MAP[tok]) return FA_ICON_SYMBOL_MAP[tok];
  }
  return '';
}

function extractCssColorFromRule(css: string, selectorRegex: RegExp, propRegex: RegExp): string {
  const m = css.match(selectorRegex);
  if (!m) return '';
  const pm = m[1].match(propRegex);
  return pm ? pm[1].trim() : '';
}

function extractHtmlNativeTheme($: cheerio.CheerioAPI, docTitle: string): HtmlExtractedTheme | null {
  const rawCss = $('style')
    .map((_i, el) => $(el).html() || '')
    .get()
    .join('\n');
  if (!rawCss.trim()) return null;

  const normalizeHex = (val: string, fb: string) => {
    const s = String(val || '').trim();
    if (/^#[0-9a-fA-F]{6}$/.test(s)) return s.toUpperCase();
    if (/^#[0-9a-fA-F]{3}$/.test(s)) {
      return `#${s[1]}${s[1]}${s[2]}${s[2]}${s[3]}${s[3]}`.toUpperCase();
    }
    return fb;
  };

  let primary = '#A0522D';
  let secondary = '#3E2723';
  const coverRule = rawCss.match(/\.slide\.cover\s*\{([^}]*)\}/i);
  if (coverRule) {
    const gradColors = coverRule[1].match(/#[0-9a-fA-F]{3,6}/g);
    if (gradColors && gradColors.length >= 2) {
      secondary = normalizeHex(gradColors[0], '#3E2723');
      primary = normalizeHex(gradColors[1], '#A0522D');
    } else if (gradColors && gradColors.length === 1) {
      primary = normalizeHex(gradColors[0], '#A0522D');
    }
  } else {
    const borderCol = extractCssColorFromRule(rawCss, /\.slide\s*\{([^}]*)\}/i, /border-top[^;]*(#[0-9a-fA-F]{3,6})/i);
    if (borderCol) primary = normalizeHex(borderCol, '#A0522D');
  }

  const borderTopColor = normalizeHex(
    extractCssColorFromRule(rawCss, /\.slide\s*\{([^}]*)\}/i, /border-top[^;]*(#[0-9a-fA-F]{3,6})/i) || primary,
    primary
  );
  const bg = normalizeHex(
    extractCssColorFromRule(rawCss, /\.slide\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*(#[0-9a-fA-F]{3,6})/i) || '#FFFFFF',
    '#FFFFFF'
  );
  const accent = normalizeHex(
    extractCssColorFromRule(rawCss, /\.slide\.cover\s+i\.main-icon\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) ||
      extractCssColorFromRule(rawCss, /\.student-info\s+span\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) ||
      '#F1C40F',
    '#F1C40F'
  );
  const coverSubtitleColor = normalizeHex(
    extractCssColorFromRule(rawCss, /\.slide\.cover\s+h3\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || '#F5CBA7',
    '#F5CBA7'
  );
  const iconBg = normalizeHex(
    extractCssColorFromRule(rawCss, /\.slide-header\s+i\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*(#[0-9a-fA-F]{3,6})/i) || '#FDF3E8',
    '#FDF3E8'
  );
  const iconColor = normalizeHex(
    extractCssColorFromRule(rawCss, /\.slide-header\s+i\s*\{([^}]*)\}/i, /(?:^|;)\s*color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || primary,
    primary
  );
  const textDark = normalizeHex(
    extractCssColorFromRule(rawCss, /\.slide-content\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || '#34495E',
    '#34495E'
  );
  const bulletIconColor = normalizeHex(
    extractCssColorFromRule(rawCss, /\.slide-content\s+li\s+i\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || '#D35400',
    '#D35400'
  );
  const footerColor = normalizeHex(
    extractCssColorFromRule(rawCss, /\.slide-footer\s*\{([^}]*)\}/i, /color\s*:\s*(#[0-9a-fA-F]{3,6})/i) || '#95A5A6',
    '#95A5A6'
  );
  const fontMatch = rawCss.match(/font-family\s*:\s*['"]?([A-Za-z0-9\s_-]+)/i);
  const fontName = fontMatch ? fontMatch[1].trim() : 'Cairo';

  return {
    name: `التصميم الأصلي (${docTitle.slice(0, 32)})`,
    colors: {
      primary,
      secondary,
      accent,
      bg,
      card_bg: '#FFFFFF',
      text_dark: textDark,
      text_light: '#FFFFFF',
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

export function parseHtmlToSlides(html: string, titleOverride?: string): {
  title: string;
  slides: SlideItem[];
  wordCount: number;
  htmlTheme?: HtmlExtractedTheme | null;
} {
  const $ = cheerio.load(html || '');
  const rawTitle = $('title').text().replace(/\s+/g, ' ').trim();
  const docTitleHint =
    String(titleOverride || '').replace(/\s+/g, ' ').trim() ||
    $('h1').first().text().replace(/\s+/g, ' ').trim() ||
    rawTitle ||
    'عرض تقديمي احترافي';
  const htmlTheme = extractHtmlNativeTheme($, docTitleHint);

  $('script, style, noscript, template, iframe, svg').remove();

  const cleanTxt = (s: string) => s.replace(/\s+/g, ' ').trim();
  const docTitle = docTitleHint;

  const bodyText = cleanTxt($('body').text() || $.root().text());
  const wordCount = bodyText ? bodyText.split(/\s+/).filter(Boolean).length : 0;

  const isRasterDataUrl = (src?: string) =>
    Boolean(src && /^data:image\/(png|jpeg|jpg|webp|gif)/i.test(src) && src.length > 140);

  const extractTableRows = (tblEl: cheerio.Cheerio<any>): string[][] => {
    const rows: string[][] = [];
    tblEl.find('tr').each((_ri, trEl) => {
      const row: string[] = [];
      $(trEl)
        .find('th, td')
        .each((_ci, cellEl) => {
          row.push(cleanTxt($(cellEl).text()));
        });
      if (row.length && row.some(Boolean)) rows.push(row);
    });
    return rows;
  };

  const pushTableSlides = (outSlides: SlideItem[], heading: string, rows: string[][]) => {
    if (!rows.length) return;
    const header = rows[0];
    const body = rows.slice(1);
    const maxBodyPerSlide = 9;
    if (body.length <= maxBodyPerSlide) {
      outSlides.push({ title: heading, bullets: [], slide_type: 'table', table_data: rows });
      return;
    }
    for (let i = 0; i < body.length; i += maxBodyPerSlide) {
      const partIdx = Math.floor(i / maxBodyPerSlide) + 1;
      outSlides.push({
        title: partIdx === 1 ? heading : `${heading} (تابع ${partIdx})`,
        bullets: [],
        slide_type: 'table',
        table_data: [header, ...body.slice(i, i + maxBodyPerSlide)],
      });
    }
  };

  const pushBulletSlides = (
    outSlides: SlideItem[],
    heading: string,
    bullets: string[],
    imageData?: string,
    slideType = 'content',
    extra?: Partial<SlideItem> & { exactSlide?: boolean }
  ) => {
    const cleanBullets = bullets.map(cleanTxt).filter(Boolean);
    if (!cleanBullets.length && !imageData && !extra?.diagram) return;
    const { exactSlide, ...slideExtra } = extra || {};
    const chunkSize = exactSlide ? 14 : 6;
    if (cleanBullets.length <= chunkSize) {
      outSlides.push({
        ...slideExtra,
        title: heading,
        bullets: cleanBullets.length ? cleanBullets : [heading],
        slide_type: slideType,
        image_data: imageData,
      });
      return;
    }
    for (let i = 0; i < cleanBullets.length; i += chunkSize) {
      const part = Math.floor(i / chunkSize) + 1;
      outSlides.push({
        ...(part === 1 ? slideExtra : {}),
        title: part === 1 ? heading : `${heading} (${part})`,
        bullets: cleanBullets.slice(i, i + chunkSize),
        slide_type: slideType,
        image_data: part === 1 ? imageData : undefined,
      });
    }
  };

  const slides: SlideItem[] = [];

  // 1) Fast path: explicit slide / page / section containers (preserves exact slide count!)
  const slideContainers = $('.slide, .ppt-slide, [data-slide], .canva-a4-sheet, main > section, body > section, article.slide')
    .toArray()
    .filter((el) => {
      const $el = $(el);
      if ($el.parents('.slide, .ppt-slide, [data-slide], .canva-a4-sheet').length > 0) return false;
      const tLen = cleanTxt($el.text()).length;
      return tLen > 8 || $el.find('table, img').length > 0;
    });

  if (slideContainers.length >= 2) {
    slideContainers.forEach((el, idx) => {
      const $el = $(el);
      const isCoverSlide = idx === 0 || $el.hasClass('cover');
      const heading =
        cleanTxt($el.find('.slide-header h2, h1, h2, .slide-title, .title').first().text()) ||
        (idx === 0 ? docTitle : `شريحة ${idx + 1}`);

      const headerIconSym =
        faClassToSymbol($el.find('.slide-header i, i.main-icon').first().attr('class')) || undefined;

      const footerSpans = $el
        .find('.slide-footer span')
        .map((_fi, fEl) => cleanTxt($(fEl).text()))
        .get()
        .filter(Boolean);
      const footerLeft = footerSpans[0] || undefined;
      const footerNumber = footerSpans[1] || undefined;

      let slideImg: string | undefined;
      $el.find('img').each((_ii, imgEl) => {
        if (!slideImg) {
          const src = $(imgEl).attr('src');
          if (isRasterDataUrl(src)) slideImg = src;
        }
      });

      // Extract structured visual diagrams (.dns-diagram, .url-diagram, .html-diagram)
      let diagram: SlideDiagram | undefined;
      if ($el.find('.dns-diagram').length > 0) {
        const nodes = $el
          .find('.dns-diagram .dns-node')
          .map((_ni, nEl) => {
            const $n = $(nEl);
            const iconBox = $n.find('.dns-icon');
            const styleAttr = iconBox.attr('style') || '';
            const colMatch = styleAttr.match(/(?:^|;)\s*color\s*:\s*(#[0-9a-fA-F]{3,6})/i);
            const bgMatch = styleAttr.match(/background(?:-color)?\s*:\s*(#[0-9a-fA-F]{3,6})/i);
            return {
              label: cleanTxt($n.find('.dns-label').text()),
              icon: faClassToSymbol(iconBox.find('i').attr('class')) || '🖥️',
              color: colMatch ? colMatch[1] : '#3498DB',
              bg: bgMatch ? bgMatch[1] : '#E8F4FC',
            };
          })
          .get();
        if (nodes.length) diagram = { kind: 'dns', nodes };
      } else if ($el.find('.url-diagram').length > 0) {
        const urlText = cleanTxt($el.find('.url-diagram .url-text').text());
        const nodes = $el
          .find('.url-diagram .url-part .url-label')
          .map((_ni, nEl) => ({ label: cleanTxt($(nEl).text()) }))
          .get();
        if (urlText || nodes.length) diagram = { kind: 'url', urlText, nodes };
      } else if ($el.find('.html-diagram').length > 0) {
        const $hd = $el.find('.html-diagram');
        const tagParts = $hd
          .find('.html-row span')
          .map((_ti, tEl) => ({ label: cleanTxt($(tEl).text()) }))
          .get();
        const headerTxt = cleanTxt($hd.children().first().text());
        const footerSpansDiag = $hd
          .children()
          .last()
          .find('span')
          .map((_si, sEl) => cleanTxt($(sEl).text()))
          .get();
        diagram = {
          kind: 'html_element',
          headerText: headerTxt || 'HTML Element',
          nodes: tagParts,
          footerLeft: footerSpansDiag[0] || 'Start Tag',
          footerRight: footerSpansDiag[1] || 'End Tag',
        };
      }

      if (isCoverSlide) {
        const coverSub = cleanTxt($el.find('h3').first().text());
        const coverMeta = $el
          .find('.student-info p, .cover-meta p')
          .map((_mi, mEl) => cleanTxt($(mEl).text()))
          .get()
          .filter(Boolean);
        const fallbackBullets = !coverMeta.length
          ? $el
              .find('p, li')
              .map((_pi, pEl) => cleanTxt($(pEl).text()))
              .get()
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

      const items: string[] = [];
      const seenItem = new Set<string>();
      $el.find('li, .slide-content > p, .card, .kpi, blockquote').each((_bi, bEl) => {
        const $b = $(bEl);
        if ($b.closest('table, .visual-box, .slide-footer, .slide-header').length > 0) return;
        if ($b.is('p') && $b.closest('li, .card, .kpi').length > 0) return;
        const liSym = $b.is('li') ? faClassToSymbol($b.find('i').first().attr('class')) : '';
        const txt = cleanTxt($b.text());
        if (txt && txt !== heading && !seenItem.has(txt)) {
          seenItem.add(txt);
          items.push(`${liSym ? liSym + ' ' : ''}${txt}`.slice(0, 220));
        }
      });

      const tblEls = $el.find('table').toArray();
      if (items.length || slideImg || diagram || !tblEls.length) {
        const chunkLimit = $el.is('.slide, .ppt-slide, [data-slide]') ? 14 : 6;
        if (items.length <= chunkLimit) {
          slides.push({
            title: heading,
            bullets: items.length ? items : [heading],
            slide_type: 'content',
            icon: headerIconSym,
            footer_left: footerLeft,
            footer_number: footerNumber,
            diagram,
            image_data: slideImg,
          });
        } else {
          pushBulletSlides(slides, heading, items, slideImg, 'content', {
            icon: headerIconSym,
            footer_left: footerLeft,
            footer_number: footerNumber,
            diagram,
          });
        }
      }
      tblEls.forEach((tEl, ti) => {
        const rows = extractTableRows($(tEl));
        pushTableSlides(slides, tblEls.length > 1 ? `${heading} — جدول ${ti + 1}` : heading, rows);
      });
    });

    if (slides.length > 0) {
      return { title: docTitle, slides, wordCount, htmlTheme };
    }
  }

  // 2) General HTML document fast single-pass extraction
  const firstBannerP = cleanTxt($('.header-banner p, header p').first().text()) || '';
  const coverSub =
    firstBannerP && firstBannerP !== docTitle
      ? firstBannerP
      : cleanTxt($('p').first().text()) || 'عرض تقديمي مستخرج من كود HTML';

  const firstRasterImg = $('img')
    .toArray()
    .map((el) => $(el).attr('src'))
    .find((s) => isRasterDataUrl(s));

  slides.push({
    title: docTitle,
    subtitle: coverSub.slice(0, 180),
    bullets: coverSub ? [coverSub.slice(0, 160)] : [],
    slide_type: 'title',
    image_data: firstRasterImg,
  });

  let currentHeading = docTitle;
  let currentBullets: string[] = [];
  let currentImg: string | undefined;
  const seenBlocks = new Set<string>();
  const skipInHeaderBanner = new Set<any>();
  $('.header-banner, header').find('h1, h2, h3, p').each((_i, el) => {
    skipInHeaderBanner.add(el);
  });

  const flushCurrent = () => {
    if (currentBullets.length || currentImg) {
      pushBulletSlides(slides, currentHeading, currentBullets, currentImg, 'content');
      currentBullets = [];
      currentImg = undefined;
    }
  };

  $('h1, h2, h3, h4, p, ul, ol, table, .card, .highlight-box, .kpi, .stat-card, blockquote, img').each((_i, el) => {
    const $el = $(el);
    if (skipInHeaderBanner.has(el)) return;
    if ($el.closest('table').length > 0 && !$el.is('table')) return;
    if (($el.is('p') || $el.is('h4')) && $el.closest('li, .card, .highlight-box, .kpi, .stat-card').length > 0) return;

    const tag = (el.tagName || '').toLowerCase();
    if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
      const hTxt = cleanTxt($el.text());
      if (!hTxt) return;
      flushCurrent();
      currentHeading = hTxt.slice(0, 110);
    } else if (tag === 'img') {
      const src = $el.attr('src');
      if (isRasterDataUrl(src) && src !== firstRasterImg && !currentImg) {
        currentImg = src;
      }
    } else if (tag === 'table') {
      flushCurrent();
      const tblHeading = cleanTxt($el.prev('h2, h3, h4, .table-title, caption').text()) ||
        cleanTxt($el.find('caption').text()) ||
        (currentHeading !== docTitle ? currentHeading : 'جدول البيانات');
      const rows = extractTableRows($el);
      pushTableSlides(slides, tblHeading, rows);
    } else if (tag === 'ul' || tag === 'ol') {
      $el.find('li').each((_li, liEl) => {
        const txt = cleanTxt($(liEl).text());
        if (txt && !seenBlocks.has(txt)) {
          seenBlocks.add(txt);
          currentBullets.push(txt.slice(0, 200));
        }
      });
    } else {
      // p, .card, .highlight-box, .kpi, .stat-card, blockquote
      const cardTitle = cleanTxt($el.find('h2, h3, h4, strong').first().text());
      const fullTxt = cleanTxt($el.text());
      if (!fullTxt || fullTxt === docTitle || fullTxt === coverSub) return;
      const line =
        cardTitle && fullTxt.startsWith(cardTitle) && fullTxt.length > cardTitle.length + 2
          ? `${cardTitle}: ${fullTxt.slice(cardTitle.length).replace(/^[:\s-]+/, '')}`
          : fullTxt;
      if (line && !seenBlocks.has(line)) {
        seenBlocks.add(line);
        currentBullets.push(line.slice(0, 220));
      }
    }
  });

  flushCurrent();

  if (slides.length === 1 && bodyText) {
    const chunks = bodyText
      .split(/[.!؟\n]+/)
      .map(cleanTxt)
      .filter((x) => x.length > 4 && x !== docTitle);
    if (chunks.length) {
      pushBulletSlides(slides, 'محتوى العرض التقديمي', chunks.slice(0, 12));
    }
  }

  return { title: docTitle, slides, wordCount, htmlTheme };
}

export async function buildDocxFile(params: {
  outputDir: string;
  filenamePrefix: string;
  title: string;
  paragraphs?: string[];
  sections?: Array<{ heading: string; paragraphs: string[]; bullets: string[]; table?: string[][] }>;
  blocks?: ParsedHtmlBlock[];
  fontFamily?: string;
  fontSizePt?: number;
  marginInches?: number;
  rtl?: boolean;
}): Promise<{ filename: string; filePath: string }> {
  fs.mkdirSync(params.outputDir, { recursive: true });
  const font = params.fontFamily || 'Cairo';
  const halfPts = Math.round((params.fontSizePt || 12) * 2);
  const marginTwips = Math.round((params.marginInches || 1.0) * 1440);
  const rtl = params.rtl !== false;
  const children: Array<Paragraph | Table> = [];

  const makeStyledTable = (rowsData: string[][], headerBg = '0F172A', headerFg = 'FFFFFF') => {
    const maxCols = Math.max(1, ...rowsData.map((r) => r.length));
    const colPct = Math.floor(100 / maxCols);
    const tRows = rowsData.map(
      (row, rIdx) =>
        new TableRow({
          tableHeader: rIdx === 0,
          children: Array.from({ length: maxCols }, (_x, cIdx) => {
            const cell = row[cIdx] ?? '';
            const fillColor = rIdx === 0 ? headerBg : rIdx % 2 === 0 ? 'F8FAFC' : 'FFFFFF';
            return new TableCell({
              width: { size: colPct, type: WidthType.PERCENTAGE },
              shading: { type: ShadingType.CLEAR, color: 'auto', fill: fillColor },
              margins: { top: 90, bottom: 90, left: 110, right: 110 },
              borders: {
                top: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
                bottom: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
                left: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
                right: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
              },
              children: [
                new Paragraph({
                  alignment: rIdx === 0 ? AlignmentType.CENTER : rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
                  bidirectional: rtl,
                  children: [
                    new TextRun({
                      text: cell || '',
                      bold: rIdx === 0,
                      size: Math.max(18, halfPts - 2),
                      font,
                      color: rIdx === 0 ? headerFg : '0F172A',
                    }),
                  ],
                }),
              ],
            });
          }),
        })
    );
    children.push(
      new Table({
        rows: tRows,
        visuallyRightToLeft: rtl,
        width: { size: 100, type: WidthType.PERCENTAGE },
      })
    );
    children.push(new Paragraph({ text: '' }));
  };

  if (params.blocks && params.blocks.length > 0) {
    for (const blk of params.blocks) {
      if (blk.kind === 'banner') {
        const bg = blk.bgHex || '1E3A8A';
        const fg = blk.fgHex || 'FFFFFF';
        if (blk.text) {
          children.push(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              bidirectional: rtl,
              shading: { type: ShadingType.CLEAR, color: 'auto', fill: bg },
              spacing: { before: 120, after: blk.subtext ? 40 : 180 },
              children: [new TextRun({ text: blk.text, bold: true, size: halfPts + 10, font, color: fg })],
            })
          );
        }
        if (blk.subtext) {
          children.push(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              bidirectional: rtl,
              shading: { type: ShadingType.CLEAR, color: 'auto', fill: bg },
              spacing: { before: 0, after: 180 },
              children: [new TextRun({ text: blk.subtext, size: halfPts, font, color: fg })],
            })
          );
        }
      } else if (blk.kind === 'card') {
        const bg = blk.bgHex || 'EFF6FF';
        const borderCol = blk.borderHex || '2563EB';
        if (blk.text) {
          children.push(
            new Paragraph({
              alignment: rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
              bidirectional: rtl,
              shading: { type: ShadingType.CLEAR, color: 'auto', fill: bg },
              border: { right: { style: BorderStyle.SINGLE, size: 24, space: 8, color: borderCol } },
              spacing: { before: 100, after: 40 },
              children: [new TextRun({ text: blk.text, bold: true, size: halfPts + 2, font, color: borderCol })],
            })
          );
        }
        if (blk.subtext) {
          children.push(
            new Paragraph({
              alignment: rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
              bidirectional: rtl,
              shading: { type: ShadingType.CLEAR, color: 'auto', fill: bg },
              border: { right: { style: BorderStyle.SINGLE, size: 24, space: 8, color: borderCol } },
              spacing: { before: blk.text ? 0 : 80, after: 140 },
              children: [new TextRun({ text: blk.subtext, size: halfPts, font, color: blk.fgHex || '1E293B' })],
            })
          );
        }
      } else if (blk.kind === 'heading' && blk.text) {
        children.push(
          new Paragraph({
            heading: blk.level === 1 ? HeadingLevel.HEADING_1 : HeadingLevel.HEADING_2,
            alignment: blk.level === 1 ? AlignmentType.CENTER : rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
            bidirectional: rtl,
            spacing: { before: 180, after: 120 },
            children: [
              new TextRun({
                text: blk.text,
                bold: true,
                size: blk.level === 1 ? halfPts + 8 : halfPts + 4,
                font,
                color: blk.fgHex || '1E3A8A',
              }),
            ],
          })
        );
      } else if (blk.kind === 'paragraph' && blk.text) {
        children.push(
          new Paragraph({
            alignment: rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
            bidirectional: rtl,
            spacing: { after: 110 },
            children: [new TextRun({ text: blk.text, size: halfPts, font, color: blk.fgHex || '1E293B' })],
          })
        );
      } else if (blk.kind === 'bullet' && blk.text) {
        children.push(
          new Paragraph({
            alignment: rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
            bidirectional: rtl,
            spacing: { after: 80 },
            children: [new TextRun({ text: blk.text, size: halfPts, font, color: blk.fgHex || '1E293B' })],
          })
        );
      } else if (blk.kind === 'table' && blk.table && blk.table.length > 0) {
        makeStyledTable(blk.table, blk.tableHeaderBg || '0F172A', blk.tableHeaderFg || 'FFFFFF');
      } else if (blk.kind === 'image' && blk.imageData) {
        const m = blk.imageData.match(/^data:image\/(png|jpeg|jpg|gif);base64,(.+)$/i);
        if (m) {
          try {
            const imgBuf = Buffer.from(m[2], 'base64');
            const imgType = m[1].toLowerCase() === 'jpeg' ? 'jpg' : (m[1].toLowerCase() as 'png' | 'jpg' | 'gif');
            children.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: 80, after: 140 },
                children: [
                  new ImageRun({
                    data: imgBuf,
                    type: imgType,
                    transformation: { width: 460, height: 260 },
                  }),
                ],
              })
            );
          } catch {
            // ignore bad image
          }
        }
      }
    }
  } else {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        alignment: rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
        bidirectional: rtl,
        spacing: { after: 220 },
        children: [new TextRun({ text: params.title || 'مستند Word احترافي', bold: true, size: halfPts + 10, font, color: '1E3A8A' })],
      })
    );

    const secs = params.sections && params.sections.length
      ? params.sections
      : [{ heading: '', paragraphs: params.paragraphs || [], bullets: [], table: undefined }];

    for (const sec of secs) {
      if (sec.heading && sec.heading !== params.title) {
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_2,
            alignment: rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
            bidirectional: rtl,
            spacing: { before: 180, after: 120 },
            children: [new TextRun({ text: sec.heading, bold: true, size: halfPts + 4, font, color: '0F766E' })],
          })
        );
      }
      for (const p of sec.paragraphs) {
        children.push(
          new Paragraph({
            alignment: rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
            bidirectional: rtl,
            spacing: { after: 120 },
            children: [new TextRun({ text: p, size: halfPts, font })],
          })
        );
      }
      for (const b of sec.bullets) {
        children.push(
          new Paragraph({
            alignment: rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
            bidirectional: rtl,
            spacing: { after: 80 },
            children: [new TextRun({ text: `• ${b}`, size: halfPts, font })],
          })
        );
      }
      if (sec.table && sec.table.length > 0) {
        makeStyledTable(sec.table);
      }
    }
  }

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            margin: { top: marginTwips, bottom: marginTwips, left: marginTwips, right: marginTwips },
          },
        },
        children,
      },
    ],
  });

  const buf = await Packer.toBuffer(doc);
  const safePrefix = (params.filenamePrefix || 'document').replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, '_').slice(0, 48);
  const filename = `${safePrefix || 'document'}_${Date.now()}.docx`;
  const filePath = path.join(params.outputDir, filename);
  fs.writeFileSync(filePath, buf);
  return { filename, filePath };
}

export function buildExcelFromHtml(params: { outputDir: string; html: string; filenamePrefix: string }): {
  filename: string;
  filePath: string;
  sheetsCount: number;
} {
  fs.mkdirSync(params.outputDir, { recursive: true });
  const parsed = parseHtmlDocument(params.html);
  const wb = XLSX.utils.book_new();
  wb.Workbook = { Views: [{ RTL: true }] };

  const parseExcelCell = (val: string): string | number => {
    const t = String(val || '')
      .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
      .replace(/[,٬]/g, '')
      .trim();
    if (/^[+-]?\d+(?:\.\d+)?$/.test(t) && !/^0\d+$/.test(t) && t.length <= 14) {
      const n = Number(t);
      if (Number.isFinite(n)) return n;
    }
    return String(val || '');
  };

  const formatSheet = (ws: XLSX.WorkSheet, rawRows: Array<Array<string | number>>) => {
    const maxCols = Math.max(1, ...rawRows.map((r) => r.length));
    const colWidths = Array.from({ length: maxCols }, (_x, cIdx) => {
      let maxLen = 12;
      for (const r of rawRows) {
        const len = String(r[cIdx] ?? '').length;
        if (len + 4 > maxLen) maxLen = Math.min(50, len + 4);
      }
      return { wch: maxLen };
    });
    ws['!cols'] = colWidths;
    (ws as Record<string, unknown>)['!views'] = [{ rightToLeft: true }];
  };

  const usedNames = new Set<string>();
  const makeUniqueSheetName = (raw: string, idx: number) => {
    let base = (raw || `جدول_${idx + 1}`).replace(/[\\/?*\[\]:]/g, ' ').trim().slice(0, 28) || `جدول_${idx + 1}`;
    let cand = base;
    let sfx = 2;
    while (usedNames.has(cand.toLowerCase())) {
      cand = `${base.slice(0, 24)}_${sfx++}`;
    }
    usedNames.add(cand.toLowerCase());
    return cand;
  };

  if (parsed.tables.length > 0) {
    parsed.tables.forEach((tbl, idx) => {
      const typedRows = tbl.map((row, rIdx) =>
        row.map((cell) => (rIdx === 0 ? cell : parseExcelCell(cell)))
      );
      const ws = XLSX.utils.aoa_to_sheet(typedRows);
      formatSheet(ws, typedRows);
      XLSX.utils.book_append_sheet(wb, ws, makeUniqueSheetName(parsed.tableNames[idx] || `جدول_${idx + 1}`, idx));
    });
  } else {
    const rows: Array<Array<string | number>> = [['القسم / البند', 'التفاصيل / القيمة']];
    parsed.sections.forEach((s) => {
      if (s.heading) rows.push([s.heading, '']);
      s.paragraphs.forEach((p) => {
        const cIdx = p.indexOf(':');
        if (cIdx > 1 && cIdx < 40) {
          rows.push([p.slice(0, cIdx).trim(), parseExcelCell(p.slice(cIdx + 1).trim())]);
        } else {
          rows.push(['نص', p]);
        }
      });
      s.bullets.forEach((b) => rows.push(['بند', b]));
    });
    const ws = XLSX.utils.aoa_to_sheet(rows);
    formatSheet(ws, rows);
    XLSX.utils.book_append_sheet(wb, ws, 'البيانات');
  }

  const safePrefix = (params.filenamePrefix || 'excel_export').replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, '_').slice(0, 48);
  const filename = `${safePrefix || 'excel_export'}_${Date.now()}.xlsx`;
  const filePath = path.join(params.outputDir, filename);
  XLSX.writeFile(wb, filePath);
  return { filename, filePath, sheetsCount: wb.SheetNames.length };
}

export interface VideoJobState {
  job_id: string;
  status: 'queued' | 'running' | 'done' | 'error';
  percent: number;
  stage: string;
  filename?: string;
  download_url?: string;
  preview_url?: string;
  file_size?: number;
  width?: number;
  height?: number;
  fps?: number;
  duration_seconds?: number;
  format?: string;
  has_audio?: boolean;
  pipeline_metrics?: ReturnType<typeof buildPipelineMetrics>;
  error?: string;
}

export const EXAMPLE_VIDEO_HTML = `<!DOCTYPE html><html lang="ar" dir="rtl"><head>  <meta charset="UTF-8" />  <meta name="viewport" content="width=device-width, initial-scale=1.0" />  <title>اختبار تحويل HTML إلى فيديو</title>  <style>    * { box-sizing: border-box; }    body {      margin: 0;      padding: 0;      background: linear-gradient(135deg, #0b0d12 0%, #1a1f2e 100%);      display: flex;      align-items: center;      justify-content: center;      height: 100vh;      font-family: "Segoe UI", Tahoma, sans-serif;      overflow: hidden;    }    .container {      display: flex;      flex-direction: column;      align-items: center;      gap: 2.5vh;    }    .box {      width: 20vw;      height: 20vw;      max-width: 220px;      max-height: 220px;      background: linear-gradient(45deg, #3291ff, #6ee7b7);      border-radius: 28px;      animation: pulse 2s ease-in-out infinite alternate;      box-shadow: 0 0 40px rgba(50, 145, 255, 0.45);    }    @keyframes pulse {      from { transform: scale(0.82); opacity: 0.7; }      to   { transform: scale(1.18); opacity: 1; }    }    .text {      color: #ffffff;      font-size: 3.2vw;      font-weight: 700;      letter-spacing: 0.5px;      animation: fadeIn 1.5s ease-in-out infinite alternate;    }    @keyframes fadeIn {      from { opacity: 0.45; }      to   { opacity: 1; }    }  </style></head><body>  <div class="container">    <div class="box"></div>    <div class="text">اختبار التحويل إلى فيديو — الاستوديو الموحد</div>  </div></body></html>`;

const videoJobs = new Map<string, VideoJobState>();

export function getVideoJob(jobId: string): VideoJobState | undefined {
  return videoJobs.get(jobId);
}

export async function saveUploadedStudioAudio(params: {
  audioDir: string;
  fileBuffer: Buffer;
  originalName: string;
}): Promise<{ audio_id: string; original_name: string; preview_url: string; duration_seconds: number }> {
  fs.mkdirSync(params.audioDir, { recursive: true });
  const ext = path.extname(params.originalName || '.mp3').toLowerCase() || '.mp3';
  const audioId = `aud_up_${Date.now().toString(36)}${ext}`;
  const dest = path.join(params.audioDir, audioId);
  fs.writeFileSync(dest, params.fileBuffer);
  return {
    audio_id: audioId,
    original_name: params.originalName,
    preview_url: `/api/studio/audio/${encodeURIComponent(audioId)}`,
    duration_seconds: 10,
  };
}

export const EDF_PART1_NARRATION_SCRIPT =
  'أهلاً بكم في عرض المحاكاة الأكاديمية لجدولة المهام بأقرب موعدٍ نهائي قبل الحل. تتوزع عشرُ مهامٍ على ثلاثة معالجات بمدى زمنيٍ قدره ثمانٍ وعشرون وحدة؛ حيث أنجزت أربعُ مهامٍ قبل موعدها، بينما أخفقت ستٌ أخرى.';

export const EDF_PART1_HTML = `<!DOCTYPE html>
<html lang="en" dir="ltr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>EDF Scheduler Output — Part 1 (Before Solution)</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; user-select: none; }
  html, body { width: 100vw; height: 100vh; overflow: hidden; background: #0d1117; color: #e6edf3; font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, Tahoma, Arial, sans-serif; }
  #edfApp { width: 100%; height: 100%; display: flex; flex-direction: column; background: #0d1117; }
  .out-header { background: #161b22; border-bottom: 1px solid #30363d; padding: 11px 22px; display: flex; align-items: center; justify-content: space-between; gap: 16px; flex-shrink: 0; }
  .out-title { font-size: 15.5px; font-weight: 700; color: #f0f6fc; display: flex; align-items: center; gap: 10px; }
  .badge { font-size: 11.5px; padding: 3px 11px; border-radius: 999px; background: rgba(248, 81, 73, 0.14); border: 1px solid rgba(248, 81, 73, 0.45); color: #ff7b72; font-weight: 600; }
  .metrics-bar { display: flex; align-items: center; gap: 12px; font-size: 12.5px; color: #8b949e; font-variant-numeric: tabular-nums; }
  .metric-box { background: #0d1117; border: 1px solid #30363d; padding: 4px 11px; border-radius: 6px; color: #c9d1d9; }
  .metric-box b { color: #58a6ff; }
  .metric-box b.warn { color: #ff7b72; }
  .metric-box b.ok { color: #56d364; }
  .out-main { flex: 1; min-height: 0; display: grid; grid-template-columns: 440px 1fr; gap: 14px; padding: 14px 18px; }
  .panel { background: #161b22; border: 1px solid #30363d; border-radius: 10px; padding: 14px; display: flex; flex-direction: column; min-height: 0; }
  .panel-title { font-size: 13.5px; font-weight: 700; color: #58a6ff; margin-bottom: 10px; display: flex; justify-content: space-between; align-items: center; }
  .cpu-summary-box { background: #0d1117; border: 1px solid #30363d; border-radius: 7px; padding: 8px 11px; font-family: Consolas, monospace; font-size: 11.5px; line-height: 1.55; margin-bottom: 10px; color: #c9d1d9; }
  .cpu-line.active { color: #f0f6fc; font-weight: 700; }
  .cpu-tag { color: #58a6ff; font-weight: 700; }
  .job-table { width: 100%; border-collapse: collapse; font-size: 11.5px; font-variant-numeric: tabular-nums; }
  .job-table th { background: #0d1117; color: #8b949e; padding: 5px 6px; border-bottom: 1px solid #30363d; text-align: center; }
  .job-table td { padding: 5px 6px; border-bottom: 1px solid #21262d; text-align: center; color: #c9d1d9; }
  .job-table tr.active-row { background: rgba(88, 166, 255, 0.14); }
  .status-ok { color: #56d364; font-weight: 700; }
  .status-missed { color: #ff7b72; font-weight: 700; }
  .verdict-box { margin-top: auto; background: rgba(248, 81, 73, 0.12); border: 1px solid rgba(248, 81, 73, 0.45); border-radius: 8px; padding: 9px 12px; font-size: 12px; color: #ff7b72; font-weight: 600; }
  .out-footer { background: #161b22; border-top: 1px solid #30363d; padding: 8px 22px; display: flex; justify-content: space-between; font-size: 12px; color: #8b949e; }
</style>
</head>
<body data-composition-duration="21.9">
<div id="edfApp">
  <header class="out-header">
    <div class="out-title">
      <span>Part 1 Output — EDF Before Solution</span>
      <span class="badge">Non-Preemptive EDF | 3 CPUs | Before Solution</span>
    </div>
    <div class="metrics-bar">
      <div class="metric-box">Jobs: <b>10</b></div>
      <div class="metric-box">Met: <b class="ok">4</b></div>
      <div class="metric-box">Missed: <b class="warn">6</b></div>
      <div class="metric-box">Makespan: <b>28</b></div>
    </div>
  </header>
  <main class="out-main">
    <section class="panel">
      <div class="panel-title"><span>CPU Dispatch &amp; Job Output</span><span style="color:#8b949e;font-size:12px;">Makespan = 28</span></div>
      <div class="cpu-summary-box">
        <div class="cpu-line"><span class="cpu-tag">CPU 1:</span> [0-10] j1, [10-18] j8</div>
        <div class="cpu-line"><span class="cpu-tag">CPU 2:</span> [0-1] j10, [1-6] j7, [6-8] j6, [8-11] j3, [11-26] j2</div>
        <div class="cpu-line"><span class="cpu-tag">CPU 3:</span> [1-8] j4, [8-17] j5, [17-28] j9</div>
      </div>
      <table class="job-table">
        <thead><tr><th>Job</th><th>r</th><th>p</th><th>d</th><th>CPU</th><th>Window</th><th>Finish</th><th>Status</th></tr></thead>
        <tbody>
          <tr><td>j1</td><td>0</td><td>10</td><td>10</td><td>CPU 1</td><td>[0-10]</td><td>10</td><td class="status-ok">OK</td></tr>
          <tr><td>j2</td><td>7</td><td>15</td><td>20</td><td>CPU 2</td><td>[11-26]</td><td>26</td><td class="status-missed">MISSED</td></tr>
          <tr><td>j3</td><td>4</td><td>3</td><td>10</td><td>CPU 2</td><td>[8-11]</td><td>11</td><td class="status-missed">MISSED</td></tr>
          <tr><td>j4</td><td>1</td><td>7</td><td>10</td><td>CPU 3</td><td>[1-8]</td><td>8</td><td class="status-ok">OK</td></tr>
          <tr><td>j5</td><td>5</td><td>9</td><td>12</td><td>CPU 3</td><td>[8-17]</td><td>17</td><td class="status-missed">MISSED</td></tr>
          <tr><td>j6</td><td>2</td><td>2</td><td>5</td><td>CPU 2</td><td>[6-8]</td><td>8</td><td class="status-missed">MISSED</td></tr>
          <tr><td>j7</td><td>1</td><td>5</td><td>7</td><td>CPU 2</td><td>[1-6]</td><td>6</td><td class="status-ok">OK</td></tr>
          <tr><td>j8</td><td>6</td><td>8</td><td>16</td><td>CPU 1</td><td>[10-18]</td><td>18</td><td class="status-missed">MISSED</td></tr>
          <tr><td>j9</td><td>8</td><td>11</td><td>20</td><td>CPU 3</td><td>[17-28]</td><td>28</td><td class="status-missed">MISSED</td></tr>
          <tr><td>j10</td><td>0</td><td>1</td><td>12</td><td>CPU 2</td><td>[0-1]</td><td>1</td><td class="status-ok">OK</td></tr>
        </tbody>
      </table>
      <div class="verdict-box">Result: EDF FAILED (6 job(s) missed deadline) — Met: 4 | Missed: 6 (j2, j3, j5, j6, j8, j9) | Makespan = 28 units.</div>
    </section>
    <section class="panel">
      <div class="panel-title"><span>Gantt Chart — Attempt 1: Before Solution (0 → 28)</span><span style="color:#8b949e;font-size:11.5px;">Deadlines: 5, 7, 10, 12, 16, 20</span></div>
    </section>
  </main>
  <footer class="out-footer"><span id="phaseText">EDF Simulation Complete</span><span id="elapsed">21.9s</span></footer>
</div>
<script>
const part1Jobs = [
  { id: 'j1', r: 0, p: 10, d: 10, cpu: 1, start: 0, finish: 10, missed: false },
  { id: 'j2', r: 7, p: 15, d: 20, cpu: 2, start: 11, finish: 26, missed: true },
  { id: 'j3', r: 4, p: 3, d: 10, cpu: 2, start: 8, finish: 11, missed: true },
  { id: 'j4', r: 1, p: 7, d: 10, cpu: 3, start: 1, finish: 8, missed: false },
  { id: 'j5', r: 5, p: 9, d: 12, cpu: 3, start: 8, finish: 17, missed: true },
  { id: 'j6', r: 2, p: 2, d: 5, cpu: 2, start: 6, finish: 8, missed: true },
  { id: 'j7', r: 1, p: 5, d: 7, cpu: 2, start: 1, finish: 6, missed: false },
  { id: 'j8', r: 6, p: 8, d: 16, cpu: 1, start: 10, finish: 18, missed: true },
  { id: 'j9', r: 8, p: 11, d: 20, cpu: 3, start: 17, finish: 28, missed: true },
  { id: 'j10', r: 0, p: 1, d: 12, cpu: 2, start: 0, finish: 1, missed: false }
];
const dispatchOrder = ['j1', 'j10', 'j7', 'j4', 'j6', 'j3', 'j5', 'j8', 'j2', 'j9'];
const deadlineLines = [5, 7, 10, 12, 16, 20];
</script>
</body>
</html>`;

export const EDF_PART2_HTML = `<!DOCTYPE html>
<html lang="en" dir="ltr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>EDF Scheduler Output — Part 2 (After Solution)</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; user-select: none; }
  html, body { width: 100vw; height: 100vh; overflow: hidden; background: #0d1117; color: #e6edf3; font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, Tahoma, Arial, sans-serif; }
  #edfApp { width: 100%; height: 100%; display: flex; flex-direction: column; background: #0d1117; }
  .out-header { background: #161b22; border-bottom: 1px solid #30363d; padding: 11px 22px; display: flex; align-items: center; justify-content: space-between; gap: 16px; flex-shrink: 0; }
  .out-title { font-size: 15.5px; font-weight: 700; color: #f0f6fc; display: flex; align-items: center; gap: 10px; }
  .badge { font-size: 11.5px; padding: 3px 11px; border-radius: 999px; background: rgba(63, 185, 80, 0.14); border: 1px solid rgba(63, 185, 80, 0.45); color: #56d364; font-weight: 600; }
  .metrics-bar { display: flex; align-items: center; gap: 12px; font-size: 12.5px; color: #8b949e; font-variant-numeric: tabular-nums; }
  .metric-box { background: #0d1117; border: 1px solid #30363d; padding: 4px 11px; border-radius: 6px; color: #c9d1d9; }
  .metric-box b { color: #58a6ff; }
  .metric-box b.ok { color: #56d364; }
  .out-main { flex: 1; min-height: 0; display: grid; grid-template-columns: 455px 1fr; gap: 14px; padding: 14px 18px; }
  .panel { background: #161b22; border: 1px solid #30363d; border-radius: 10px; padding: 14px; display: flex; flex-direction: column; min-height: 0; }
  .panel-title { font-size: 13.5px; font-weight: 700; color: #58a6ff; margin-bottom: 10px; display: flex; justify-content: space-between; align-items: center; }
  .cpu-summary-box { background: #0d1117; border: 1px solid #30363d; border-radius: 7px; padding: 8px 11px; font-family: Consolas, monospace; font-size: 11.5px; line-height: 1.55; margin-bottom: 10px; color: #c9d1d9; }
  .cpu-line.active { color: #f0f6fc; font-weight: 700; }
  .cpu-tag { color: #56d364; font-weight: 700; }
  .job-table { width: 100%; border-collapse: collapse; font-size: 11.5px; font-variant-numeric: tabular-nums; }
  .job-table th { background: #0d1117; color: #8b949e; padding: 5px 6px; border-bottom: 1px solid #30363d; text-align: center; }
  .job-table td { padding: 5px 6px; border-bottom: 1px solid #21262d; text-align: center; color: #c9d1d9; }
  .job-table tr.active-row { background: rgba(63, 185, 80, 0.14); }
  .relaxed-d { display: inline-block; padding: 1px 6px; border-radius: 4px; background: rgba(240, 136, 62, 0.18); border: 1px solid rgba(240, 136, 62, 0.55); color: #ffa657; font-weight: 700; }
  .status-ok { color: #56d364; font-weight: 700; }
  .verdict-box.pass { margin-top: auto; background: rgba(63, 185, 80, 0.14); border: 1px solid #3fb950; border-radius: 8px; padding: 9px 12px; font-size: 12px; color: #56d364; font-weight: 600; }
  .out-footer { background: #161b22; border-top: 1px solid #30363d; padding: 8px 22px; display: flex; justify-content: space-between; font-size: 12px; color: #8b949e; }
</style>
</head>
<body data-composition-duration="25">
<div id="edfApp">
  <header class="out-header">
    <div class="out-title">
      <span>Part 2 Output — EDF After Solution</span>
      <span class="badge">Non-Preemptive EDF | 3 CPUs | Deadline Relaxation</span>
    </div>
    <div class="metrics-bar">
      <div class="metric-box">Jobs: <b>10</b></div>
      <div class="metric-box">Met: <b class="ok">10</b></div>
      <div class="metric-box">Missed: <b class="ok">0</b></div>
      <div class="metric-box">Makespan: <b>28</b></div>
    </div>
  </header>
  <main class="out-main">
    <section class="panel">
      <div class="panel-title"><span>Rescheduled CPU &amp; Job Output</span><span style="color:#8b949e;font-size:12px;">Makespan = 28 | Missed = 0</span></div>
      <div class="cpu-summary-box">
        <div class="cpu-line"><span class="cpu-tag">CPU 1:</span> [0-10] j1, [10-18] j8</div>
        <div class="cpu-line"><span class="cpu-tag">CPU 2:</span> [0-1] j10, [1-6] j7, [6-8] j6, [8-11] j3, [11-26] j2</div>
        <div class="cpu-line"><span class="cpu-tag">CPU 3:</span> [1-8] j4, [8-17] j5, [17-28] j9</div>
      </div>
      <table class="job-table">
        <thead><tr><th>Job</th><th>r</th><th>p</th><th>New d</th><th>CPU</th><th>Window</th><th>Finish</th><th>Status</th></tr></thead>
        <tbody>
          <tr><td>j1</td><td>0</td><td>10</td><td>12</td><td>CPU 1</td><td>[0-10]</td><td>10</td><td class="status-ok">OK</td></tr>
          <tr><td>j2</td><td>3</td><td>15</td><td><span class="relaxed-d">26</span></td><td>CPU 2</td><td>[11-26]</td><td>26</td><td class="status-ok">OK</td></tr>
          <tr><td>j3</td><td>5</td><td>3</td><td><span class="relaxed-d">11</span></td><td>CPU 2</td><td>[8-11]</td><td>11</td><td class="status-ok">OK</td></tr>
          <tr><td>j4</td><td>1</td><td>7</td><td>10</td><td>CPU 3</td><td>[1-8]</td><td>8</td><td class="status-ok">OK</td></tr>
          <tr><td>j5</td><td>6</td><td>9</td><td><span class="relaxed-d">17</span></td><td>CPU 3</td><td>[8-17]</td><td>17</td><td class="status-ok">OK</td></tr>
          <tr><td>j6</td><td>2</td><td>2</td><td><span class="relaxed-d">8</span></td><td>CPU 2</td><td>[6-8]</td><td>8</td><td class="status-ok">OK</td></tr>
          <tr><td>j7</td><td>1</td><td>5</td><td>7</td><td>CPU 2</td><td>[1-6]</td><td>6</td><td class="status-ok">OK</td></tr>
          <tr><td>j8</td><td>6</td><td>8</td><td><span class="relaxed-d">18</span></td><td>CPU 1</td><td>[10-18]</td><td>18</td><td class="status-ok">OK</td></tr>
          <tr><td>j9</td><td>8</td><td>11</td><td><span class="relaxed-d">28</span></td><td>CPU 3</td><td>[17-28]</td><td>28</td><td class="status-ok">OK</td></tr>
          <tr><td>j10</td><td>0</td><td>1</td><td>20</td><td>CPU 2</td><td>[0-1]</td><td>1</td><td class="status-ok">OK</td></tr>
        </tbody>
      </table>
      <div class="verdict-box pass">Result: SUCCESS — All 10 scheduled jobs met deadlines (Missed = 0 | Makespan = 28 units).</div>
    </section>
    <section class="panel">
      <div class="panel-title"><span>Gantt Chart — Attempt 2: After Solution (0 → 28)</span><span style="color:#56d364;font-size:11.5px;">Result: SUCCESS — All 10 scheduled jobs met deadlines (Makespan = 28)</span></div>
    </section>
  </main>
  <footer class="out-footer"><span id="phaseText" style="color:#56d364;font-weight:700;">Result: SUCCESS — All 10 scheduled jobs met deadlines</span><span id="elapsed">25.0s</span></footer>
</div>
<script>
const part2Jobs = [
  { id: 'j1', r: 0, p: 10, dOrig: 12, dNew: 12, relaxed: false, cpu: 1, s: 0, e: 10, color: '#2563eb' },
  { id: 'j2', r: 3, p: 15, dOrig: 20, dNew: 26, relaxed: true, cpu: 2, s: 11, e: 26, color: '#60a5fa' },
  { id: 'j3', r: 5, p: 3, dOrig: 10, dNew: 11, relaxed: true, cpu: 2, s: 8, e: 11, color: '#f97316' },
  { id: 'j4', r: 1, p: 7, dOrig: 10, dNew: 10, relaxed: false, cpu: 3, s: 1, e: 8, color: '#fb923c' },
  { id: 'j5', r: 6, p: 9, dOrig: 10, dNew: 17, relaxed: true, cpu: 3, s: 8, e: 17, color: '#16a34a' },
  { id: 'j6', r: 2, p: 2, dOrig: 5, dNew: 8, relaxed: true, cpu: 2, s: 6, e: 8, color: '#4ade80' },
  { id: 'j7', r: 1, p: 5, dOrig: 7, dNew: 7, relaxed: false, cpu: 2, s: 1, e: 6, color: '#dc2626' },
  { id: 'j8', r: 6, p: 8, dOrig: 16, dNew: 18, relaxed: true, cpu: 1, s: 10, e: 18, color: '#f87171' },
  { id: 'j9', r: 8, p: 11, dOrig: 20, dNew: 28, relaxed: true, cpu: 3, s: 17, e: 28, color: '#9333ea' },
  { id: 'j10', r: 0, p: 1, dOrig: 20, dNew: 20, relaxed: false, cpu: 2, s: 0, e: 1, color: '#a855f7' }
];
const dispatchOrder = ['j1', 'j10', 'j7', 'j4', 'j6', 'j3', 'j5', 'j8', 'j2', 'j9'];
const deadlineLines = [7, 8, 10, 11, 12, 17, 18, 20, 26, 28];
</script>
</body>
</html>`;

async function probeMediaDurationSeconds(filePath: string): Promise<number> {
  try {
    const { stdout } = await execFileAsync(
      'ffprobe',
      ['-v', 'error', '-show_entries', 'format=duration', '-of', 'csv=p=0', filePath],
      { timeout: 6000 }
    );
    const val = parseFloat(String(stdout || '').trim());
    return Number.isFinite(val) && val > 0 ? val : 0;
  } catch {
    return 0;
  }
}

async function synthesizeNeuralSpeechMp3(params: {
  text: string;
  voiceName: string;
  outMp3Path: string;
}): Promise<{ ok: boolean; voiceId: string; rawDuration: number }> {
  const isEnglish =
    (params.text.match(/[A-Za-z]/g) || []).length > (params.text.match(/[\u0600-\u06FF]/g) || []).length * 1.4;
  const arVoiceMap: Record<string, string> = {
    Charon: 'ar-SA-HamedNeural',
    Fenrir: 'ar-EG-ShakirNeural',
    Puck: 'ar-AE-HamdanNeural',
    Kore: 'ar-SA-ZariyahNeural',
    Zephyr: 'ar-EG-SalmaNeural',
  };
  const enVoiceMap: Record<string, string> = {
    Charon: 'en-GB-RyanNeural',
    Fenrir: 'en-US-AndrewNeural',
    Puck: 'en-US-GuyNeural',
    Kore: 'en-US-AriaNeural',
    Zephyr: 'en-GB-SoniaNeural',
  };
  const voiceKey = String(params.voiceName || 'Charon');
  const voiceId = isEnglish ? enVoiceMap[voiceKey] || 'en-GB-RyanNeural' : arVoiceMap[voiceKey] || 'ar-SA-HamedNeural';

  const tts = new MsEdgeTTS();
  try {
    await tts.setMetadata(voiceId, OUTPUT_FORMAT.AUDIO_24KHZ_48KBITRATE_MONO_MP3);
    const prosody = new ProsodyOptions();
    prosody.rate = voiceKey === 'Puck' ? '+4%' : 'default';
    prosody.pitch = voiceKey === 'Charon' || voiceKey === 'Fenrir' ? '-2Hz' : 'default';

    const audioBuf = await withTimeout(
      new Promise<Buffer>((resolve, reject) => {
        const { audioStream } = tts.toStream(params.text, prosody);
        const chunks: Buffer[] = [];
        audioStream.on('data', (chunk: Buffer) => chunks.push(chunk));
        audioStream.on('end', () => resolve(Buffer.concat(chunks)));
        audioStream.on('error', (err: unknown) => reject(err));
      }),
      12000
    );

    if (audioBuf && audioBuf.length > 800) {
      fs.writeFileSync(params.outMp3Path, audioBuf);
      const rawDuration = await probeMediaDurationSeconds(params.outMp3Path);
      return { ok: true, voiceId, rawDuration };
    }
    return { ok: false, voiceId, rawDuration: 0 };
  } catch {
    return { ok: false, voiceId, rawDuration: 0 };
  } finally {
    try {
      tts.close();
    } catch {
      // ignore close error
    }
  }
}

export async function generateStudioAudioPreview(params: {
  audioDir: string;
  html: string;
  duration: number;
  autoAudioType: string;
  voiceName: string;
  voiceScript: string;
  notes: string;
  fixedAudioId?: string;
}): Promise<{
  audio_id: string;
  preview_url: string;
  duration_seconds: number;
  voice_name: string;
  mood: string;
  script: string;
}> {
  fs.mkdirSync(params.audioDir, { recursive: true });
  const dur = Math.max(3, Math.min(60, Number(params.duration) || 10));
  const autoType = params.autoAudioType || 'voice_and_music';
  const isEdfHtml =
    /edfApp|Part 1 Output|Part 2 Output|part1Jobs|part2Jobs|Non-Preemptive EDF|EDF Before Solution|EDF After Solution/i.test(
      params.html || ''
    );
  const $ = cheerio.load(params.html || '');
  const extractedText = $('h1, h2, .title, .out-title, .text, p').text().replace(/\s+/g, ' ').trim().slice(0, 220);

  let script = autoType === 'music_only' ? '' : params.voiceScript.trim();
  if (autoType !== 'music_only' && !script) {
    if (isEdfHtml) {
      script = EDF_PART1_NARRATION_SCRIPT;
    } else {
      script = extractedText || 'أهلاً بكم في العرض التقديمي الاحترافي من الاستوديو الموحد.';
    }
  }

  const ai = getGeminiClient();
  if (autoType !== 'music_only' && ai && !params.voiceScript.trim() && !isEdfHtml) {
    try {
      const resp = await withTimeout(
        ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: `اكتب تعليقاً صوتياً عربياً أكاديمياً موجزاً وجذاباً لمدة ${dur} ثانية استناداً إلى هذا النص والملاحظات:\nالمحتوى: ${extractedText}\nالملاحظات: ${params.notes}\nأعد نص التعليق الصوتي فقط بدون شرح.`,
        }),
        3000
      );
      if (resp.text && resp.text.trim()) {
        script = resp.text.trim().slice(0, 400);
      }
    } catch {
      // keep fallback script
    }
  }

  const audioId = params.fixedAudioId
    ? `${path.basename(params.fixedAudioId, '.wav')}.wav`
    : `aud_ai_${Date.now().toString(36)}.wav`;
  const outWav = path.join(params.audioDir, audioId);
  const voiceName = autoType === 'music_only' ? 'موسيقى هادئة بدون صوت بشري' : params.voiceName || 'Charon';

  if (autoType !== 'music_only') {
    const tmpMp3 = path.join(params.audioDir, `tmp_tts_${Date.now().toString(36)}.mp3`);
    try {
      const ttsRes = await synthesizeNeuralSpeechMp3({
        text: script,
        voiceName,
        outMp3Path: tmpMp3,
      });
      if (ttsRes.ok && fs.existsSync(tmpMp3)) {
        const delayMs = ttsRes.rawDuration > 0 && ttsRes.rawDuration + 0.6 < dur ? 450 : 0;
        const speedUpFactor =
          ttsRes.rawDuration > dur - 0.35
            ? Math.min(1.35, Math.max(1.0, (ttsRes.rawDuration + 0.35) / Math.max(2, dur - 0.3)))
            : 1.0;
        const atempoChain = speedUpFactor > 1.02 ? `atempo=${speedUpFactor.toFixed(3)},` : '';
        const delayFilter = delayMs > 0 ? `adelay=${delayMs}|${delayMs},` : '';
        const fadeOutStart = Math.max(0.5, dur - 0.65);

        if (autoType === 'voice_only') {
          await execFileAsync(
            'ffmpeg',
            [
              '-y',
              '-i',
              tmpMp3,
              '-af',
              `${atempoChain}${delayFilter}aformat=channel_layouts=stereo:sample_rates=48000,apad=whole_dur=${dur},atrim=0:${dur},afade=t=out:st=${fadeOutStart}:d=0.6`,
              '-c:a',
              'pcm_s16le',
              outWav,
            ],
            { timeout: 25000 }
          );
          return {
            audio_id: audioId,
            preview_url: `/api/studio/audio/${encodeURIComponent(audioId)}`,
            duration_seconds: dur,
            voice_name: `${voiceName} (${ttsRes.voiceId})`,
            mood: 'تعليق صوتي رجالي أكاديمي مهذب',
            script,
          };
        }

        // voice_and_music: crisp academic male narration over ultra-gentle low-volume harmonic bed
        await execFileAsync(
          'ffmpeg',
          [
            '-y',
            '-i',
            tmpMp3,
            '-f',
            'lavfi',
            '-i',
            `sine=frequency=146.83:sample_rate=48000:duration=${dur}`,
            '-f',
            'lavfi',
            '-i',
            `sine=frequency=220.00:sample_rate=48000:duration=${dur}`,
            '-filter_complex',
            `[0:a]${atempoChain}${delayFilter}aformat=channel_layouts=stereo:sample_rates=48000,apad=whole_dur=${dur},atrim=0:${dur},volume=1.18[speech];` +
              `[1:a][2:a]amix=inputs=2:duration=shortest,lowpass=f=480,afade=t=in:st=0:d=1.0,afade=t=out:st=${fadeOutStart}:d=0.6,volume=0.045[bed];` +
              `[speech][bed]amix=inputs=2:duration=first:dropout_transition=0,alimiter=limit=0.95[aout]`,
            '-map',
            '[aout]',
            '-c:a',
            'pcm_s16le',
            '-t',
            String(dur),
            outWav,
          ],
          { timeout: 25000 }
        );
        return {
          audio_id: audioId,
          preview_url: `/api/studio/audio/${encodeURIComponent(audioId)}`,
          duration_seconds: dur,
          voice_name: `${voiceName} (${ttsRes.voiceId})`,
          mood: 'تعليق صوتي رجالي أكاديمي مهذب + خلفية هادئة',
          script,
        };
      }
    } finally {
      fs.rmSync(tmpMp3, { force: true });
    }
  }

  // Calm soothing ambient background music only (48kHz stereo warm Cmaj9 harmonic pad, zero speech)
  const mood = autoType === 'music_only' ? 'موسيقى خلفية هادئة (بدون أي صوت بشري)' : 'خلفية صوتية متناغمة';
  const fadeOutStart = Math.max(0.8, dur - 1.6);
  await execFileAsync(
    'ffmpeg',
    [
      '-y',
      '-f', 'lavfi', '-i', `sine=frequency=130.81:sample_rate=48000:duration=${dur}`,
      '-f', 'lavfi', '-i', `sine=frequency=196.00:sample_rate=48000:duration=${dur}`,
      '-f', 'lavfi', '-i', `sine=frequency=246.94:sample_rate=48000:duration=${dur}`,
      '-f', 'lavfi', '-i', `sine=frequency=293.66:sample_rate=48000:duration=${dur}`,
      '-filter_complex',
      `[0:a]volume=0.38[c1];` +
        `[1:a]volume=0.26,tremolo=f=0.22:d=0.28[c2];` +
        `[2:a]volume=0.18,tremolo=f=0.16:d=0.35[c3];` +
        `[3:a]volume=0.15,tremolo=f=0.14:d=0.40[c4];` +
        `[c1][c2][c3][c4]amix=inputs=4:duration=shortest:normalize=0,lowpass=f=680,aecho=0.8:0.88:55|85:0.24|0.16,aformat=channel_layouts=stereo:sample_rates=48000,afade=t=in:st=0:d=1.4,afade=t=out:st=${fadeOutStart}:d=1.6,volume=0.28[aout]`,
      '-map',
      '[aout]',
      '-c:a',
      'pcm_s16le',
      outWav,
    ],
    { timeout: 20000 }
  );

  return {
    audio_id: audioId,
    preview_url: `/api/studio/audio/${encodeURIComponent(audioId)}`,
    duration_seconds: dur,
    voice_name: voiceName,
    mood,
    script,
  };
}

export async function aiGenerateVideoHtml(params: {
  prompt: string;
  notes: string;
  width: number;
  height: number;
  duration: number;
}): Promise<{ html: string; model: string }> {
  const ai = getGeminiClient();
  const title = (params.prompt || params.notes || 'عرض فيديو احترافي').split('\n')[0].slice(0, 60);
  const sub = (params.notes || params.prompt || 'تم التصميم بالذكاء الاصطناعي').slice(0, 140);

  if (ai) {
    try {
      const resp = await withTimeout(
        ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: `صمم صفحة HTML5 كاملة مستقلة مع CSS @keyframes متحركة (100vw x 100vh، RTL عربي) مناسبة للتحويل إلى فيديو بأبعاد ${params.width}x${params.height} ومدته ${params.duration} ثانية.\nالفكرة: ${params.prompt}\nالملاحظات: ${params.notes}\nأعد كود HTML الكامل فقط يبدأ بـ <!DOCTYPE html>.`,
        }),
        6000
      );
      const raw = (resp.text || '').replace(/^```html\s*/i, '').replace(/```$/i, '').trim();
      if (raw.includes('<html') && raw.includes('</html>')) {
        return { html: raw, model: 'Gemini Flash' };
      }
    } catch {
      // fallback
    }
  }

  const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const html = `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
  <meta charset="UTF-8" />
  <style>
    * { box-sizing: border-box; }
    body {
      margin: 0; height: 100vh; overflow: hidden;
      display: flex; align-items: center; justify-content: center;
      font-family: 'Cairo', 'Segoe UI', sans-serif;
      background: linear-gradient(135deg, #091e3a 0%, #1d4e89 55%, #008b94 100%);
      color: #ffffff;
    }
    .card {
      width: 82vw; padding: 6vh 5vw; border-radius: 28px; text-align: center;
      background: rgba(15, 23, 42, 0.58); border: 2px solid rgba(245, 158, 11, 0.75);
      box-shadow: 0 24px 60px rgba(0, 0, 0, 0.45);
      animation: floatUp 2.6s ease-in-out infinite alternate;
    }
    h1 { font-size: 4.5vw; margin: 0 0 2vh; color: #f8fafc; }
    p { font-size: 2.2vw; margin: 0; color: #fde68a; line-height: 1.6; }
    @keyframes floatUp {
      from { transform: translateY(10px) scale(0.98); }
      to { transform: translateY(-10px) scale(1.01); }
    }
  </style>
</head>
<body>
  <div class="card">
    <h1>${esc(title)}</h1>
    <p>${esc(sub)}</p>
  </div>
</body>
</html>`;
  return { html, model: 'المولد المحلي الذكي' };
}

export async function aiRefineVideoHtml(params: {
  html: string;
  notes: string;
  width: number;
  height: number;
  duration: number;
}): Promise<{ html: string; model: string }> {
  const ai = getGeminiClient();
  if (ai && params.html.trim()) {
    try {
      const resp = await withTimeout(
        ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: `عدّل كود HTML التالي لتنفيذ هذه الملاحظات الدقيقة مع الحفاظ على RTL والحركات البصرية (${params.width}x${params.height}، ${params.duration}s):\nالملاحظات: ${params.notes}\nأعد كود HTML الكامل فقط:\n${params.html.slice(0, 14000)}`,
        }),
        6000
      );
      const raw = (resp.text || '').replace(/^```html\s*/i, '').replace(/```$/i, '').trim();
      if (raw.includes('<html')) {
        return { html: raw, model: 'Gemini Flash' };
      }
    } catch {
      // fallback
    }
  }
  const gen = await aiGenerateVideoHtml({
    prompt: params.notes,
    notes: params.notes,
    width: params.width,
    height: params.height,
    duration: params.duration,
  });
  return gen;
}

export async function aiProcessHtml(params: {
  html: string;
  action: string;
  customPrompt?: string;
}): Promise<{ processed_html: string; provider: string }> {
  const ai = getGeminiClient();
  const actionMap: Record<string, string> = {
    optimize: 'نظّف كود HTML وثبّت تنسيقات CSS وحسّن عرض الجداول والاتجاه RTL بدون حذف المحتوى.',
    academic: 'نسّق المستند بأسلوب أكاديمي فاخر مناسب للتصدير إلى Word و PowerPoint مع وضوح العناوين والجداول.',
    add_toc_cover: 'أضف صفحة غلاف أنيقة وفهرساً للمحتويات في أعلى مستند HTML.',
    custom: params.customPrompt || 'حسّن تنسيق HTML وتناسق الألوان.',
  };
  const instruction = actionMap[params.action] || actionMap.optimize;

  if (ai) {
    try {
      const resp = await withTimeout(
        ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: `${instruction}\nأعد كود HTML الكامل فقط:\n${params.html.slice(0, 15000)}`,
        }),
        5000
      );
      const raw = (resp.text || '').replace(/^```html\s*/i, '').replace(/```$/i, '').trim();
      if (raw.includes('<')) {
        return { processed_html: raw, provider: 'Gemini Flash' };
      }
    } catch {
      // fallback
    }
  }

  const $ = cheerio.load(params.html || '');
  $('html').attr('dir', 'rtl').attr('lang', 'ar');
  if (params.action === 'add_toc_cover') {
    const headings = $('h1, h2, h3')
      .map((_i, el) => $(el).text().trim())
      .get()
      .filter(Boolean)
      .slice(0, 10);
    const tocItems = headings.map((h, i) => `<li>${i + 1}. ${h}</li>`).join('');
    const coverHtml = `<section style="padding:28px;border:2px solid #1e3a8a;border-radius:12px;margin-bottom:24px;background:#f8fafc;text-align:center;">
      <h1 style="color:#1e3a8a;margin-top:0;">${$('title').text() || $('h1').first().text() || 'مستند منسّق احترافياً'}</h1>
      ${tocItems ? `<div style="text-align:right;margin-top:14px;"><strong>فهرس المحتويات:</strong><ul>${tocItems}</ul></div>` : ''}
    </section>`;
    $('body').prepend(coverHtml);
  }
  return { processed_html: $.html(), provider: 'المعالج الذكي المحلي' };
}

export async function analyzePptxBuffer(fileBuffer: Buffer): Promise<{
  slide_count: number;
  word_count: number;
  tables_count: number;
  images_count: number;
  fonts_used: string[];
  colors_used: string[];
  slides: SlideItem[];
  full_text: string;
  analysis: {
    overall_score: number;
    summary: string;
    strengths: string[];
    weaknesses: string[];
    recommended_templates: Array<{ id: string; name: string; reason: string }>;
    slide_suggestions: Array<{
      slide_number: number;
      original_title: string;
      improved_title: string;
      improved_bullets: string[];
      improvement_reason: string;
      design_tip: string;
    }>;
  };
  provider: string;
}> {
  const zip = await JSZip.loadAsync(fileBuffer);
  const slideFiles = Object.keys(zip.files)
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
    .sort((a, b) => Number(a.match(/\d+/)?.[0] || 0) - Number(b.match(/\d+/)?.[0] || 0));

  const mediaFiles = Object.keys(zip.files).filter((k) => /^ppt\/media\//.test(k));
  const fontsSet = new Set<string>();
  const colorsSet = new Set<string>();
  const slides: SlideItem[] = [];
  let tablesCount = 0;
  let fullText = '';

  const slideXmlList = await Promise.all(slideFiles.map((sPath) => zip.files[sPath].async('string')));
  for (let i = 0; i < slideXmlList.length; i++) {
    const $ = cheerio.load(slideXmlList[i], { xmlMode: true });
    tablesCount += $('a\\:tbl, tbl').length;
    $('a\\:latin, a\\:cs, latin, cs').each((_i, el) => {
      const tf = $(el).attr('typeface');
      if (tf && !tf.startsWith('+')) fontsSet.add(tf);
    });
    $('a\\:srgbClr, srgbClr').each((_i, el) => {
      const val = $(el).attr('val');
      if (val) colorsSet.add(`#${val}`);
    });
    const texts: string[] = [];
    $('a\\:p, p').each((_i, el) => {
      const line = $(el).text().replace(/\s+/g, ' ').trim();
      if (line) texts.push(line);
    });
    const title = texts[0] || `شريحة ${slides.length + 1}`;
    const bullets = texts.slice(1, 8);
    slides.push({ title, bullets, slide_type: slides.length === 0 ? 'title' : 'content' });
    fullText += `${title}\n${bullets.join('\n')}\n\n`;
  }

  const wordCount = fullText.trim() ? fullText.trim().split(/\s+/).length : 0;
  const recs = [
    {
      id: PRESENTATION_CANVA_TEMPLATES[0].id,
      name: PRESENTATION_CANVA_TEMPLATES[0].name,
      reason: 'توازن رسمي عالٍ يبرز العناوين والبيانات التنفيذية بوضوح.',
    },
    {
      id: PRESENTATION_CANVA_TEMPLATES[3].id,
      name: PRESENTATION_CANVA_TEMPLATES[3].name,
      reason: 'أسلوب حديث وألوان فيروزية مريحة للقراءة والعرض التفاعلي.',
    },
    {
      id: PRESENTATION_CANVA_TEMPLATES[8].id,
      name: PRESENTATION_CANVA_TEMPLATES[8].name,
      reason: 'مثالي لتنظيم النقاط والجداول بأسلوب إنفوجرافيك أنيق.',
    },
  ];

  const defaultSuggestions = slides.slice(0, 12).map((s, idx) => ({
    slide_number: idx + 1,
    original_title: s.title,
    improved_title: s.title.length > 60 ? `${s.title.slice(0, 52)}...` : s.title,
    improved_bullets: (s.bullets || []).slice(0, 5).map((b) => b.slice(0, 110)),
    improvement_reason: 'تكثيف النقاط وإبراز الفكرة المحورية لزيادة وضوح الشريحة.',
    design_tip: idx === 0 ? 'استخدام ترويسة غلاف متباينة مع شعار واضح' : 'توزيع النقاط داخل بطاقة منظمة مع هامش مريح',
  }));

  let analysis = {
    overall_score: 8,
    summary: `تم تحليل ${slides.length} شريحة تحتوي على ${wordCount} كلمة و${tablesCount} جدول و${mediaFiles.length} صورة.`,
    strengths: ['تسلسل منطقي لعناصر العرض', 'وجود عناوين واضحة للشرائح'],
    weaknesses: ['يمكن تحسين التباين اللوني وتوحيد الخطوط العربية (RTL)', 'اختصار بعض النقاط الطويلة في بطاقات مركزة'],
    recommended_templates: recs,
    slide_suggestions: defaultSuggestions,
  };
  let provider = 'المحلل الذكي المحلي';

  const ai = getGeminiClient();
  if (ai && slides.length > 0) {
    try {
      const prompt = `حلّل شرائح العرض التقديمي التالية وأعد كائن JSON فقط بالحقول:
{"overall_score": 8, "summary": "...", "strengths": ["..."], "weaknesses": ["..."], "slide_suggestions": [{"slide_number": 1, "original_title": "...", "improved_title": "...", "improved_bullets": ["..."], "improvement_reason": "...", "design_tip": "..."}]}
الشرائح:
${JSON.stringify(slides.slice(0, 10)).slice(0, 8000)}`;
      const resp = await withTimeout(
        ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: prompt,
          config: { responseMimeType: 'application/json' },
        }),
        4500
      );
      const parsed = JSON.parse(resp.text || '{}');
      if (parsed && typeof parsed.summary === 'string') {
        analysis = {
          overall_score: Number(parsed.overall_score) || 8,
          summary: parsed.summary,
          strengths: Array.isArray(parsed.strengths) ? parsed.strengths : analysis.strengths,
          weaknesses: Array.isArray(parsed.weaknesses) ? parsed.weaknesses : analysis.weaknesses,
          recommended_templates: recs,
          slide_suggestions: Array.isArray(parsed.slide_suggestions) && parsed.slide_suggestions.length
            ? parsed.slide_suggestions
            : defaultSuggestions,
        };
        provider = 'Gemini Flash';
      }
    } catch {
      // keep local analysis
    }
  }

  return {
    slide_count: slides.length,
    word_count: wordCount,
    tables_count: tablesCount,
    images_count: mediaFiles.length,
    fonts_used: Array.from(fontsSet),
    colors_used: Array.from(colorsSet).slice(0, 10),
    slides,
    full_text: fullText.trim(),
    analysis,
    provider,
  };
}

export async function pptxChatReply(messages: Array<{ role: string; content: string }>): Promise<string> {
  const ai = getGeminiClient();
  const lastMsg = (messages[messages.length - 1]?.content || '').trim();
  if (ai && lastMsg) {
    try {
      const historyTxt = messages
        .slice(-8)
        .map((m) => `${m.role === 'assistant' ? 'المساعد' : 'المستخدم'}: ${m.content}`)
        .join('\n');
      const resp = await withTimeout(
        ai.models.generateContent({
          model: 'gemini-2.5-flash',
          contents: `أنت مساعد استوديو العروض والمستندات الاحترافي. أجب باللغة العربية باختصار ووضوح عملي:\n${historyTxt}`,
        }),
        5000
      );
      if (resp.text && resp.text.trim()) return resp.text.trim();
    } catch {
      // fallback
    }
  }
  return `تم استلام طلبك: "${lastMsg.slice(0, 80)}". يمكنك تعديل الشرائح أو اختيار قالب من معرض قوالب كانفا ثم الضغط على زر الإنشاء لإنتاج العرض فوراً.`;
}

function wrapCanvasLines(
  ctx: ReturnType<ReturnType<typeof createCanvas>['getContext']>,
  text: string,
  maxWidth: number
): string[] {
  const words = String(text || '').trim().split(/\s+/).filter(Boolean);
  if (!words.length) return [];
  const lines: string[] = [];
  let current = words[0];
  for (let i = 1; i < words.length; i++) {
    const candidate = `${current} ${words[i]}`;
    if (ctx.measureText(candidate).width <= maxWidth) {
      current = candidate;
    } else {
      lines.push(current);
      current = words[i];
      if (lines.length >= 3) break;
    }
  }
  if (current && lines.length < 3) lines.push(current);
  return lines;
}

function renderVideoScenePng(params: {
  html: string;
  width: number;
  height: number;
  outPngPath: string;
}): { titleText: string; bodyLines: string[]; wordCount: number } {
  registerStudioCanvasFonts();
  const $ = cheerio.load(params.html || '');
  const titleText =
    $('h1, .title, .text').first().text().trim() ||
    $('title').text().trim() ||
    'استوديو العروض والمستندات الاحترافي';
  const bodyLines = $('p, h2, h3, li, .subtitle')
    .map((_i, el) => $(el).text().replace(/\s+/g, ' ').trim())
    .get()
    .filter((t) => t && t !== titleText)
    .slice(0, 5);

  const w = params.width;
  const h = params.height;
  const cvs = createCanvas(w, h);
  const ctx = cvs.getContext('2d');

  // Extract subtle hex palette from inline CSS if present
  const styleRaw = $('style').text() || '';
  const hexMatches = styleRaw.match(/#[0-9a-fA-F]{6}/g) || [];
  const bgTop = hexMatches[0] || '#0b1120';
  const bgMid = hexMatches[1] || '#0f2942';
  const bgEnd = hexMatches[2] || '#008b94';

  const grad = ctx.createLinearGradient(0, 0, w, h);
  grad.addColorStop(0, bgTop);
  grad.addColorStop(0.55, bgMid);
  grad.addColorStop(1, bgEnd);
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, w, h);

  // Decorative subtle glow circles
  ctx.fillStyle = 'rgba(255,255,255,0.04)';
  ctx.beginPath();
  ctx.arc(w * 0.14, h * 0.18, Math.min(w, h) * 0.22, 0, Math.PI * 2);
  ctx.fill();
  ctx.beginPath();
  ctx.arc(w * 0.86, h * 0.82, Math.min(w, h) * 0.26, 0, Math.PI * 2);
  ctx.fill();

  // Glass card frame
  const cardX = Math.round(w * 0.06);
  const cardY = Math.round(h * 0.12);
  const cardW = Math.round(w * 0.88);
  const cardH = Math.round(h * 0.76);
  const r = 28;
  ctx.beginPath();
  ctx.moveTo(cardX + r, cardY);
  ctx.lineTo(cardX + cardW - r, cardY);
  ctx.quadraticCurveTo(cardX + cardW, cardY, cardX + cardW, cardY + r);
  ctx.lineTo(cardX + cardW, cardY + cardH - r);
  ctx.quadraticCurveTo(cardX + cardW, cardY + cardH, cardX + cardW - r, cardY + cardH);
  ctx.lineTo(cardX + r, cardY + cardH);
  ctx.quadraticCurveTo(cardX, cardY + cardH, cardX, cardY + cardH - r);
  ctx.lineTo(cardX, cardY + r);
  ctx.quadraticCurveTo(cardX, cardY, cardX + r, cardY);
  ctx.closePath();
  ctx.fillStyle = 'rgba(15, 23, 42, 0.45)';
  ctx.fill();
  ctx.lineWidth = 3;
  ctx.strokeStyle = '#f59e0b';
  ctx.stroke();

  const textMaxW = Math.round(cardW * 0.86);
  const titleFontPx = Math.max(24, Math.round(Math.min(w, h) * 0.056));
  const bodyFontPx = Math.max(16, Math.round(Math.min(w, h) * 0.032));

  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = '#ffffff';
  ctx.font = `bold ${titleFontPx}px "Noto Sans Arabic Bold", "Noto Kufi Arabic Bold", "DejaVu Sans Bold", sans-serif`;

  const titleLines = wrapCanvasLines(ctx, titleText.slice(0, 120), textMaxW);
  const hasBody = bodyLines.length > 0;
  const titleStartY = hasBody ? Math.round(h * 0.34) : Math.round(h * 0.46);
  const titleLineGap = Math.round(titleFontPx * 1.35);

  titleLines.forEach((ln, idx) => {
    ctx.fillText(ln, Math.round(w / 2), titleStartY + idx * titleLineGap, textMaxW);
  });

  if (hasBody) {
    ctx.fillStyle = '#e2e8f0';
    ctx.font = `${bodyFontPx}px "Noto Kufi Arabic", "Noto Sans Arabic Bold", "DejaVu Sans", sans-serif`;
    const bodyStartY = titleStartY + titleLines.length * titleLineGap + Math.round(bodyFontPx * 1.1);
    const bodyGap = Math.round(bodyFontPx * 1.65);
    bodyLines.forEach((ln, idx) => {
      const y = bodyStartY + idx * bodyGap;
      if (y < cardY + cardH - 32) {
        ctx.fillText(ln.slice(0, 90), Math.round(w / 2), y, textMaxW);
      }
    });
  }

  fs.writeFileSync(params.outPngPath, cvs.toBuffer('image/png'));
  const wordCount = `${titleText} ${bodyLines.join(' ')}`.trim().split(/\s+/).filter(Boolean).length;
  return { titleText, bodyLines, wordCount };
}

interface EdfJobEntry {
  id: string;
  r: number;
  p: number;
  d: number;
  dOrig?: number;
  dNew?: number;
  relaxed?: boolean;
  cpu: number;
  start: number;
  finish: number;
  missed: boolean;
  color?: string;
}

interface EdfSceneModel {
  isPart2: boolean;
  title: string;
  badge: string;
  cpuCount: number;
  makespan: number;
  jobs: EdfJobEntry[];
  dispatchOrder: string[];
  deadlineLines: number[];
  cpuLinesText: string[];
  verdictText: string;
  initSec: number;
  stepSec: number;
  totalSec: number;
}

function tryParseEdfScheduleData(html: string): EdfSceneModel | null {
  if (
    !/edfApp|Part 1 Output|Part 2 Output|part1Jobs|part2Jobs|Non-Preemptive EDF|EDF Before Solution|EDF After Solution|Deadline Relaxation/i.test(
      html || ''
    )
  ) {
    return null;
  }
  const $ = cheerio.load(html || '');
  const isPart2 = /Part 2|After Solution|part2Jobs|Deadline Relaxation|relaxed-d|verdict-box\.pass|verdict-box pass/i.test(
    html || ''
  );

  const titleText =
    $('.out-title span').first().text().trim() ||
    (isPart2 ? 'Part 2 Output — EDF After Solution' : 'Part 1 Output — EDF Before Solution');
  const badgeText =
    $('.out-title .badge').first().text().trim() ||
    (isPart2 ? 'Non-Preemptive EDF | 3 CPUs | Deadline Relaxation' : 'Non-Preemptive EDF | 3 CPUs | Before Solution');
  const verdictText =
    $('.verdict-box').text().trim() ||
    (isPart2
      ? 'Result: SUCCESS — All 10 scheduled jobs met deadlines (Missed = 0 | Makespan = 28 units).'
      : 'Result: EDF FAILED (6 job(s) missed deadline) — Met: 4 | Missed: 6 (j2, j3, j5, j6, j8, j9) | Makespan = 28 units.');

  const defaultPart1Jobs: EdfJobEntry[] = [
    { id: 'j1', r: 0, p: 10, d: 10, cpu: 1, start: 0, finish: 10, missed: false },
    { id: 'j2', r: 7, p: 15, d: 20, cpu: 2, start: 11, finish: 26, missed: true },
    { id: 'j3', r: 4, p: 3, d: 10, cpu: 2, start: 8, finish: 11, missed: true },
    { id: 'j4', r: 1, p: 7, d: 10, cpu: 3, start: 1, finish: 8, missed: false },
    { id: 'j5', r: 5, p: 9, d: 12, cpu: 3, start: 8, finish: 17, missed: true },
    { id: 'j6', r: 2, p: 2, d: 5, cpu: 2, start: 6, finish: 8, missed: true },
    { id: 'j7', r: 1, p: 5, d: 7, cpu: 2, start: 1, finish: 6, missed: false },
    { id: 'j8', r: 6, p: 8, d: 16, cpu: 1, start: 10, finish: 18, missed: true },
    { id: 'j9', r: 8, p: 11, d: 20, cpu: 3, start: 17, finish: 28, missed: true },
    { id: 'j10', r: 0, p: 1, d: 12, cpu: 2, start: 0, finish: 1, missed: false },
  ];

  const defaultPart2Jobs: EdfJobEntry[] = [
    { id: 'j1', r: 0, p: 10, d: 12, dOrig: 12, dNew: 12, relaxed: false, cpu: 1, start: 0, finish: 10, missed: false, color: '#2563eb' },
    { id: 'j2', r: 3, p: 15, d: 26, dOrig: 20, dNew: 26, relaxed: true, cpu: 2, start: 11, finish: 26, missed: false, color: '#60a5fa' },
    { id: 'j3', r: 5, p: 3, d: 11, dOrig: 10, dNew: 11, relaxed: true, cpu: 2, start: 8, finish: 11, missed: false, color: '#f97316' },
    { id: 'j4', r: 1, p: 7, d: 10, dOrig: 10, dNew: 10, relaxed: false, cpu: 3, start: 1, finish: 8, missed: false, color: '#fb923c' },
    { id: 'j5', r: 6, p: 9, d: 17, dOrig: 10, dNew: 17, relaxed: true, cpu: 3, start: 8, finish: 17, missed: false, color: '#16a34a' },
    { id: 'j6', r: 2, p: 2, d: 8, dOrig: 5, dNew: 8, relaxed: true, cpu: 2, start: 6, finish: 8, missed: false, color: '#4ade80' },
    { id: 'j7', r: 1, p: 5, d: 7, dOrig: 7, dNew: 7, relaxed: false, cpu: 2, start: 1, finish: 6, missed: false, color: '#dc2626' },
    { id: 'j8', r: 6, p: 8, d: 18, dOrig: 16, dNew: 18, relaxed: true, cpu: 1, start: 10, finish: 18, missed: false, color: '#f87171' },
    { id: 'j9', r: 8, p: 11, d: 28, dOrig: 20, dNew: 28, relaxed: true, cpu: 3, start: 17, finish: 28, missed: false, color: '#9333ea' },
    { id: 'j10', r: 0, p: 1, d: 20, dOrig: 20, dNew: 20, relaxed: false, cpu: 2, start: 0, finish: 1, missed: false, color: '#a855f7' },
  ];

  // Try extracting JS job array if embedded directly (part2Jobs / part1Jobs)
  const jsJobs: EdfJobEntry[] = [];
  const arrMatch = html.match(/(?:part2Jobs|part1Jobs)\s*=\s*\[([\s\S]*?)\];/i);
  if (arrMatch) {
    const objRegex = /\{([^}]+)\}/g;
    let m: RegExpExecArray | null;
    while ((m = objRegex.exec(arrMatch[1])) !== null) {
      const body = m[1];
      const getStr = (k: string) => body.match(new RegExp(`${k}\\s*:\\s*['"]([^'"]+)['"]`))?.[1] || '';
      const getNum = (k: string) => Number(body.match(new RegExp(`${k}\\s*:\\s*(\\d+)`))?.[1]);
      const getBool = (k: string) => /true/i.test(body.match(new RegExp(`${k}\\s*:\\s*(true|false)`))?.[1] || '');
      const id = getStr('id');
      const r = getNum('r');
      const p = getNum('p');
      const dNew = getNum('dNew');
      const dOrig = getNum('dOrig');
      const dRaw = getNum('d');
      const d = Number.isFinite(dNew) ? dNew : dRaw;
      const cpu = getNum('cpu') || 1;
      const start = Number.isFinite(getNum('s')) ? getNum('s') : getNum('start');
      const finish = Number.isFinite(getNum('e')) ? getNum('e') : getNum('finish');
      const color = getStr('color') || undefined;
      const relaxed = getBool('relaxed') || (Number.isFinite(dOrig) && Number.isFinite(dNew) && dNew !== dOrig);
      const missed = isPart2 ? false : getBool('missed');
      if (id && Number.isFinite(r) && Number.isFinite(p) && Number.isFinite(d)) {
        jsJobs.push({
          id,
          r,
          p,
          d,
          dOrig: Number.isFinite(dOrig) ? dOrig : d,
          dNew: Number.isFinite(dNew) ? dNew : d,
          relaxed,
          cpu,
          start: Number.isFinite(start) ? start : 0,
          finish: Number.isFinite(finish) ? finish : (Number.isFinite(start) ? start + p : p),
          missed,
          color,
        });
      }
    }
  }

  // Fallback: extract job rows from static HTML table if present
  const tableJobs: EdfJobEntry[] = [];
  if (jsJobs.length < 4) {
    $('.job-table tbody tr').each((idx, tr) => {
      const tds = $(tr)
        .find('td')
        .map((_i, td) => $(td).text().trim())
        .get();
      if (tds.length >= 8) {
        const id = tds[0];
        const r = Number(tds[1]);
        const p = Number(tds[2]);
        const dNumM = tds[3].match(/\d+/);
        const d = dNumM ? Number(dNumM[0]) : NaN;
        const cpu = Number(tds[4].replace(/[^0-9]/g, '')) || 1;
        const winM = tds[5].match(/(\d+)\s*[-–]\s*(\d+)/);
        const start = winM ? Number(winM[1]) : 0;
        const finish = Number(tds[6]) || (winM ? Number(winM[2]) : start + p);
        const missed = isPart2 ? false : /miss|fail/i.test(tds[7]);
        const relaxed = $(tr).find('.relaxed-d').length > 0;
        if (id && Number.isFinite(r) && Number.isFinite(p) && Number.isFinite(d)) {
          const defP2 = defaultPart2Jobs.find((x) => x.id === id) || defaultPart2Jobs[idx];
          tableJobs.push({
            id,
            r,
            p,
            d,
            dOrig: defP2?.dOrig ?? d,
            dNew: d,
            relaxed: relaxed || Boolean(defP2?.relaxed && isPart2),
            cpu,
            start,
            finish,
            missed,
            color: isPart2 ? defP2?.color : undefined,
          });
        }
      }
    });
  }

  const jobs = jsJobs.length >= 4 ? jsJobs : tableJobs.length >= 4 ? tableJobs : isPart2 ? defaultPart2Jobs : defaultPart1Jobs;
  const orderM = html.match(/dispatchOrder\s*=\s*\[([^\]]+)\]/i);
  let dispatchOrder = ['j1', 'j10', 'j7', 'j4', 'j6', 'j3', 'j5', 'j8', 'j2', 'j9'];
  if (orderM) {
    const parsedOrder = orderM[1]
      .split(',')
      .map((s) => s.replace(/['"\s]/g, ''))
      .filter(Boolean);
    if (parsedOrder.length >= 4) dispatchOrder = parsedOrder;
  } else if (jobs.length >= 4) {
    dispatchOrder = [...jobs].sort((a, b) => a.start - b.start || a.cpu - b.cpu).map((j) => j.id);
  }

  const dlM = html.match(/deadlineLines\s*=\s*\[([^\]]+)\]/i);
  let deadlineLines = isPart2 ? [7, 8, 10, 11, 12, 17, 18, 20, 26, 28] : [5, 7, 10, 12, 16, 20];
  if (dlM) {
    const parsedDl = dlM[1]
      .split(',')
      .map((s) => Number(s.trim()))
      .filter((n) => Number.isFinite(n) && n > 0);
    if (parsedDl.length) deadlineLines = parsedDl;
  }

  const cpuLinesDom = $('.cpu-line')
    .map((_i, el) => $(el).text().replace(/\s+/g, ' ').trim())
    .get()
    .filter(Boolean);
  const cpuLinesText =
    cpuLinesDom.length >= 2
      ? cpuLinesDom
      : [
          'CPU 1: [0-10] j1, [10-18] j8',
          'CPU 2: [0-1] j10, [1-6] j7, [6-8] j6, [8-11] j3, [11-26] j2',
          'CPU 3: [1-8] j4, [8-17] j5, [17-28] j9',
        ];

  const cpuCount = Math.max(3, ...jobs.map((j) => j.cpu));
  const makespan = Math.max(28, ...jobs.map((j) => j.finish));
  const initSec = isPart2 ? 1.3 : 1.2;
  const stepSec = isPart2 ? 1.92 : 1.82;
  const totalSec = isPart2 ? 25.0 : Number((initSec + dispatchOrder.length * stepSec + 2.5).toFixed(1));

  return {
    isPart2,
    title: titleText,
    badge: badgeText,
    cpuCount,
    makespan,
    jobs,
    dispatchOrder,
    deadlineLines,
    cpuLinesText,
    verdictText,
    initSec,
    stepSec,
    totalSec,
  };
}

function drawRoundedRect(
  ctx: ReturnType<ReturnType<typeof createCanvas>['getContext']>,
  x: number,
  y: number,
  w: number,
  h: number,
  r: number
): void {
  const rad = Math.max(0, Math.min(r, w / 2, h / 2));
  ctx.beginPath();
  ctx.moveTo(x + rad, y);
  ctx.lineTo(x + w - rad, y);
  ctx.quadraticCurveTo(x + w, y, x + w, y + rad);
  ctx.lineTo(x + w, y + h - rad);
  ctx.quadraticCurveTo(x + w, y + h, x + w - rad, y + h);
  ctx.lineTo(x + rad, y + h);
  ctx.quadraticCurveTo(x, y + h, x, y + h - rad);
  ctx.lineTo(x, y + rad);
  ctx.quadraticCurveTo(x, y, x + rad, y);
  ctx.closePath();
}

function drawEdfFrame(
  ctx: ReturnType<ReturnType<typeof createCanvas>['getContext']>,
  width: number,
  height: number,
  tSec: number,
  model: EdfSceneModel,
  targetDurationSec: number
): void {
  // Normalized base coordinate system 1280x720 scaled cleanly to target dimensions
  const baseW = 1280;
  const baseH = 720;
  ctx.save();
  ctx.scale(width / baseW, height / baseH);

  // Map playback time proportionately if duration was overridden
  const timelineScale = targetDurationSec > 0 ? model.totalSec / targetDurationSec : 1;
  const simT = Math.min(model.totalSec, Math.max(0, tSec * timelineScale));

  let activeIdx = -1;
  const dispatchedSet = new Set<string>();
  const jobRevealProgress = new Map<string, number>();

  for (let i = 0; i < model.dispatchOrder.length; i++) {
    const startT = model.initSec + i * model.stepSec;
    const ganttAppearT = startT + 0.55;
    const jobId = model.dispatchOrder[i];
    if (simT >= startT) {
      activeIdx = i;
      if (simT >= ganttAppearT) {
        dispatchedSet.add(jobId);
        const rawP = Math.min(1, Math.max(0, (simT - ganttAppearT) / 0.55));
        const eased = 1 - Math.pow(1 - rawP, 3);
        jobRevealProgress.set(jobId, eased);
      }
    }
  }

  const allDoneT = model.initSec + model.dispatchOrder.length * model.stepSec;
  const isCompleted = simT >= allDoneT;
  const verdictAlpha = isCompleted ? Math.min(1, (simT - allDoneT) / 0.45) : 0;

  let metCount = 0;
  let missedCount = 0;
  let curMakespan = 0;
  const activeCpus = new Set<number>();
  for (const job of model.jobs) {
    if (dispatchedSet.has(job.id)) {
      if (job.missed) missedCount++;
      else metCount++;
      if (job.finish > curMakespan) curMakespan = job.finish;
      activeCpus.add(job.cpu);
    }
  }
  const activeJobId = !isCompleted && activeIdx >= 0 ? model.dispatchOrder[activeIdx] : '';

  // 1. Background
  ctx.fillStyle = '#0d1117';
  ctx.fillRect(0, 0, baseW, baseH);

  // 2. Top Header (.out-header)
  ctx.fillStyle = '#161b22';
  ctx.fillRect(0, 0, baseW, 54);
  ctx.strokeStyle = '#30363d';
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(0, 54);
  ctx.lineTo(baseW, 54);
  ctx.stroke();

  ctx.textBaseline = 'middle';
  ctx.textAlign = 'left';
  ctx.fillStyle = '#f0f6fc';
  ctx.font = 'bold 17px "DejaVu Sans Bold", "Noto Sans Arabic Bold", sans-serif';
  ctx.fillText(model.title, 24, 27);
  const titleW = ctx.measureText(model.title).width;

  // Badge pill
  const badgeX = 24 + titleW + 14;
  ctx.font = 'bold 11.5px "DejaVu Sans Bold", sans-serif';
  const badgeTextW = ctx.measureText(model.badge).width;
  const badgeW = badgeTextW + 22;
  drawRoundedRect(ctx, badgeX, 15, badgeW, 24, 12);
  ctx.fillStyle = model.isPart2 ? 'rgba(63, 185, 80, 0.14)' : 'rgba(248, 81, 73, 0.14)';
  ctx.fill();
  ctx.strokeStyle = model.isPart2 ? 'rgba(63, 185, 80, 0.45)' : 'rgba(248, 81, 73, 0.45)';
  ctx.lineWidth = 1;
  ctx.stroke();
  ctx.fillStyle = model.isPart2 ? '#56d364' : '#ff7b72';
  ctx.fillText(model.badge, badgeX + 11, 27);

  // Right Metrics Boxes
  const metrics = [
    { label: 'Jobs: ', val: String(model.jobs.length), color: '#58a6ff' },
    { label: 'Met: ', val: String(metCount), color: '#56d364' },
    { label: 'Missed: ', val: String(missedCount), color: model.isPart2 ? '#56d364' : '#ff7b72' },
    { label: 'Makespan: ', val: String(curMakespan), color: '#58a6ff' },
  ];
  let mxRight = baseW - 24;
  ctx.font = 'bold 12.5px "DejaVu Sans Bold", sans-serif';
  for (let i = metrics.length - 1; i >= 0; i--) {
    const m = metrics[i];
    const lblW = ctx.measureText(m.label).width;
    const valW = ctx.measureText(m.val).width;
    const boxW = lblW + valW + 24;
    const boxX = mxRight - boxW;
    drawRoundedRect(ctx, boxX, 13, boxW, 28, 6);
    ctx.fillStyle = '#0d1117';
    ctx.fill();
    ctx.strokeStyle = '#30363d';
    ctx.lineWidth = 1;
    ctx.stroke();
    ctx.fillStyle = '#c9d1d9';
    ctx.fillText(m.label, boxX + 12, 27);
    ctx.fillStyle = m.color;
    ctx.fillText(m.val, boxX + 12 + lblW, 27);
    mxRight = boxX - 10;
  }

  // 3. Main Grid Area
  const padX = 18;
  const topY = 68;
  const footerH = 38;
  const mainH = baseH - topY - footerH - 14;
  const leftW = 452;
  const gap = 14;
  const rightX = padX + leftW + gap;
  const rightW = baseW - rightX - padX;

  // --- LEFT PANEL: CPU Dispatch / Rescheduled Output ---
  drawRoundedRect(ctx, padX, topY, leftW, mainH, 10);
  ctx.fillStyle = '#161b22';
  ctx.fill();
  ctx.strokeStyle = '#30363d';
  ctx.lineWidth = 1;
  ctx.stroke();

  ctx.textAlign = 'left';
  ctx.fillStyle = '#58a6ff';
  ctx.font = 'bold 14px "DejaVu Sans Bold", sans-serif';
  ctx.fillText(model.isPart2 ? 'Rescheduled CPU & Job Output' : 'CPU Dispatch & Job Output', padX + 14, topY + 22);
  ctx.textAlign = 'right';
  ctx.fillStyle = '#8b949e';
  ctx.font = '11.5px "DejaVu Sans", sans-serif';
  ctx.fillText(
    model.isPart2 ? `Makespan = ${model.makespan} | Missed = 0` : `Makespan = ${model.makespan}`,
    padX + leftW - 14,
    topY + 22
  );

  // CPU summary box
  const cpuBoxX = padX + 14;
  const cpuBoxY = topY + 38;
  const cpuBoxW = leftW - 28;
  const cpuBoxH = 74;
  drawRoundedRect(ctx, cpuBoxX, cpuBoxY, cpuBoxW, cpuBoxH, 7);
  ctx.fillStyle = '#0d1117';
  ctx.fill();
  ctx.strokeStyle = '#30363d';
  ctx.stroke();

  ctx.textAlign = 'left';
  for (let i = 0; i < Math.min(3, model.cpuLinesText.length); i++) {
    const line = model.cpuLinesText[i];
    const colonIdx = line.indexOf(':');
    const tagPart = colonIdx >= 0 ? line.slice(0, colonIdx + 1) : `CPU ${i + 1}:`;
    const restPart = colonIdx >= 0 ? line.slice(colonIdx + 1) : line;
    const isCpuActive = activeCpus.has(i + 1);
    const ly = cpuBoxY + 16 + i * 21;

    ctx.font = 'bold 11px "DejaVu Sans Mono Bold", "DejaVu Sans Mono", monospace';
    if (model.isPart2) {
      ctx.fillStyle = isCpuActive ? '#56d364' : '#2f6f3b';
    } else {
      ctx.fillStyle = isCpuActive ? '#58a6ff' : '#3d638d';
    }
    ctx.fillText(tagPart, cpuBoxX + 10, ly);
    const tagW = ctx.measureText(tagPart).width;

    ctx.font = isCpuActive
      ? 'bold 10.8px "DejaVu Sans Mono Bold", monospace'
      : '10.8px "DejaVu Sans Mono", monospace';
    ctx.fillStyle = isCpuActive ? '#f0f6fc' : '#6e7681';
    ctx.fillText(restPart, cpuBoxX + 10 + tagW + 2, ly);
  }

  // Job Table
  const tblX = padX + 14;
  const tblY = cpuBoxY + cpuBoxH + 10;
  const tblW = leftW - 28;
  const colRatios = [0.10, 0.07, 0.07, 0.11, 0.14, 0.19, 0.12, 0.20];
  const colHeaders = ['Job', 'r', 'p', model.isPart2 ? 'New d' : 'd', 'CPU', 'Window', 'Finish', 'Status'];
  const colXs: number[] = [];
  const colWs: number[] = [];
  let accX = tblX;
  for (let c = 0; c < colRatios.length; c++) {
    const cw = tblW * colRatios[c];
    colXs.push(accX);
    colWs.push(cw);
    accX += cw;
  }

  // Table header
  ctx.fillStyle = '#0d1117';
  ctx.fillRect(tblX, tblY, tblW, 25);
  ctx.strokeStyle = '#30363d';
  ctx.beginPath();
  ctx.moveTo(tblX, tblY + 25);
  ctx.lineTo(tblX + tblW, tblY + 25);
  ctx.stroke();

  ctx.textAlign = 'center';
  ctx.fillStyle = '#8b949e';
  ctx.font = 'bold 11.2px "DejaVu Sans Bold", sans-serif';
  for (let c = 0; c < colHeaders.length; c++) {
    ctx.fillText(colHeaders[c], colXs[c] + colWs[c] / 2, tblY + 13);
  }

  // Table rows
  const rowH = 34;
  for (let rIdx = 0; rIdx < model.jobs.length; rIdx++) {
    const j = model.jobs[rIdx];
    const ry = tblY + 25 + rIdx * rowH;
    const isRevealed = dispatchedSet.has(j.id);
    const isActive = j.id === activeJobId;

    if (isActive) {
      ctx.fillStyle = model.isPart2 ? 'rgba(63, 185, 80, 0.16)' : 'rgba(88, 166, 255, 0.16)';
      ctx.fillRect(tblX, ry, tblW, rowH);
      ctx.fillStyle = model.isPart2 ? '#56d364' : '#58a6ff';
      ctx.fillRect(tblX, ry, 3, rowH);
    } else if (rIdx % 2 === 1) {
      ctx.fillStyle = 'rgba(255, 255, 255, 0.015)';
      ctx.fillRect(tblX, ry, tblW, rowH);
    }

    ctx.strokeStyle = '#21262d';
    ctx.beginPath();
    ctx.moveTo(tblX, ry + rowH);
    ctx.lineTo(tblX + tblW, ry + rowH);
    ctx.stroke();

    const vals = [
      j.id,
      String(j.r),
      String(j.p),
      String(j.dNew ?? j.d),
      isRevealed || isActive ? `CPU ${j.cpu}` : '—',
      isRevealed || isActive ? `[${j.start}-${j.finish}]` : '—',
      isRevealed || isActive ? String(j.finish) : '—',
      isRevealed ? (j.missed ? 'MISSED' : 'OK') : isActive ? '...' : 'PENDING',
    ];

    for (let c = 0; c < vals.length; c++) {
      const cx = colXs[c] + colWs[c] / 2;
      const cy = ry + rowH / 2;
      if (c === 3 && model.isPart2 && j.relaxed) {
        drawRoundedRect(ctx, cx - 14, cy - 9, 28, 18, 4);
        ctx.fillStyle = 'rgba(240, 136, 62, 0.18)';
        ctx.fill();
        ctx.strokeStyle = 'rgba(240, 136, 62, 0.55)';
        ctx.lineWidth = 1;
        ctx.stroke();
        ctx.font = 'bold 11px "DejaVu Sans Mono Bold", monospace';
        ctx.fillStyle = '#ffa657';
      } else if (c === 0) {
        ctx.font = 'bold 11.5px "DejaVu Sans Mono Bold", monospace';
        ctx.fillStyle = isActive ? (model.isPart2 ? '#56d364' : '#58a6ff') : '#f0f6fc';
      } else if (c === 7 && isRevealed) {
        ctx.font = 'bold 11px "DejaVu Sans Bold", sans-serif';
        ctx.fillStyle = j.missed ? '#ff7b72' : '#56d364';
      } else if (c === 7) {
        ctx.font = '10.5px "DejaVu Sans", sans-serif';
        ctx.fillStyle = isActive ? (model.isPart2 ? '#56d364' : '#58a6ff') : '#6e7681';
      } else {
        ctx.font = '11.5px "DejaVu Sans Mono", monospace';
        ctx.fillStyle = isRevealed || isActive ? '#c9d1d9' : '#6e7681';
      }
      ctx.fillText(vals[c], cx, cy);
    }
  }

  // Verdict Box at bottom of left pane
  const verdictY = topY + mainH - 52;
  drawRoundedRect(ctx, tblX, verdictY, tblW, 40, 8);
  if (verdictAlpha > 0.02) {
    ctx.globalAlpha = verdictAlpha;
    ctx.fillStyle = model.isPart2 ? 'rgba(63, 185, 80, 0.14)' : 'rgba(248, 81, 73, 0.13)';
    ctx.fill();
    ctx.strokeStyle = model.isPart2 ? '#3fb950' : 'rgba(248, 81, 73, 0.55)';
    ctx.lineWidth = 1.2;
    ctx.stroke();
    ctx.textAlign = 'left';
    ctx.fillStyle = model.isPart2 ? '#56d364' : '#ff7b72';
    ctx.font = 'bold 10.6px "DejaVu Sans Bold", sans-serif';
    const splitAt = model.verdictText.indexOf('—');
    if (splitAt > 0) {
      ctx.fillText(model.verdictText.slice(0, splitAt).trim(), tblX + 10, verdictY + 13);
      ctx.fillText(model.verdictText.slice(splitAt + 1).trim(), tblX + 10, verdictY + 28);
    } else {
      ctx.fillText(model.verdictText.slice(0, 68), tblX + 10, verdictY + 20);
    }
    ctx.globalAlpha = 1;
  } else {
    ctx.fillStyle = '#0d1117';
    ctx.fill();
    ctx.strokeStyle = '#30363d';
    ctx.stroke();
    ctx.textAlign = 'center';
    ctx.fillStyle = '#6e7681';
    ctx.font = '11px "DejaVu Sans", sans-serif';
    ctx.fillText(
      model.isPart2
        ? 'Applying deadline relaxation & verifying zero-miss EDF schedule...'
        : 'Awaiting full schedule completion for EDF feasibility verdict...',
      tblX + tblW / 2,
      verdictY + 20
    );
  }

  // --- RIGHT PANEL: Gantt Chart ---
  drawRoundedRect(ctx, rightX, topY, rightW, mainH, 10);
  ctx.fillStyle = '#161b22';
  ctx.fill();
  ctx.strokeStyle = '#30363d';
  ctx.lineWidth = 1;
  ctx.stroke();

  ctx.textAlign = 'left';
  ctx.fillStyle = '#58a6ff';
  ctx.font = 'bold 14px "DejaVu Sans Bold", sans-serif';
  ctx.fillText(
    model.isPart2
      ? `Gantt Chart — Attempt 2: After Solution (0 → ${model.makespan})`
      : `Gantt Chart — Attempt 1: Before Solution (0 → ${model.makespan})`,
    rightX + 16,
    topY + 22
  );

  // Legend top-right
  const legendItems = model.isPart2
    ? [
        { label: '0 Missed (Success)', color: '#56d364' },
        { label: 'Relaxed Deadline', color: '#ffa657' },
        { label: 'Deadline Line', color: '#58a6ff', dashed: true },
      ]
    : [
        { label: 'OK (On Time)', color: '#56d364' },
        { label: 'MISSED Deadline', color: '#ff7b72' },
        { label: 'Deadline', color: '#ff7b72', dashed: true },
      ];
  let legX = rightX + rightW - 16;
  ctx.font = '10.8px "DejaVu Sans", sans-serif';
  for (let i = legendItems.length - 1; i >= 0; i--) {
    const it = legendItems[i];
    const lw = ctx.measureText(it.label).width;
    legX -= lw;
    ctx.textAlign = 'left';
    ctx.fillStyle = '#8b949e';
    ctx.fillText(it.label, legX, topY + 22);
    legX -= 16;
    if (it.dashed) {
      ctx.strokeStyle = it.color;
      ctx.lineWidth = 2;
      ctx.setLineDash([3, 2]);
      ctx.beginPath();
      ctx.moveTo(legX + 6, topY + 14);
      ctx.lineTo(legX + 6, topY + 30);
      ctx.stroke();
      ctx.setLineDash([]);
    } else {
      drawRoundedRect(ctx, legX, topY + 17, 10, 10, 2);
      ctx.fillStyle = it.color;
      ctx.fill();
    }
    legX -= 15;
  }

  // Subtitle
  ctx.textAlign = 'left';
  if (model.isPart2 && isCompleted) {
    ctx.fillStyle = '#56d364';
    ctx.font = 'bold 11.5px "DejaVu Sans Bold", sans-serif';
    ctx.fillText(`Result: SUCCESS — All 10 scheduled jobs met deadlines (Makespan = ${model.makespan})`, rightX + 16, topY + 44);
  } else {
    ctx.fillStyle = '#8b949e';
    ctx.font = '11.5px "DejaVu Sans", sans-serif';
    ctx.fillText(
      model.isPart2
        ? `Deadline Relaxation across ${model.cpuCount} CPUs · New deadlines: [${model.deadlineLines.join(', ')}]`
        : `Non-preemptive Earliest-Deadline-First across ${model.cpuCount} CPUs · Critical deadlines: [${model.deadlineLines.join(', ')}]`,
      rightX + 16,
      topY + 44
    );
  }

  // Gantt Track Coordinates
  const labelColW = 76;
  const trackX = rightX + 16 + labelColW;
  const trackW = rightW - 32 - labelColW - 12;
  const lanesTopY = topY + 72;
  const axisReserveH = 38;
  const laneGap = 16;
  const lanesAvailH = mainH - 72 - axisReserveH - 18;
  const laneH = Math.floor((lanesAvailH - laneGap * (model.cpuCount - 1)) / model.cpuCount);

  const timeToX = (tVal: number) => trackX + (tVal / model.makespan) * trackW;

  // Vertical grid lines (step 2)
  ctx.lineWidth = 1;
  for (let tick = 0; tick <= model.makespan; tick += 2) {
    const gx = timeToX(tick);
    ctx.strokeStyle = tick === 0 || tick === model.makespan ? '#30363d' : '#1f242c';
    ctx.beginPath();
    ctx.moveTo(gx, lanesTopY);
    ctx.lineTo(gx, lanesTopY + model.cpuCount * laneH + (model.cpuCount - 1) * laneGap);
    ctx.stroke();
  }

  // Lanes & Labels
  for (let cIdx = 0; cIdx < model.cpuCount; cIdx++) {
    const cpuNum = cIdx + 1;
    const ly = lanesTopY + cIdx * (laneH + laneGap);
    const isCpuLit = activeCpus.has(cpuNum);

    drawRoundedRect(ctx, rightX + 16, ly, labelColW - 8, laneH, 8);
    ctx.fillStyle = isCpuLit
      ? model.isPart2
        ? 'rgba(63, 185, 80, 0.14)'
        : 'rgba(88, 166, 255, 0.14)'
      : '#0d1117';
    ctx.fill();
    ctx.strokeStyle = isCpuLit ? (model.isPart2 ? '#56d364' : '#58a6ff') : '#30363d';
    ctx.lineWidth = 1;
    ctx.stroke();

    ctx.textAlign = 'center';
    ctx.fillStyle = isCpuLit ? (model.isPart2 ? '#56d364' : '#58a6ff') : '#8b949e';
    ctx.font = 'bold 13px "DejaVu Sans Bold", sans-serif';
    ctx.fillText(`CPU ${cpuNum}`, rightX + 16 + (labelColW - 8) / 2, ly + laneH / 2 - 8);
    ctx.fillStyle = '#6e7681';
    ctx.font = '10.5px "DejaVu Sans", sans-serif';
    ctx.fillText('Worker', rightX + 16 + (labelColW - 8) / 2, ly + laneH / 2 + 10);

    drawRoundedRect(ctx, trackX, ly, trackW, laneH, 8);
    ctx.fillStyle = '#0d1117';
    ctx.fill();
    ctx.strokeStyle = '#30363d';
    ctx.stroke();
  }

  // Deadline vertical dashed lines
  const lanesBottomY = lanesTopY + model.cpuCount * laneH + (model.cpuCount - 1) * laneGap;
  ctx.font = 'bold 10px "DejaVu Sans Mono Bold", monospace';
  ctx.textAlign = 'center';
  for (const dl of model.deadlineLines) {
    if (dl > model.makespan) continue;
    const dx = timeToX(dl);
    ctx.save();
    ctx.strokeStyle = model.isPart2 ? 'rgba(88, 166, 255, 0.45)' : 'rgba(255, 123, 114, 0.55)';
    ctx.lineWidth = 1.5;
    ctx.setLineDash([5, 4]);
    ctx.beginPath();
    ctx.moveTo(dx, lanesTopY - 4);
    ctx.lineTo(dx, lanesBottomY + 4);
    ctx.stroke();
    ctx.restore();

    ctx.fillStyle = model.isPart2 ? '#58a6ff' : '#ff7b72';
    ctx.fillText(`d=${dl}`, dx, lanesTopY - 12);
  }

  // Job Blocks on Gantt Lanes
  const paletteOk = ['#1f6feb', '#2ea043', '#388bfd', '#238636'];
  const paletteMissed = ['#da3633', '#b62324', '#d29922', '#e16f24', '#c93c37', '#a40e26'];
  let okColorIdx = 0;
  let missColorIdx = 0;
  const blockColors = new Map<string, string>();
  for (const jb of model.jobs) {
    if (jb.color) {
      blockColors.set(jb.id, jb.color);
    } else if (jb.missed) {
      blockColors.set(jb.id, paletteMissed[missColorIdx++ % paletteMissed.length]);
    } else {
      blockColors.set(jb.id, paletteOk[okColorIdx++ % paletteOk.length]);
    }
  }

  for (const jb of model.jobs) {
    const rev = jobRevealProgress.get(jb.id);
    if (!rev || rev <= 0.01) continue;
    const cIdx = jb.cpu - 1;
    const ly = lanesTopY + cIdx * (laneH + laneGap);
    const fullX = timeToX(jb.start);
    const fullW = Math.max(18, timeToX(jb.finish) - fullX);
    const curScaleX = 0.35 + 0.65 * rev;
    const drawW = Math.max(14, fullW * curScaleX);
    const drawH = laneH - 16;
    const drawY = ly + 8;

    ctx.save();
    ctx.globalAlpha = Math.min(1, rev * 1.15);

    if (jb.missed) {
      ctx.shadowColor = 'rgba(248, 81, 73, 0.45)';
      ctx.shadowBlur = 10;
    } else {
      ctx.shadowColor = model.isPart2 ? 'rgba(63, 185, 80, 0.25)' : 'rgba(88, 166, 255, 0.25)';
      ctx.shadowBlur = 6;
    }

    drawRoundedRect(ctx, fullX + 1, drawY, drawW - 2, drawH, 7);
    ctx.fillStyle = blockColors.get(jb.id) || '#1f6feb';
    ctx.fill();

    ctx.shadowBlur = 0;
    ctx.lineWidth = jb.missed ? 2 : 1.5;
    ctx.strokeStyle = jb.missed ? '#ff7b72' : model.isPart2 ? 'rgba(255,255,255,0.38)' : '#79c0ff';
    ctx.stroke();

    // Job label inside block
    ctx.fillStyle = '#ffffff';
    ctx.textAlign = 'center';
    const showD = jb.dNew ?? jb.d;
    if (drawW >= 95) {
      ctx.font = 'bold 13px "DejaVu Sans Mono Bold", sans-serif';
      ctx.fillText(jb.id, fullX + drawW / 2, drawY + drawH * 0.34);
      ctx.font = '11px "DejaVu Sans Mono", monospace';
      ctx.fillStyle = 'rgba(255,255,255,0.92)';
      ctx.fillText(`[${jb.start}-${jb.finish}]`, fullX + drawW / 2, drawY + drawH * 0.57);
      ctx.font = 'bold 10px "DejaVu Sans Bold", sans-serif';
      ctx.fillStyle = jb.missed ? '#ffdcd7' : '#aff5b4';
      ctx.fillText(jb.missed ? `MISSED (d=${showD})` : `OK (d=${showD})`, fullX + drawW / 2, drawY + drawH * 0.79);
    } else if (drawW >= 42) {
      ctx.font = 'bold 11.5px "DejaVu Sans Mono Bold", sans-serif';
      ctx.fillText(jb.id, fullX + drawW / 2, drawY + drawH * 0.38);
      ctx.font = '9.5px "DejaVu Sans Mono", monospace';
      ctx.fillText(`${jb.start}-${jb.finish}`, fullX + drawW / 2, drawY + drawH * 0.68);
    } else {
      ctx.font = 'bold 10px "DejaVu Sans Mono Bold", sans-serif';
      ctx.fillText(jb.id, fullX + drawW / 2, drawY + drawH / 2);
    }
    ctx.restore();
  }

  // Time Axis (0..28 step 2)
  const axisY = lanesBottomY + 18;
  ctx.strokeStyle = '#30363d';
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(trackX, lanesBottomY + 6);
  ctx.lineTo(trackX + trackW, lanesBottomY + 6);
  ctx.stroke();

  ctx.textAlign = 'center';
  ctx.fillStyle = '#8b949e';
  ctx.font = '11px "DejaVu Sans Mono", monospace';
  for (let tick = 0; tick <= model.makespan; tick += 2) {
    const tx = timeToX(tick);
    ctx.beginPath();
    ctx.moveTo(tx, lanesBottomY + 4);
    ctx.lineTo(tx, lanesBottomY + 9);
    ctx.stroke();
    ctx.fillText(String(tick), tx, axisY + 3);
  }

  // 4. Bottom Footer (.out-footer)
  const footY = baseH - footerH;
  ctx.fillStyle = '#161b22';
  ctx.fillRect(0, footY, baseW, footerH);
  ctx.strokeStyle = '#30363d';
  ctx.beginPath();
  ctx.moveTo(0, footY);
  ctx.lineTo(baseW, footY);
  ctx.stroke();

  let phaseMsg = model.isPart2
    ? 'Initializing Rescheduled EDF Verification (3 CPUs, 10 Jobs, Deadline Relaxation)...'
    : 'Initializing Non-Preemptive EDF Scheduler (3 CPUs, 10 Jobs)...';
  if (isCompleted) {
    phaseMsg = model.isPart2
      ? `Result: SUCCESS — All ${metCount} scheduled jobs met deadlines | Missed: 0 | Makespan = ${model.makespan} units`
      : `Simulation Complete — Met: ${metCount} | Missed: ${missedCount} | Makespan = ${model.makespan} units`;
  } else if (activeIdx >= 0) {
    const ajId = model.dispatchOrder[activeIdx];
    const aj = model.jobs.find((x) => x.id === ajId);
    if (aj) {
      const showD = aj.dNew ?? aj.d;
      phaseMsg = model.isPart2
        ? `Dispatching ${aj.id} → CPU ${aj.cpu} [${aj.start}-${aj.finish}] (r=${aj.r}, ${aj.relaxed ? `Relaxed d=${showD}` : `d=${showD}`}) — ON TIME`
        : `Dispatching ${aj.id} → CPU ${aj.cpu} [${aj.start}-${aj.finish}] (r=${aj.r}, d=${aj.d}) — ${aj.missed ? 'MISSED DEADLINE' : 'ON TIME'}`;
    }
  }

  ctx.textAlign = 'left';
  ctx.fillStyle = isCompleted ? (model.isPart2 ? '#56d364' : '#ff7b72') : '#c9d1d9';
  ctx.font = isCompleted && model.isPart2 ? 'bold 12px "DejaVu Sans Bold", sans-serif' : '12px "DejaVu Sans", sans-serif';
  ctx.fillText(phaseMsg, 24, footY + footerH / 2);

  ctx.textAlign = 'right';
  ctx.fillStyle = model.isPart2 ? '#56d364' : '#58a6ff';
  ctx.font = 'bold 12px "DejaVu Sans Mono Bold", monospace';
  ctx.fillText(`${Math.min(targetDurationSec, tSec).toFixed(1)}s / ${targetDurationSec.toFixed(1)}s`, baseW - 24, footY + footerH / 2);

  ctx.restore();
}

async function renderAnimatedEdfVideo(params: {
  model: EdfSceneModel;
  width: number;
  height: number;
  fps: number;
  duration: number;
  fmt: string;
  quality: string;
  outPath: string;
  audioFilePath?: string;
  audioFitMode?: string;
  audioVolume?: number;
  useInlineAutoAudio?: boolean;
  youtubeHdProfile?: boolean;
  onProgress?: (pct: number, stage: string) => void;
}): Promise<void> {
  registerStudioCanvasFonts();
  const { width, height, fps, duration, fmt, quality, outPath, model } = params;
  const totalFrames = Math.max(1, Math.round(duration * fps));
  const cvs = createCanvas(width, height);
  const ctx = cvs.getContext('2d');

  const ffmpegArgs: string[] = [
    '-y',
    '-f', 'rawvideo',
    '-pix_fmt', 'rgba',
    '-s', `${width}x${height}`,
    '-r', String(fps),
    '-i', 'pipe:0',
  ];

  const hasAudioFile = Boolean(params.audioFilePath && fs.existsSync(params.audioFilePath) && fmt !== 'gif');
  const useInlineAudio = !hasAudioFile && Boolean(params.useInlineAutoAudio) && fmt !== 'gif';

  if (hasAudioFile && params.audioFilePath) {
    if (params.audioFitMode === 'loop') {
      ffmpegArgs.push('-stream_loop', '-1');
    }
    ffmpegArgs.push('-i', params.audioFilePath);
  } else if (useInlineAudio) {
    ffmpegArgs.push(
      '-f', 'lavfi', '-t', String(duration), '-i', 'sine=frequency=130.81:sample_rate=48000',
      '-f', 'lavfi', '-t', String(duration), '-i', 'sine=frequency=196.00:sample_rate=48000',
      '-f', 'lavfi', '-t', String(duration), '-i', 'sine=frequency=246.94:sample_rate=48000',
      '-f', 'lavfi', '-t', String(duration), '-i', 'sine=frequency=293.66:sample_rate=48000'
    );
  }

  ffmpegArgs.push('-t', String(duration));

  if (fmt === 'gif') {
    ffmpegArgs.push(
      '-vf',
      `fps=12,scale=${Math.min(width, 960)}:-1:flags=lanczos,split[s0][s1];[s0]palettegen[p];[s1][p]paletteuse`
    );
  } else if (fmt === 'webm') {
    ffmpegArgs.push(
      '-c:v', 'libvpx-vp9',
      '-deadline', 'realtime',
      '-cpu-used', '8',
      '-row-mt', '1',
      '-b:v', '1.8M',
      '-pix_fmt', 'yuv420p'
    );
  } else {
    const preset = params.youtubeHdProfile ? 'medium' : quality === 'high' ? 'veryfast' : 'ultrafast';
    const crf = quality === 'draft' ? '26' : quality === 'high' || params.youtubeHdProfile ? '18' : '21';
    ffmpegArgs.push(
      '-c:v', 'libx264',
      '-preset', preset,
      '-crf', crf,
      '-profile:v', 'high',
      '-level', '4.0',
      '-threads', '0',
      '-pix_fmt', 'yuv420p',
      '-movflags', '+faststart'
    );
  }

  const vol = Math.max(0.1, Math.min(2.0, Number(params.audioVolume) || 1.0));
  if (hasAudioFile) {
    ffmpegArgs.push(
      '-map', '0:v:0',
      '-map', '1:a:0',
      '-filter:a', `volume=${vol}`,
      '-c:a', fmt === 'webm' ? 'libopus' : 'aac',
      '-ar', fmt === 'webm' ? '48000' : '48000',
      '-b:a', '192k',
      '-shortest'
    );
  } else if (useInlineAudio) {
    const fadeOutStart = Math.max(0.5, duration - 1.4);
    const effVol = (0.28 * vol).toFixed(2);
    ffmpegArgs.push(
      '-filter_complex',
      `[1:a][2:a][3:a][4:a]amix=inputs=4:duration=shortest:normalize=0,lowpass=f=680,aformat=channel_layouts=stereo:sample_rates=48000,afade=t=in:st=0:d=1.2,afade=t=out:st=${fadeOutStart}:d=1.4,volume=${effVol}[aout]`,
      '-map', '0:v:0',
      '-map', '[aout]',
      '-c:a', fmt === 'webm' ? 'libopus' : 'aac',
      '-ar', '48000',
      '-b:a', '192k',
      '-shortest'
    );
  }

  ffmpegArgs.push(outPath);

  const ff = spawn('ffmpeg', ffmpegArgs, { stdio: ['pipe', 'ignore', 'pipe'] });
  let stderrText = '';
  ff.stderr.on('data', (chunk: Buffer) => {
    if (stderrText.length < 4000) stderrText += chunk.toString('utf8');
  });

  const closePromise = new Promise<void>((resolve, reject) => {
    ff.on('error', reject);
    ff.on('close', (code) => {
      if (code === 0) resolve();
      else reject(new Error(`FFmpeg exited ${code}: ${stderrText.slice(-300)}`));
    });
  });

  for (let f = 0; f < totalFrames; f++) {
    const tSec = f / fps;
    drawEdfFrame(ctx, width, height, tSec, model, duration);
    const frameBuf = Buffer.from(ctx.getImageData(0, 0, width, height).data);
    if (!ff.stdin.write(frameBuf)) {
      await once(ff.stdin, 'drain');
    }
    if (params.onProgress && f % Math.max(1, Math.floor(totalFrames / 10)) === 0) {
      const pct = Math.min(92, Math.round(30 + (f / totalFrames) * 62));
      params.onProgress(pct, `جاري تصيير الإطارات المتحركة (${f + 1}/${totalFrames})...`);
    }
  }
  ff.stdin.end();
  await closePromise;
}

let _readyEdfDemoPromise: Promise<Record<string, unknown>> | null = null;
let _readyEdfPart2Promise: Promise<Record<string, unknown>> | null = null;

export async function ensureReadyEdfDemoVideo(
  outputDir: string,
  audioDir: string
): Promise<Record<string, unknown>> {
  const filename = 'edf_part1_before_solution.mp4';
  const fixedAudioId = 'aud_edf_part1_academic.wav';
  const outPath = path.join(outputDir, filename);
  const audioPath = path.join(audioDir, fixedAudioId);

  if (fs.existsSync(outPath) && fs.statSync(outPath).size > 40000 && fs.existsSync(audioPath)) {
    const fsize = fs.statSync(outPath).size;
    return {
      success: true,
      filename,
      download_url: `/api/studio/download/${encodeURIComponent(filename)}`,
      preview_url: `/api/studio/media/${encodeURIComponent(filename)}`,
      audio_id: fixedAudioId,
      audio_url: `/api/studio/audio/${encodeURIComponent(fixedAudioId)}`,
      file_size: fsize,
      width: 1280,
      height: 720,
      fps: 24,
      duration_seconds: 21.9,
      format: 'mp4',
      has_audio: true,
      voice_name: 'Charon',
      auto_audio_type: 'voice_and_music',
      voice_script: EDF_PART1_NARRATION_SCRIPT,
      html: EDF_PART1_HTML,
    };
  }

  if (_readyEdfDemoPromise) {
    return _readyEdfDemoPromise;
  }

  _readyEdfDemoPromise = (async () => {
    fs.mkdirSync(outputDir, { recursive: true });
    fs.mkdirSync(audioDir, { recursive: true });

    const audioOut = await generateStudioAudioPreview({
      audioDir,
      html: EDF_PART1_HTML,
      duration: 21.9,
      autoAudioType: 'voice_and_music',
      voiceName: 'Charon',
      voiceScript: EDF_PART1_NARRATION_SCRIPT,
      notes: 'صوت رجالي أكاديمي هادئ ومهذب',
      fixedAudioId,
    });

    const model = tryParseEdfScheduleData(EDF_PART1_HTML)!;
    const tmpOut = path.join(outputDir, `tmp_${filename}`);
    await renderAnimatedEdfVideo({
      model,
      width: 1280,
      height: 720,
      fps: 24,
      duration: 21.9,
      fmt: 'mp4',
      quality: 'standard',
      outPath: tmpOut,
      audioFilePath: path.join(audioDir, audioOut.audio_id),
      audioFitMode: 'fit_pad_trim',
      audioVolume: 1.0,
    });
    fs.renameSync(tmpOut, outPath);

    const fsize = fs.statSync(outPath).size;
    return {
      success: true,
      filename,
      download_url: `/api/studio/download/${encodeURIComponent(filename)}`,
      preview_url: `/api/studio/media/${encodeURIComponent(filename)}`,
      audio_id: audioOut.audio_id,
      audio_url: audioOut.preview_url,
      file_size: fsize,
      width: 1280,
      height: 720,
      fps: 24,
      duration_seconds: 21.9,
      format: 'mp4',
      has_audio: true,
      voice_name: 'Charon',
      auto_audio_type: 'voice_and_music',
      voice_script: EDF_PART1_NARRATION_SCRIPT,
      html: EDF_PART1_HTML,
    };
  })();

  try {
    return await _readyEdfDemoPromise;
  } finally {
    _readyEdfDemoPromise = null;
  }
}

export async function ensureReadyEdfPart2Video(
  outputDir: string,
  audioDir: string
): Promise<Record<string, unknown>> {
  const filename = 'edf_part2_after_solution_hd_youtube.mp4';
  const fixedAudioId = 'aud_edf_part2_calm_music.wav';
  const outPath = path.join(outputDir, filename);
  const audioPath = path.join(audioDir, fixedAudioId);

  if (fs.existsSync(outPath) && fs.statSync(outPath).size > 50000 && fs.existsSync(audioPath)) {
    const fsize = fs.statSync(outPath).size;
    return {
      success: true,
      part: 2,
      filename,
      download_url: `/api/studio/download/${encodeURIComponent(filename)}`,
      preview_url: `/api/studio/media/${encodeURIComponent(filename)}`,
      audio_id: fixedAudioId,
      audio_url: `/api/studio/audio/${encodeURIComponent(fixedAudioId)}`,
      file_size: fsize,
      width: 1280,
      height: 720,
      fps: 30,
      duration_seconds: 25,
      format: 'mp4',
      youtube_ready: true,
      has_audio: true,
      voice_name: 'موسيقى هادئة بدون صوت بشري',
      auto_audio_type: 'music_only',
      voice_script: '',
      html: EDF_PART2_HTML,
    };
  }

  if (_readyEdfPart2Promise) {
    return _readyEdfPart2Promise;
  }

  _readyEdfPart2Promise = (async () => {
    fs.mkdirSync(outputDir, { recursive: true });
    fs.mkdirSync(audioDir, { recursive: true });

    const audioOut = await generateStudioAudioPreview({
      audioDir,
      html: EDF_PART2_HTML,
      duration: 25,
      autoAudioType: 'music_only',
      voiceName: '',
      voiceScript: '',
      notes: 'موسيقى خلفية هادئة فقط بدون أي صوت رجالي',
      fixedAudioId,
    });

    const model = tryParseEdfScheduleData(EDF_PART2_HTML)!;
    const tmpOut = path.join(outputDir, `tmp_${filename}`);
    await renderAnimatedEdfVideo({
      model,
      width: 1280,
      height: 720,
      fps: 30,
      duration: 25,
      fmt: 'mp4',
      quality: 'high',
      youtubeHdProfile: true,
      outPath: tmpOut,
      audioFilePath: path.join(audioDir, audioOut.audio_id),
      audioFitMode: 'fit_pad_trim',
      audioVolume: 1.0,
    });
    fs.renameSync(tmpOut, outPath);

    const fsize = fs.statSync(outPath).size;
    return {
      success: true,
      part: 2,
      filename,
      download_url: `/api/studio/download/${encodeURIComponent(filename)}`,
      preview_url: `/api/studio/media/${encodeURIComponent(filename)}`,
      audio_id: audioOut.audio_id,
      audio_url: audioOut.preview_url,
      file_size: fsize,
      width: 1280,
      height: 720,
      fps: 30,
      duration_seconds: 25,
      format: 'mp4',
      youtube_ready: true,
      has_audio: true,
      voice_name: 'موسيقى هادئة بدون صوت بشري',
      auto_audio_type: 'music_only',
      voice_script: '',
      html: EDF_PART2_HTML,
    };
  })();

  try {
    return await _readyEdfPart2Promise;
  } finally {
    _readyEdfPart2Promise = null;
  }
}

export async function startHtmlToVideoRender(params: {
  outputDir: string;
  audioDir: string;
  html: string;
  filename: string;
  width: number;
  height: number;
  fps: number;
  duration: number;
  format: string;
  quality?: string;
  audioFilePath?: string;
  autoAudio?: boolean;
  autoAudioType?: string;
  voiceName?: string;
  voiceScript?: string;
  notes?: string;
  audioFitMode?: string;
  audioVolume?: number;
}): Promise<string> {
  fs.mkdirSync(params.outputDir, { recursive: true });
  const jobId = `vid_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
  videoJobs.set(jobId, {
    job_id: jobId,
    status: 'running',
    percent: 15,
    stage: 'جاري تحليل التصميم وتجهيز المحرك السريع...',
  });

  (async () => {
    const tmpDir = path.join(params.outputDir, `tmp_${jobId}`);
    fs.mkdirSync(tmpDir, { recursive: true });
    const t0 = Date.now();
    try {
      const rawW = Math.max(320, Math.min(3840, Number(params.width) || 1280));
      const rawH = Math.max(320, Math.min(3840, Number(params.height) || 720));
      const width = rawW & ~1;
      const height = rawH & ~1;

      const quality = ['draft', 'standard', 'high'].includes(String(params.quality || ''))
        ? String(params.quality)
        : 'standard';
      const edfModel = tryParseEdfScheduleData(params.html || '');
      const requestedFps = Math.min(60, Math.max(12, Number(params.fps) || (edfModel ? 24 : 30)));
      const fps = quality === 'draft' ? Math.min(requestedFps, 24) : requestedFps;
      const duration = Math.max(1, Math.min(120, Number(params.duration) || (edfModel ? edfModel.totalSec : 6)));
      const fmt = ['mp4', 'webm', 'mov', 'gif', 'png-sequence'].includes(params.format) ? params.format : 'mp4';

      const safePrefix = (params.filename || 'studio_video').replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, '_').slice(0, 40);

      if (fmt === 'png-sequence') {
        const pngPath = path.join(tmpDir, 'scene.png');
        let wordCount = 10;
        if (edfModel) {
          registerStudioCanvasFonts();
          const cvs = createCanvas(width, height);
          drawEdfFrame(cvs.getContext('2d'), width, height, duration * 0.9, edfModel, duration);
          fs.writeFileSync(pngPath, cvs.toBuffer('image/png'));
          wordCount = edfModel.jobs.length * 6;
        } else {
          ({ wordCount } = renderVideoScenePng({
            html: params.html || '',
            width,
            height,
            outPngPath: pngPath,
          }));
        }
        const zipName = `${safePrefix || 'studio_video'}_${Date.now()}.zip`;
        const zipPath = path.join(params.outputDir, zipName);
        const zip = new JSZip();
        zip.file('frame_0001.png', fs.readFileSync(pngPath));
        const zipBuf = await zip.generateAsync({ type: 'nodebuffer' });
        fs.writeFileSync(zipPath, zipBuf);
        const elapsed = Math.max(20, Date.now() - t0);
        videoJobs.set(jobId, {
          job_id: jobId,
          status: 'done',
          percent: 100,
          stage: 'اكتمل تصدير حزمة الإطارات!',
          filename: zipName,
          download_url: `/api/studio/download/${encodeURIComponent(zipName)}`,
          file_size: zipBuf.length,
          width,
          height,
          fps,
          duration_seconds: duration,
          format: fmt,
          has_audio: false,
          pipeline_metrics: buildPipelineMetrics({
            operation: 'تصدير إطارات PNG (.zip)',
            stages: [{ key: 'render', stage: '1. تجهيز الإطار', shortName: 'PNG', duration_ms: elapsed }],
            wordCount,
            itemsCount: 1,
            provider: 'Canvas Fast Renderer',
          }),
        });
        return;
      }

      // Resolve audio (uploaded/pregenerated OR on-demand neural speech / calm music)
      let resolvedAudioPath = params.audioFilePath && fs.existsSync(params.audioFilePath) ? params.audioFilePath : undefined;
      const autoType = params.autoAudioType || 'voice_and_music';
      if (!resolvedAudioPath && params.autoAudio && fmt !== 'gif') {
        videoJobs.set(jobId, {
          job_id: jobId,
          status: 'running',
          percent: 25,
          stage:
            autoType === 'music_only'
              ? 'جاري تجهيز الموسيقى الهادئة المتناغمة...'
              : 'جاري توليد التعليق الصوتي الأكاديمي المتزامن...',
        });
        const generated = await generateStudioAudioPreview({
          audioDir: params.audioDir,
          html: params.html || '',
          duration,
          autoAudioType: autoType,
          voiceName: autoType === 'music_only' ? '' : params.voiceName || 'Charon',
          voiceScript: autoType === 'music_only' ? '' : params.voiceScript || '',
          notes: params.notes || '',
        });
        const cand = path.join(params.audioDir, generated.audio_id);
        if (fs.existsSync(cand)) resolvedAudioPath = cand;
      }

      const outName = `${safePrefix || 'studio_video'}_${Date.now()}.${fmt}`;
      const outPath = path.join(params.outputDir, outName);
      const hasUploadedOrPregenAudio = Boolean(resolvedAudioPath && fs.existsSync(resolvedAudioPath) && fmt !== 'gif');
      const useInlineAutoAudio = !hasUploadedOrPregenAudio && Boolean(params.autoAudio) && fmt !== 'gif';
      const hasAudio = hasUploadedOrPregenAudio || useInlineAutoAudio;

      if (edfModel) {
        videoJobs.set(jobId, {
          job_id: jobId,
          status: 'running',
          percent: 32,
          stage: 'جاري تصيير فيديو محاكاة الجدولة المتحرك بالزمن الكامل...',
        });
        const prepMs = Math.max(10, Date.now() - t0);
        await renderAnimatedEdfVideo({
          model: edfModel,
          width,
          height,
          fps,
          duration,
          fmt,
          quality,
          outPath,
          audioFilePath: resolvedAudioPath,
          audioFitMode: params.audioFitMode,
          audioVolume: params.audioVolume,
          useInlineAutoAudio,
          onProgress: (pct, stage) => {
            videoJobs.set(jobId, { job_id: jobId, status: 'running', percent: pct, stage });
          },
        });
        const fsize = fs.existsSync(outPath) ? fs.statSync(outPath).size : 0;
        const elapsed = Math.max(30, Date.now() - t0);
        const encodeMs = Math.max(10, elapsed - prepMs);
        videoJobs.set(jobId, {
          job_id: jobId,
          status: 'done',
          percent: 100,
          stage: 'اكتمل تصيير الفيديو بنجاح!',
          filename: outName,
          download_url: `/api/studio/download/${encodeURIComponent(outName)}`,
          preview_url: `/api/studio/media/${encodeURIComponent(outName)}`,
          file_size: fsize,
          width,
          height,
          fps,
          duration_seconds: duration,
          format: fmt,
          has_audio: hasAudio,
          pipeline_metrics: buildPipelineMetrics({
            operation: `تصيير محاكاة HTML المتحركة (${fmt.toUpperCase()})`,
            stages: [
              { key: 'extract', stage: '1. تجهيز الصوت والمحاكاة', shortName: 'المشهد', duration_ms: prepMs },
              { key: 'render', stage: '2. تصيير الإطارات + FFmpeg', shortName: 'الترميز', duration_ms: encodeMs },
            ],
            wordCount: edfModel.jobs.length * 6,
            itemsCount: Math.round(duration * fps),
            provider: 'Canvas Animated + Neural Speech + FFmpeg',
          }),
        });
        return;
      }

      const pngPath = path.join(tmpDir, 'scene.png');
      const { wordCount } = renderVideoScenePng({
        html: params.html || '',
        width,
        height,
        outPngPath: pngPath,
      });
      const prepMs = Math.max(5, Date.now() - t0);

      videoJobs.set(jobId, {
        job_id: jobId,
        status: 'running',
        percent: 60,
        stage: 'جاري الترميز الفائق السرعة عبر FFmpeg...',
      });

      const args: string[] = [
        '-y',
        '-loop', '1',
        '-framerate', fmt === 'gif' ? '10' : '1',
        '-i', pngPath,
      ];

      if (hasUploadedOrPregenAudio && resolvedAudioPath) {
        if (params.audioFitMode === 'loop') {
          args.push('-stream_loop', '-1');
        }
        args.push('-i', resolvedAudioPath);
      } else if (useInlineAutoAudio) {
        args.push(
          '-f', 'lavfi', '-t', String(duration), '-i', 'sine=frequency=220:sample_rate=44100',
          '-f', 'lavfi', '-t', String(duration), '-i', 'sine=frequency=330:sample_rate=44100'
        );
      }

      args.push('-t', String(duration));

      if (fmt === 'gif') {
        args.push(
          '-vf',
          `fps=10,scale=${Math.min(width, 960)}:-1:flags=lanczos,split[s0][s1];[s0]palettegen[p];[s1][p]paletteuse`
        );
      } else if (fmt === 'webm') {
        args.push(
          '-c:v', 'libvpx-vp9',
          '-deadline', 'realtime',
          '-cpu-used', '8',
          '-row-mt', '1',
          '-b:v', '1M',
          '-pix_fmt', 'yuv420p',
          '-r', String(fps)
        );
      } else {
        const preset = quality === 'high' ? 'veryfast' : 'ultrafast';
        const crf = quality === 'draft' ? '28' : quality === 'high' ? '18' : '23';
        args.push(
          '-c:v', 'libx264',
          '-preset', preset,
          '-tune', 'stillimage',
          '-crf', crf,
          '-threads', '0',
          '-pix_fmt', 'yuv420p',
          '-r', String(fps),
          '-movflags', '+faststart'
        );
      }

      const vol = Math.max(0.1, Math.min(2.0, Number(params.audioVolume) || 1.0));
      if (hasUploadedOrPregenAudio) {
        args.push(
          '-map', '0:v:0',
          '-map', '1:a:0',
          '-filter:a', `volume=${vol}`,
          '-c:a', fmt === 'webm' ? 'libopus' : 'aac',
          '-b:a', '128k',
          '-shortest'
        );
      } else if (useInlineAutoAudio) {
        const fadeOutStart = Math.max(0.2, duration - 0.6);
        const effVol = (0.2 * vol).toFixed(2);
        args.push(
          '-filter_complex',
          `[1:a][2:a]amix=inputs=2:duration=shortest,afade=t=in:st=0:d=0.5,afade=t=out:st=${fadeOutStart}:d=0.6,volume=${effVol}[aout]`,
          '-map', '0:v:0',
          '-map', '[aout]',
          '-c:a', fmt === 'webm' ? 'libopus' : 'aac',
          '-b:a', '128k',
          '-shortest'
        );
      }

      args.push(outPath);
      await execFileAsync('ffmpeg', args, { timeout: 45000 });

      const fsize = fs.existsSync(outPath) ? fs.statSync(outPath).size : 0;
      const elapsed = Math.max(30, Date.now() - t0);
      const encodeMs = Math.max(10, elapsed - prepMs);
      const metrics = buildPipelineMetrics({
        operation: `تصيير HTML إلى فيديو (${fmt.toUpperCase()})`,
        stages: [
          { key: 'extract', stage: '1. تجهيز مشهد Canvas', shortName: 'المشهد', duration_ms: prepMs },
          { key: 'render', stage: '2. الترميز الفائق FFmpeg', shortName: 'الترميز', duration_ms: encodeMs },
        ],
        wordCount,
        itemsCount: Math.round(duration * fps),
        provider: 'Canvas + Neural Speech + FFmpeg Fast Pipeline',
      });

      videoJobs.set(jobId, {
        job_id: jobId,
        status: 'done',
        percent: 100,
        stage: 'اكتمل تصيير الفيديو بنجاح!',
        filename: outName,
        download_url: `/api/studio/download/${encodeURIComponent(outName)}`,
        preview_url: `/api/studio/media/${encodeURIComponent(outName)}`,
        file_size: fsize,
        width,
        height,
        fps,
        duration_seconds: duration,
        format: fmt,
        has_audio: hasAudio,
        pipeline_metrics: metrics,
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      videoJobs.set(jobId, {
        job_id: jobId,
        status: 'error',
        percent: 100,
        stage: 'تعذر تصيير الفيديو',
        error: msg,
      });
    } finally {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    }
  })();

  return jobId;
}

/* ============================================================================
 * محرك رفع وتفريغ وحقن قوالب PowerPoint (.pptx) المحلية المباشر (OOXML)
 * ============================================================================ */

export interface UploadedPdfTextBox {
  x: number; // fraction 0..1 of slide width
  y: number; // fraction 0..1 of slide height
  w: number;
  h: number;
}

export interface UploadedPptxSlideSummary {
  index: number;
  slide_number: number;
  path: string;
  title_preview: string;
  text_shapes_count: number;
  pic_count: number;
  graphic_count: number;
  has_title_ph: boolean;
  has_body_ph: boolean;
  role: 'cover' | 'content' | 'closing';
  title_box?: UploadedPdfTextBox;
  body_box?: UploadedPdfTextBox;
  title_color?: string;
  body_color?: string;
  clean_bg_path?: string;
}

export interface UploadedPptxTemplateMeta {
  template_id: string;
  name: string;
  filename: string;
  source_type?: 'pptx' | 'pdf';
  clean_pages_dir?: string;
  slide_count: number;
  width_emu: number;
  height_emu: number;
  width_in: number;
  height_in: number;
  aspect_ratio: string;
  colors: string[];
  fonts: string[];
  slides_summary: UploadedPptxSlideSummary[];
  recommended_content_slide_index: number;
  created_at: string;
}

const UPLOADED_PPTX_CACHE_DIR = path.join(process.cwd(), 'data', 'uploaded_pptx_templates');
const uploadedPptxMemoryCache = new Map<string, { meta: UploadedPptxTemplateMeta; buffer: Buffer }>();
const uploadedTemplateHashCache = new Map<string, string>();

function xmlEsc(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function getOrderedTemplateSlidePaths(
  zip: JSZip,
  presXml: string,
  presRelsXml: string
): string[] {
  const relMap = new Map<string, string>();
  if (presRelsXml) {
    const $rels = cheerio.load(presRelsXml, { xmlMode: true });
    $rels('Relationship').each((_i, el) => {
      const id = $rels(el).attr('Id') || '';
      const target = $rels(el).attr('Target') || '';
      if (id && target) {
        const cleanTarget = target.replace(/^\/+/, '');
        relMap.set(id, cleanTarget.startsWith('ppt/') ? cleanTarget : `ppt/${cleanTarget}`);
      }
    });
  }

  const ordered: string[] = [];
  if (presXml) {
    const $pres = cheerio.load(presXml, { xmlMode: true });
    $pres('p\\:sldId, sldId').each((_i, el) => {
      const rid = $pres(el).attr('r:id') || $pres(el).attr('id') || '';
      const mapped = relMap.get(rid);
      if (mapped && zip.files[mapped] && !ordered.includes(mapped)) {
        ordered.push(mapped);
      }
    });
  }

  if (ordered.length > 0) return ordered;

  return Object.keys(zip.files)
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
    .sort((a, b) => Number(a.match(/\d+/)?.[0] || 0) - Number(b.match(/\d+/)?.[0] || 0));
}

let _studioCanvasFontsRegistered = false;
function registerStudioCanvasFonts(): void {
  if (_studioCanvasFontsRegistered) return;
  _studioCanvasFontsRegistered = true;
  const fontCandidates: Array<[string, string]> = [
    ['/usr/share/fonts/truetype/noto/NotoKufiArabic-Regular.ttf', 'Noto Kufi Arabic'],
    ['/usr/share/fonts/truetype/noto/NotoKufiArabic-Bold.ttf', 'Noto Kufi Arabic Bold'],
    ['/usr/share/fonts/truetype/noto/NotoSansArabic-Bold.ttf', 'Noto Sans Arabic Bold'],
    ['/usr/share/fonts/truetype/noto/NotoNaskhArabic-Bold.ttf', 'Noto Naskh Arabic Bold'],
    ['/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf', 'DejaVu Sans'],
    ['/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf', 'DejaVu Sans Bold'],
    ['/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf', 'DejaVu Sans Mono'],
    ['/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf', 'DejaVu Sans Mono Bold'],
  ];
  for (const [fpath, alias] of fontCandidates) {
    try {
      if (fs.existsSync(fpath)) GlobalFonts.registerFromPath(fpath, alias);
    } catch {
      // ignore missing individual font
    }
  }
}

function clamp01(v: number, lo = 0.03, hi = 0.97): number {
  return Math.max(lo, Math.min(hi, v));
}

function hexLuma(hex: string): number {
  const clean = String(hex || '').replace('#', '');
  if (clean.length !== 6) return 128;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b;
}

function sampleRegionVisuals(
  ctx: ReturnType<ReturnType<typeof createCanvas>['getContext']>,
  imgW: number,
  imgH: number,
  box: UploadedPdfTextBox
): { luma: number; dominantAccent: string | null } {
  const rx = Math.max(0, Math.min(imgW - 1, Math.round(box.x * imgW)));
  const ry = Math.max(0, Math.min(imgH - 1, Math.round(box.y * imgH)));
  const rw = Math.max(8, Math.min(imgW - rx, Math.round(box.w * imgW)));
  const rh = Math.max(8, Math.min(imgH - ry, Math.round(box.h * imgH)));
  const data = ctx.getImageData(rx, ry, rw, rh).data;
  let sumLuma = 0;
  let count = 0;
  const step = Math.max(4, Math.floor((rw * rh) / 900)) * 4;
  for (let i = 0; i < data.length; i += step) {
    const r = data[i];
    const g = data[i + 1];
    const b = data[i + 2];
    sumLuma += 0.299 * r + 0.587 * g + 0.114 * b;
    count++;
  }
  const luma = count ? sumLuma / count : 240;

  const full = ctx.getImageData(0, 0, imgW, imgH).data;
  const colorCounts = new Map<string, number>();
  const fStep = Math.max(16, Math.floor((imgW * imgH) / 1400)) * 4;
  for (let i = 0; i < full.length; i += fStep) {
    const r = full[i];
    const g = full[i + 1];
    const b = full[i + 2];
    const maxC = Math.max(r, g, b);
    const minC = Math.min(r, g, b);
    const sat = maxC === 0 ? 0 : (maxC - minC) / maxC;
    if (sat < 0.25) continue;
    if (r > 240 && g > 240 && b > 240) continue;
    const qr = Math.round(r / 16) * 16;
    const qg = Math.round(g / 16) * 16;
    const qb = Math.round(b / 16) * 16;
    const hex = `#${[qr, qg, qb].map((n) => Math.min(255, n).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
    colorCounts.set(hex, (colorCounts.get(hex) || 0) + 1);
  }
  let dominantAccent: string | null = null;
  let bestC = 0;
  for (const [hex, cnt] of colorCounts.entries()) {
    if (cnt > bestC) {
      bestC = cnt;
      dominantAccent = hex;
    }
  }
  return { luma, dominantAccent };
}

export async function inspectUploadedPdfAsPptxTemplate(
  fileBuffer: Buffer,
  originalName: string
): Promise<UploadedPptxTemplateMeta> {
  const sha = createHash('sha256').update(fileBuffer).digest('hex');
  const cachedTplId = uploadedTemplateHashCache.get(`pdf:${sha}`);
  if (cachedTplId) {
    const cachedEntry = getUploadedPptxTemplate(cachedTplId);
    if (cachedEntry && (!cachedEntry.meta.clean_pages_dir || fs.existsSync(cachedEntry.meta.clean_pages_dir))) {
      return cachedEntry.meta;
    }
  }

  const baseName = path.basename(originalName || 'template.pdf', path.extname(originalName || '.pdf')).trim() || 'قالب_PDF';
  const templateId = `tpl_pptx_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
  const cleanDir = path.join(UPLOADED_PPTX_CACHE_DIR, `${templateId}_pages`);
  fs.mkdirSync(cleanDir, { recursive: true });
  const tmpPdfPath = path.join(cleanDir, '_source.pdf');
  fs.writeFileSync(tmpPdfPath, fileBuffer);

  let doc: Awaited<ReturnType<typeof getDocumentProxy>>;
  try {
    doc = await getDocumentProxy(new Uint8Array(fileBuffer), { verbosity: 0 });
  } catch {
    throw new Error('تعذرت قراءة ملف PDF — تأكد أن الملف صالح وغير محمي بكلمة مرور.');
  }

  const totalPages = Math.min(30, Math.max(1, doc.numPages || 1));
  const p1 = await doc.getPage(1);
  const vp1 = p1.getViewport({ scale: 1 });
  const ptW = Math.max(200, vp1.width || 960);
  const ptH = Math.max(150, vp1.height || 540);
  const ratio = ptW / Math.max(1, ptH);
  const widthIn = Math.abs(ratio - 16 / 9) < 0.15 ? 13.333 : Math.abs(ratio - 4 / 3) < 0.15 ? 10 : Math.min(14, Math.max(8, Math.round((ptW / 72) * 100) / 100));
  const heightIn = Math.round((widthIn / ratio) * 100) / 100;
  const widthEmu = Math.round(widthIn * 914400);
  const heightEmu = Math.round(heightIn * 914400);
  const aspectRatio = Math.abs(ratio - 16 / 9) < 0.15 ? '16:9' : Math.abs(ratio - 4 / 3) < 0.15 ? '4:3' : `${widthIn}x${heightIn}`;

  // Parallel Ghostscript clean JPEG background rendering + parallel PDF.js text-box analysis
  const targetDpi = Math.max(76, Math.min(104, Math.round(960 / Math.max(4, ptW / 72))));
  const gsPromise = execFileAsync('gs', [
    '-dSAFER',
    '-dBATCH',
    '-dNOPAUSE',
    '-dQUIET',
    '-dFILTERTEXT',
    '-sDEVICE=jpeg',
    '-dJPEGQ=84',
    `-r${targetDpi}`,
    '-dNumRenderingThreads=4',
    '-dBufferSpace=64000000',
    '-dFirstPage=1',
    `-dLastPage=${totalPages}`,
    `-sOutputFile=${path.join(cleanDir, 'page_%03d.jpg')}`,
    tmpPdfPath,
  ]);

  interface PageAnalysis {
    titlePreview: string;
    titleBox: UploadedPdfTextBox;
    bodyBox: UploadedPdfTextBox;
    textCount: number;
  }
  const pageAnalyses: PageAnalysis[] = new Array(totalPages);

  const analyzeOnePage = async (pNum: number): Promise<void> => {
    const pg = pNum === 1 ? p1 : await doc.getPage(pNum);
    const vp = pg.getViewport({ scale: 1 });
    const pw = Math.max(1, vp.width);
    const ph = Math.max(1, vp.height);
    const tc = await pg.getTextContent();
    const items = (tc.items as any[])
      .map((it) => {
        const str = String(it.str || '').trim();
        if (!str || /^[\d٠-٩]{1,2}$/.test(str)) return null;
        const tr = Array.isArray(it.transform) ? it.transform : [16, 0, 0, 16, 0, 0];
        const fontH = Math.max(8, Math.hypot(Number(tr[2] || 0), Number(tr[3] || 0)) || Number(tr[0] || 14));
        const x0 = Number(tr[4] || 0);
        const w = Math.max(6, Number(it.width || fontH * str.length * 0.45));
        const yTop = ph - Number(tr[5] || 0) - fontH;
        return { str, fontH, x: x0 / pw, y: yTop / ph, x2: (x0 + w) / pw, y2: (yTop + fontH * 1.35) / ph };
      })
      .filter((x): x is NonNullable<typeof x> => Boolean(x));

    const maxFont = items.reduce((mx, it) => Math.max(mx, it.fontH), 0);
    const titleThreshold = Math.max(18, maxFont * 0.72);
    const titleItems = items.filter((it) => it.fontH >= titleThreshold && it.y < 0.55);
    const bodyItems = items.filter((it) => !titleItems.includes(it) && it.y > 0.14 && it.y < 0.94);

    let titleBox: UploadedPdfTextBox =
      pNum === 1
        ? { x: 0.12, y: 0.12, w: 0.76, h: 0.22 }
        : { x: 0.08, y: 0.05, w: 0.84, h: 0.14 };
    if (titleItems.length > 0) {
      const tx1 = clamp01(Math.min(...titleItems.map((i) => i.x)) - 0.03, 0.04, 0.7);
      const ty1 = clamp01(Math.min(...titleItems.map((i) => i.y)) - 0.02, 0.03, 0.55);
      const tx2 = clamp01(Math.max(...titleItems.map((i) => i.x2)) + 0.03, tx1 + 0.3, 0.96);
      const ty2 = clamp01(Math.max(...titleItems.map((i) => i.y2)) + 0.02, ty1 + 0.1, 0.6);
      const spansHalf = tx1 > 0.46;
      titleBox = {
        x: spansHalf ? Math.max(0.51, tx1 - 0.04) : Math.min(tx1, 0.12),
        y: ty1,
        w: spansHalf ? Math.min(0.45, 0.96 - Math.max(0.51, tx1 - 0.04)) : Math.max(0.76, tx2 - Math.min(tx1, 0.12)),
        h: Math.max(0.12, Math.min(0.26, ty2 - ty1 + 0.02)),
      };
    }

    let bodyBox: UploadedPdfTextBox =
      pNum === 1
        ? { x: 0.2, y: 0.43, w: 0.6, h: 0.42 }
        : { x: 0.08, y: clamp01(titleBox.y + titleBox.h + 0.03, 0.18, 0.4), w: 0.84, h: 0.68 };
    if (bodyItems.length > 0) {
      const bx1 = clamp01(Math.min(...bodyItems.map((i) => i.x)) - 0.02, 0.04, 0.7);
      const by1 = clamp01(Math.min(...bodyItems.map((i) => i.y)) - 0.02, 0.18, 0.75);
      const bx2 = clamp01(Math.max(...bodyItems.map((i) => i.x2)) + 0.02, bx1 + 0.25, 0.96);
      const by2 = clamp01(Math.max(...bodyItems.map((i) => i.y2)) + 0.04, by1 + 0.22, 0.92);
      const isRightHalfOnly = bx1 >= 0.46;
      const isRightTwoThirds = !isRightHalfOnly && bx1 >= 0.28 && bx2 > 0.8;
      const finalX = isRightHalfOnly ? 0.52 : isRightTwoThirds ? 0.34 : 0.07;
      const finalW = isRightHalfOnly ? 0.43 : isRightTwoThirds ? 0.6 : 0.86;
      const finalY = Math.max(pNum === 1 ? 0.4 : titleBox.y + titleBox.h + 0.03, Math.min(by1, pNum === 1 ? 0.45 : 0.24));
      const finalH = Math.max(0.32, Math.min(0.92 - finalY, Math.max(0.58, by2 - finalY)));
      bodyBox = { x: finalX, y: finalY, w: finalW, h: finalH };
    }

    const previewRaw = (titleItems.length ? titleItems : items.slice(0, 6))
      .map((x) => x.str)
      .join(' ')
      .replace(/\s+/g, ' ')
      .trim();

    pageAnalyses[pNum - 1] = {
      titlePreview: previewRaw.slice(0, 60) || `صفحة ${pNum}`,
      titleBox,
      bodyBox,
      textCount: items.length,
    };
  };

  const pageAnalysisPromise = (async () => {
    const BATCH = 8;
    for (let s = 1; s <= totalPages; s += BATCH) {
      const e = Math.min(totalPages, s + BATCH - 1);
      const chunk = Array.from({ length: e - s + 1 }, (_v, k) => s + k);
      await Promise.all(chunk.map((n) => analyzeOnePage(n)));
    }
  })();

  await Promise.all([gsPromise, pageAnalysisPromise]);
  try { fs.unlinkSync(tmpPdfPath); } catch {}

  const colorsSet = new Set<string>();
  // Fast tiny 160x90 color sampling ONLY on up to 3 representative pages in parallel (~15ms)
  const sampleIndices = Array.from(new Set([0, totalPages > 1 ? 1 : 0, Math.min(2, totalPages - 1)]));
  const sampleResults = new Map<number, { titleColor: string; bodyColor: string }>();

  await Promise.all(
    sampleIndices.map(async (idx) => {
      const jpgPath = path.join(cleanDir, `page_${String(idx + 1).padStart(3, '0')}.jpg`);
      if (!fs.existsSync(jpgPath)) return;
      const pa = pageAnalyses[idx];
      try {
        const img = await loadImage(jpgPath);
        const sw = 160;
        const sh = 90;
        const cvs = createCanvas(sw, sh);
        const ctx = cvs.getContext('2d');
        ctx.drawImage(img, 0, 0, sw, sh);

        const titleSample = sampleRegionVisuals(ctx, sw, sh, pa.titleBox);
        const bodySample = sampleRegionVisuals(ctx, sw, sh, pa.bodyBox);
        if (titleSample.dominantAccent && colorsSet.size < 6) colorsSet.add(titleSample.dominantAccent);
        if (bodySample.dominantAccent && colorsSet.size < 6) colorsSet.add(bodySample.dominantAccent);

        const darkAccents = Array.from(colorsSet).filter((hx) => hexLuma(hx) < 145);
        const accentPrimary = (darkAccents[0] || '#0F766E').replace('#', '');
        const titleColor = titleSample.luma < 130 ? (idx === 0 ? 'FACC15' : 'FFFFFF') : (idx === 0 ? '0F172A' : accentPrimary);
        const bodyColor = bodySample.luma < 130 ? 'FFFFFF' : '0F172A';
        sampleResults.set(idx, { titleColor, bodyColor });
      } catch {
        // fallback defaults
      }
    })
  );

  const coverSampled = sampleResults.get(0) || { titleColor: 'FACC15', bodyColor: '0F172A' };
  const contentSampled = sampleResults.get(1) || sampleResults.get(2) || { titleColor: '0F766E', bodyColor: '0F172A' };

  const slidesSummary: UploadedPptxSlideSummary[] = [];
  for (let idx = 0; idx < totalPages; idx++) {
    const jpgName = `page_${String(idx + 1).padStart(3, '0')}.jpg`;
    const jpgPath = path.join(cleanDir, jpgName);
    const pa = pageAnalyses[idx];
    const pickedColors = sampleResults.get(idx) || (idx === 0 ? coverSampled : contentSampled);

    let role: 'cover' | 'content' | 'closing' = 'content';
    if (idx === 0) {
      role = 'cover';
    } else if (
      idx === totalPages - 1 &&
      totalPages >= 3 &&
      (/شكر|ختام|تواصل|انته|thank|end|contact/i.test(pa.titlePreview) || pa.textCount <= 3)
    ) {
      role = 'closing';
    }

    slidesSummary.push({
      index: idx,
      slide_number: idx + 1,
      path: `ppt/slides/slide${idx + 1}.xml`,
      title_preview: pa.titlePreview,
      text_shapes_count: 2,
      pic_count: 1,
      graphic_count: 0,
      has_title_ph: true,
      has_body_ph: true,
      role,
      title_box: pa.titleBox,
      body_box: pa.bodyBox,
      title_color: `#${pickedColors.titleColor}`,
      body_color: `#${pickedColors.bodyColor}`,
      clean_bg_path: jpgPath,
    });
  }

  let recIdx = totalPages > 1 ? 1 : 0;
  let bestScore = -999;
  for (let i = 1; i < slidesSummary.length; i++) {
    const s = slidesSummary[i];
    if (s.role === 'closing' && slidesSummary.length > 2) continue;
    let sc = (s.body_box?.w || 0.5) * 10;
    if ((s.body_box?.h || 0.4) > 0.55) sc += 3;
    if (sc > bestScore) {
      bestScore = sc;
      recIdx = i;
    }
  }

  const rawPalette = colorsSet.size ? Array.from(colorsSet) : ['#1E3A8A', '#0F766E', '#F59E0B'];
  const darkFirst = rawPalette.filter((hx) => hexLuma(hx) < 145);
  const brightRest = rawPalette.filter((hx) => hexLuma(hx) >= 145);
  const palette = [...darkFirst, ...brightRest].slice(0, 6);
  if (!darkFirst.length) palette.unshift('#1E3A8A');

  const meta: UploadedPptxTemplateMeta = {
    template_id: templateId,
    name: baseName,
    filename: originalName || `${baseName}.pdf`,
    source_type: 'pdf',
    clean_pages_dir: cleanDir,
    slide_count: totalPages,
    width_emu: widthEmu,
    height_emu: heightEmu,
    width_in: widthIn,
    height_in: heightIn,
    aspect_ratio: aspectRatio,
    colors: palette,
    fonts: ['Cairo'],
    slides_summary: slidesSummary,
    recommended_content_slide_index: recIdx,
    created_at: new Date().toISOString(),
  };

  // Skip building/zipping giant upfront .pptx during PDF inspect — built on-demand in ~80ms during export!
  fs.writeFileSync(path.join(UPLOADED_PPTX_CACHE_DIR, `${templateId}.json`), JSON.stringify(meta, null, 2), 'utf-8');
  uploadedPptxMemoryCache.set(templateId, { meta, buffer: Buffer.alloc(0) });
  if (uploadedTemplateHashCache.size >= 24) {
    const oldest = uploadedTemplateHashCache.keys().next().value;
    if (oldest) uploadedTemplateHashCache.delete(oldest);
  }
  uploadedTemplateHashCache.set(`pdf:${sha}`, templateId);

  return meta;
}

export async function inspectUploadedPptxTemplate(
  fileBuffer: Buffer,
  originalName: string
): Promise<UploadedPptxTemplateMeta> {
  const isPdf =
    fileBuffer.slice(0, 5).toString('ascii') === '%PDF-' ||
    /\.pdf$/i.test(originalName || '');
  if (isPdf) {
    return inspectUploadedPdfAsPptxTemplate(fileBuffer, originalName);
  }

  const sha = createHash('sha256').update(fileBuffer).digest('hex');
  const cachedTplId = uploadedTemplateHashCache.get(`pptx:${sha}`);
  if (cachedTplId) {
    const cachedEntry = getUploadedPptxTemplate(cachedTplId);
    if (cachedEntry) return cachedEntry.meta;
  }

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(fileBuffer);
  } catch {
    throw new Error('تعذرت قراءة الملف — تأكد أن الملف بصيغة PowerPoint (.pptx) أو PDF (.pdf) صالحة وغير تالفة.');
  }

  const presFile = zip.files['ppt/presentation.xml'];
  if (!presFile) {
    throw new Error('الملف المرفوع لا يحتوي على بنية عرض تقديمي صالحة (ppt/presentation.xml مفقود).');
  }

  const [presXml, presRelsXml, themeXml] = await Promise.all([
    presFile.async('string'),
    zip.files['ppt/_rels/presentation.xml.rels']
      ? zip.files['ppt/_rels/presentation.xml.rels'].async('string')
      : Promise.resolve(''),
    zip.files['ppt/theme/theme1.xml']
      ? zip.files['ppt/theme/theme1.xml'].async('string')
      : Promise.resolve(''),
  ]);

  const $pres = cheerio.load(presXml, { xmlMode: true });
  const sldSzEl = $pres('p\\:sldSz, sldSz').first();
  const widthEmu = Number(sldSzEl.attr('cx')) || 12192000;
  const heightEmu = Number(sldSzEl.attr('cy')) || 6858000;
  const widthIn = Math.round((widthEmu / 914400) * 100) / 100;
  const heightIn = Math.round((heightEmu / 914400) * 100) / 100;
  const ratio = widthIn / Math.max(0.1, heightIn);
  const aspectRatio = Math.abs(ratio - 16 / 9) < 0.15 ? '16:9' : Math.abs(ratio - 4 / 3) < 0.15 ? '4:3' : `${widthIn}x${heightIn}`;

  const colorsSet = new Set<string>();
  const fontsSet = new Set<string>();

  if (themeXml) {
    const $theme = cheerio.load(themeXml, { xmlMode: true });
    $theme('a\\:srgbClr, srgbClr').each((_i, el) => {
      const v = ($theme(el).attr('val') || '').trim();
      if (/^[0-9A-Fa-f]{6}$/.test(v) && v.toUpperCase() !== 'FFFFFF' && v.toUpperCase() !== '000000') {
        colorsSet.add(`#${v.toUpperCase()}`);
      }
    });
    $theme('a\\:latin, a\\:cs, latin, cs').each((_i, el) => {
      const tf = ($theme(el).attr('typeface') || '').trim();
      if (tf && !tf.startsWith('+')) fontsSet.add(tf);
    });
  }

  const slidePaths = getOrderedTemplateSlidePaths(zip, presXml, presRelsXml);
  if (slidePaths.length === 0) {
    throw new Error('لم يتم العثور على شرائح داخل ملف القالب المرفوع.');
  }

  // Read all slide XMLs in parallel
  const slideXmlList = await Promise.all(slidePaths.map((sPath) => zip.files[sPath].async('string')));

  const slidesSummary: UploadedPptxSlideSummary[] = [];
  for (let idx = 0; idx < slidePaths.length; idx++) {
    const sPath = slidePaths[idx];
    const sXml = slideXmlList[idx];
    const $s = cheerio.load(sXml, { xmlMode: true });

    $s('a\\:srgbClr, srgbClr').each((_i, el) => {
      const v = ($s(el).attr('val') || '').trim();
      if (/^[0-9A-Fa-f]{6}$/.test(v) && v.toUpperCase() !== 'FFFFFF' && v.toUpperCase() !== '000000') {
        if (colorsSet.size < 8) colorsSet.add(`#${v.toUpperCase()}`);
      }
    });
    $s('a\\:latin, a\\:cs, latin, cs').each((_i, el) => {
      const tf = ($s(el).attr('typeface') || '').trim();
      if (tf && !tf.startsWith('+') && fontsSet.size < 6) fontsSet.add(tf);
    });

    let titlePreview = '';
    let textShapesCount = 0;
    let hasTitlePh = false;
    let hasBodyPh = false;

    $s('p\\:spTree > p\\:sp, spTree > sp').each((_i, spEl) => {
      const $sp = $s(spEl);
      const phType = ($sp.find('p\\:ph, ph').first().attr('type') || '').toLowerCase();
      if (phType === 'title' || phType === 'ctrtitle') hasTitlePh = true;
      if (phType === 'body' || phType === 'obj' || phType === 'subtitle') hasBodyPh = true;

      const txt = $sp.find('a\\:t, t').text().replace(/\s+/g, ' ').trim();
      if (txt) {
        textShapesCount++;
        if (!titlePreview) titlePreview = txt.slice(0, 60);
      }
    });

    if (!titlePreview) {
      const anyTxt = $s('a\\:t, t').text().replace(/\s+/g, ' ').trim();
      if (anyTxt) titlePreview = anyTxt.slice(0, 60);
    }

    const picCount = $s('p\\:pic, pic').length;
    const graphicCount = $s('p\\:graphicFrame, graphicFrame').length;

    let role: 'cover' | 'content' | 'closing' = 'content';
    if (idx === 0) {
      role = 'cover';
    } else if (
      idx === slidePaths.length - 1 &&
      slidePaths.length >= 3 &&
      /شكر|ختام|تواصل|انته|thank|end|contact/i.test(titlePreview)
    ) {
      role = 'closing';
    }

    slidesSummary.push({
      index: idx,
      slide_number: idx + 1,
      path: sPath,
      title_preview: titlePreview || `شريحة ${idx + 1}`,
      text_shapes_count: textShapesCount,
      pic_count: picCount,
      graphic_count: graphicCount,
      has_title_ph: hasTitlePh,
      has_body_ph: hasBodyPh,
      role,
    });
  }

  let recIdx = slidePaths.length > 1 ? 1 : 0;
  let bestScore = -999;
  for (let i = 1; i < slidesSummary.length; i++) {
    const s = slidesSummary[i];
    if (s.role === 'closing' && slidesSummary.length > 2) continue;
    let sc = 0;
    if (s.has_title_ph) sc += 4;
    if (s.has_body_ph) sc += 4;
    if (s.text_shapes_count >= 2) sc += 3;
    else if (s.text_shapes_count === 1) sc += 1;
    sc -= s.graphic_count * 2;
    if (sc > bestScore) {
      bestScore = sc;
      recIdx = i;
    }
  }

  const baseName = path.basename(originalName || 'template.pptx', path.extname(originalName || '.pptx')).trim() || 'قالب_مرفوع';
  const templateId = `tpl_pptx_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;

  const meta: UploadedPptxTemplateMeta = {
    template_id: templateId,
    name: baseName,
    filename: originalName || `${baseName}.pptx`,
    slide_count: slidePaths.length,
    width_emu: widthEmu,
    height_emu: heightEmu,
    width_in: widthIn,
    height_in: heightIn,
    aspect_ratio: aspectRatio,
    colors: colorsSet.size ? Array.from(colorsSet).slice(0, 6) : ['#1E3A8A', '#008B94', '#F59E0B'],
    fonts: fontsSet.size ? Array.from(fontsSet) : ['Cairo'],
    slides_summary: slidesSummary,
    recommended_content_slide_index: recIdx,
    created_at: new Date().toISOString(),
  };

  fs.mkdirSync(UPLOADED_PPTX_CACHE_DIR, { recursive: true });
  fs.writeFileSync(path.join(UPLOADED_PPTX_CACHE_DIR, `${templateId}.pptx`), fileBuffer);
  fs.writeFileSync(path.join(UPLOADED_PPTX_CACHE_DIR, `${templateId}.json`), JSON.stringify(meta, null, 2), 'utf-8');
  uploadedPptxMemoryCache.set(templateId, { meta, buffer: fileBuffer });
  if (uploadedTemplateHashCache.size >= 24) {
    const oldest = uploadedTemplateHashCache.keys().next().value;
    if (oldest) uploadedTemplateHashCache.delete(oldest);
  }
  uploadedTemplateHashCache.set(`pptx:${sha}`, templateId);

  return meta;
}

export function getUploadedPptxTemplate(
  templateId: string
): { meta: UploadedPptxTemplateMeta; buffer: Buffer } | null {
  const cleanId = String(templateId || '').replace(/[^a-zA-Z0-9_-]/g, '');
  if (!cleanId) return null;
  const cached = uploadedPptxMemoryCache.get(cleanId);
  if (cached) return cached;

  const pptxPath = path.join(UPLOADED_PPTX_CACHE_DIR, `${cleanId}.pptx`);
  const metaPath = path.join(UPLOADED_PPTX_CACHE_DIR, `${cleanId}.json`);
  if (fs.existsSync(metaPath)) {
    try {
      const meta = JSON.parse(fs.readFileSync(metaPath, 'utf-8')) as UploadedPptxTemplateMeta;
      if (meta.source_type === 'pdf') {
        const buffer = fs.existsSync(pptxPath) ? fs.readFileSync(pptxPath) : Buffer.alloc(0);
        uploadedPptxMemoryCache.set(cleanId, { meta, buffer });
        return { meta, buffer };
      }
      if (fs.existsSync(pptxPath)) {
        const buffer = fs.readFileSync(pptxPath);
        uploadedPptxMemoryCache.set(cleanId, { meta, buffer });
        return { meta, buffer };
      }
    } catch {
      return null;
    }
  }
  return null;
}

function pickShapeTextColorHex($: cheerio.CheerioAPI, $sp: cheerio.Cheerio<any>, fallbackHex: string): string {
  const srgb = $sp.find('a\\:rPr a\\:solidFill a\\:srgbClr, rPr solidFill srgbClr, a\\:defRPr a\\:solidFill a\\:srgbClr').first().attr('val');
  if (srgb && /^[0-9A-Fa-f]{6}$/.test(srgb)) return srgb.toUpperCase();
  const shapeFill = $sp.find('> p\\:spPr > a\\:solidFill > a\\:srgbClr, > spPr > solidFill > srgbClr').first().attr('val');
  if (shapeFill && /^[0-9A-Fa-f]{6}$/.test(shapeFill)) {
    const r = parseInt(shapeFill.slice(0, 2), 16);
    const g = parseInt(shapeFill.slice(2, 4), 16);
    const b = parseInt(shapeFill.slice(4, 6), 16);
    const luma = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    return luma < 0.5 ? 'FFFFFF' : '0F172A';
  }
  return fallbackHex;
}

function buildRtlParagraphXml(opts: {
  text: string;
  fontSizePt: number;
  fontFace: string;
  colorHex: string;
  bold?: boolean;
  align?: 'r' | 'ctr' | 'l';
  spaceAfterPts?: number;
}): string {
  const sz = Math.round(Math.max(9, Math.min(48, opts.fontSizePt)) * 100);
  const bAttr = opts.bold ? ' b="1"' : '';
  const align = opts.align || 'r';
  const spc = opts.spaceAfterPts != null ? `<a:spcAft><a:spcPts val="${Math.round(opts.spaceAfterPts * 100)}"/></a:spcAft>` : '';
  const ff = xmlEsc(opts.fontFace || 'Cairo');
  const col = opts.colorHex.replace('#', '').toUpperCase();
  return `<a:p><a:pPr algn="${align}" rtl="1">${spc}</a:pPr><a:r><a:rPr lang="ar-SA" sz="${sz}"${bAttr} dirty="0"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill><a:latin typeface="${ff}"/><a:ea typeface="${ff}"/><a:cs typeface="${ff}"/></a:rPr><a:t>${xmlEsc(opts.text)}</a:t></a:r></a:p>`;
}

function buildInjectedTextShapeXml(opts: {
  id: number;
  name: string;
  x: number;
  y: number;
  w: number;
  h: number;
  paragraphsXml: string;
  fillHex?: string;
  borderHex?: string;
}): string {
  const fillXml = opts.fillHex
    ? `<a:solidFill><a:srgbClr val="${opts.fillHex.replace('#', '')}"/></a:solidFill>`
    : '<a:noFill/>';
  const lineXml = opts.borderHex
    ? `<a:ln w="12700"><a:solidFill><a:srgbClr val="${opts.borderHex.replace('#', '')}"/></a:solidFill></a:ln>`
    : '<a:ln><a:noFill/></a:ln>';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${opts.id}" name="${xmlEsc(opts.name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(opts.x)}" y="${Math.round(opts.y)}"/><a:ext cx="${Math.round(opts.w)}" cy="${Math.round(opts.h)}"/></a:xfrm><a:prstGeom pr="roundRect"><a:avLst><a:gd name="adj" fmla="val 3000"/></a:avLst></a:prstGeom>${fillXml}${lineXml}</p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="1" lIns="91440" rIns="91440" tIns="68580" bIns="68580" anchor="t"/><a:lstStyle/>${opts.paragraphsXml}</p:txBody></p:sp>`;
}

function buildInjectedTableGraphicFrameXml(opts: {
  id: number;
  name: string;
  x: number;
  y: number;
  w: number;
  h: number;
  table: string[][];
  headerBgHex: string;
  fontFace: string;
}): string {
  const rows = opts.table.slice(0, 14);
  const colCount = Math.max(1, ...rows.map((r) => r.length));
  const colW = Math.max(457200, Math.floor(opts.w / colCount));
  const rowH = Math.max(274320, Math.min(548640, Math.floor(opts.h / Math.max(1, rows.length))));
  const hdrBg = opts.headerBgHex.replace('#', '').toUpperCase();
  const ff = xmlEsc(opts.fontFace || 'Cairo');
  const fontSz = rows.length > 8 ? 1000 : rows.length > 5 ? 1150 : 1300;

  const gridCols = Array.from({ length: colCount }, () => `<a:gridCol w="${colW}"/>`).join('');
  const rowsXml = rows
    .map((row, rIdx) => {
      const isHdr = rIdx === 0;
      const cellBg = isHdr ? hdrBg : rIdx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
      const cellFg = isHdr ? 'FFFFFF' : '0F172A';
      const cellsXml = Array.from({ length: colCount }, (_v, cIdx) => {
        const val = String(row[cIdx] ?? '').trim();
        return `<a:tc><a:txBody><a:bodyPr wrap="square" rtlCol="1"/><a:lstStyle/><a:p><a:pPr algn="ctr" rtl="1"/><a:r><a:rPr lang="ar-SA" sz="${fontSz}"${isHdr ? ' b="1"' : ''} dirty="0"><a:solidFill><a:srgbClr val="${cellFg}"/></a:solidFill><a:latin typeface="${ff}"/><a:ea typeface="${ff}"/><a:cs typeface="${ff}"/></a:rPr><a:t>${xmlEsc(val)}</a:t></a:r></a:p></a:txBody><a:tcPr anchor="ctr" marL="54864" marR="54864" marT="36576" marB="36576"><a:lnL w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnL><a:lnR w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnR><a:lnT w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnT><a:lnB w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnB><a:solidFill><a:srgbClr val="${cellBg}"/></a:solidFill></a:tcPr></a:tc>`;
      }).join('');
      return `<a:tr h="${rowH}">${cellsXml}</a:tr>`;
    })
    .join('');

  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${opts.id}" name="${xmlEsc(opts.name)}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${Math.round(opts.x)}" y="${Math.round(opts.y)}"/><a:ext cx="${Math.round(opts.w)}" cy="${Math.round(rowH * rows.length)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1" rtl="1"/><a:tblGrid>${gridCols}</a:tblGrid>${rowsXml}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}

async function buildPdfBackedTemplatePptx(params: {
  meta: UploadedPptxTemplateMeta;
  outputDir: string;
  slides: SlideItem[];
  coverData?: Record<string, string> | null;
  templateImages?: string[];
  fontName?: string;
  bodyFontSize?: number;
  filenamePrefix?: string;
  contentSlideIndex?: number;
}): Promise<{ filename: string; filePath: string; themeName: string; layout: string }> {
  const { meta } = params;
  fs.mkdirSync(params.outputDir, { recursive: true });
  const PptxCtor = (PptxGenJS as unknown as { default?: typeof PptxGenJS }).default || PptxGenJS;
  const pptx = new PptxCtor();
  const widthIn = meta.width_in || 13.333;
  const heightIn = meta.height_in || 7.5;
  pptx.defineLayout({ name: 'UPLOADED_PDF_DIRECT', width: widthIn, height: heightIn });
  pptx.layout = 'UPLOADED_PDF_DIRECT';
  pptx.rtlMode = true;

  const primaryHex = (meta.colors[0] || '#1E3A8A').replace('#', '');
  const fontFace = params.fontName && params.fontName !== 'auto' ? params.fontName : (meta.fonts[0] || 'Cairo');
  const bodySize = Math.max(11, Math.min(30, params.bodyFontSize || 17));
  const images = (params.templateImages || []).filter((img) => /^data:image\/(png|jpeg|jpg|webp|gif)/i.test(img));
  const cover = params.coverData || {};

  const targetSlides: SlideItem[] = params.slides.length
    ? params.slides
    : [{ title: params.filenamePrefix || meta.name, bullets: ['محتوى العرض التقديمي'], slide_type: 'title' }];

  const contentPool = meta.slides_summary
    .filter((s) => s.role !== 'cover' && s.role !== 'closing')
    .map((s) => s.index);
  if (contentPool.length === 0) {
    for (let k = (meta.slides_summary.length > 1 ? 1 : 0); k < meta.slides_summary.length; k++) {
      contentPool.push(k);
    }
  }
  const closingIdx = meta.slides_summary.find((s) => s.role === 'closing')?.index ?? -1;

  const pickSourceIdx = (targetIdx: number): number => {
    const sl = targetSlides[targetIdx];
    if (targetIdx === 0) return 0;
    if (
      targetIdx === targetSlides.length - 1 &&
      closingIdx >= 0 &&
      sl.slide_type === 'closing' &&
      !sl.table_data?.length &&
      (sl.bullets || []).length <= 4
    ) {
      return closingIdx;
    }
    const reqIdx = params.contentSlideIndex;
    if (reqIdx === -2 && contentPool.length > 0) {
      return contentPool[(targetIdx - 1) % contentPool.length];
    }
    if (typeof reqIdx === 'number' && reqIdx >= 0 && reqIdx < meta.slides_summary.length) {
      return reqIdx;
    }
    return Math.max(0, Math.min(meta.slides_summary.length - 1, meta.recommended_content_slide_index));
  };

  for (let i = 0; i < targetSlides.length; i++) {
    const slideData = targetSlides[i];
    const srcIdx = pickSourceIdx(i);
    const bgSummary = meta.slides_summary[srcIdx] || meta.slides_summary[0];
    const slide = pptx.addSlide();

    if (bgSummary?.clean_bg_path && fs.existsSync(bgSummary.clean_bg_path)) {
      slide.addImage({ path: bgSummary.clean_bg_path, x: 0, y: 0, w: widthIn, h: heightIn });
    } else {
      slide.background = { color: i === 0 ? primaryHex : 'FFFFFF' };
    }

    const isCover = i === 0;
    const tBox = bgSummary?.title_box || (isCover ? { x: 0.1, y: 0.24, w: 0.8, h: 0.2 } : { x: 0.08, y: 0.05, w: 0.84, h: 0.14 });
    const bBox = bgSummary?.body_box || (isCover ? { x: 0.15, y: 0.48, w: 0.7, h: 0.36 } : { x: 0.08, y: 0.23, w: 0.84, h: 0.68 });
    const tCol = (bgSummary?.title_color || (isCover ? '#FACC15' : `#${primaryHex}`)).replace('#', '');
    const bCol = (bgSummary?.body_color || '#0F172A').replace('#', '');

    const rawTitle = isCover ? (cover.title || slideData.title || meta.name) : (slideData.title || `شريحة ${i + 1}`);
    const titleSizePt =
      slideData.adjusted_title_font_pt ||
      (isCover ? (rawTitle.length > 48 ? 28 : 34) : (rawTitle.length > 56 ? 20 : 24));

    slide.addText(rawTitle, {
      x: tBox.x * widthIn,
      y: tBox.y * heightIn,
      w: tBox.w * widthIn,
      h: tBox.h * heightIn,
      fontFace,
      fontSize: titleSizePt,
      bold: true,
      color: tCol,
      align: isCover ? 'center' : 'right',
      valign: 'middle',
      rtlMode: true,
    });

    const hasTable = Array.isArray(slideData.table_data) && slideData.table_data.length > 0;
    const hasChart =
      slideData.slide_type === 'chart' &&
      Array.isArray(slideData.chart_labels) &&
      slideData.chart_labels.length > 0 &&
      ((Array.isArray(slideData.chart_series) && slideData.chart_series.length > 0) ||
        (Array.isArray(slideData.chart_values) && slideData.chart_values.length > 0));

    const bx = bBox.x * widthIn;
    const by = bBox.y * heightIn;
    const bw = Math.max(3, bBox.w * widthIn);
    const bh = Math.max(1.8, bBox.h * heightIn);

    if (hasChart && slideData.chart_labels) {
      const labels = slideData.chart_labels.slice(0, 10);
      const rawSeries =
        Array.isArray(slideData.chart_series) && slideData.chart_series.length > 0
          ? slideData.chart_series
          : [{ name: slideData.chart_title || 'القيم', values: slideData.chart_values || [] }];
      const chartData = rawSeries.map((sr, si) => ({
        name: String(sr.name || `السلسلة ${si + 1}`).slice(0, 32),
        labels,
        values: labels.map((_l, li) => {
          const v = Number(sr.values?.[li]);
          return Number.isFinite(v) ? v : 0;
        }),
      }));
      const cTypeKey = String(slideData.chart_type || 'bar').toLowerCase();
      const chartKind =
        cTypeKey === 'pie' ? pptx.ChartType.pie : cTypeKey === 'line' ? pptx.ChartType.line : pptx.ChartType.bar;
      slide.addChart(chartKind, chartData, {
        x: bx,
        y: by,
        w: bw,
        h: bh,
        title: slideData.chart_title || slideData.title || '',
        showTitle: Boolean(slideData.chart_title),
        titleFontFace: fontFace,
        titleFontSize: 13,
        catAxisLabelFontFace: fontFace,
        valAxisLabelFontFace: fontFace,
        legendFontFace: fontFace,
        chartColors: (meta.colors.length ? meta.colors : ['#1E3A8A', '#F59E0B', '#0EA5E9']).map((c) => c.replace('#', '')),
        showLegend: chartData.length > 1 || cTypeKey === 'pie',
        legendPos: 'b',
        showValue: cTypeKey !== 'line',
        showPercent: cTypeKey === 'pie',
      });
    } else if (hasTable && slideData.table_data) {
      const tableRowsData = slideData.table_data.slice(0, 12);
      const tblFontSize = tableRowsData.length > 8 ? 10 : 12;
      const rows = tableRowsData.map((row, rIdx) =>
        row.slice(0, 7).map((cell) => ({
          text: String(cell || ''),
          options: {
            fill: { color: rIdx === 0 ? primaryHex : rIdx % 2 === 0 ? 'F8FAFC' : 'FFFFFF' },
            color: rIdx === 0 ? 'FFFFFF' : '0F172A',
            bold: rIdx === 0,
            fontSize: tblFontSize,
            fontFace,
            align: 'right' as const,
            valign: 'middle' as const,
          },
        }))
      );
      slide.addTable(rows, { x: bx, y: by, w: bw, border: { type: 'solid', color: 'CBD5E1', pt: 1 } });
    } else {
      const bulletsList: string[] = [];
      if (isCover) {
        if (slideData.subtitle) bulletsList.push(slideData.subtitle);
        if (Array.isArray(slideData.cover_meta) && slideData.cover_meta.length) bulletsList.push(...slideData.cover_meta.slice(0, 4));
        if (cover.subtitle) bulletsList.push(cover.subtitle);
        if (cover.org) bulletsList.push(`الجهة: ${cover.org}`);
        if (cover.presenter) bulletsList.push(`إعداد: ${cover.presenter}`);
        if (cover.date) bulletsList.push(cover.date);
        if (!bulletsList.length && Array.isArray(slideData.bullets)) bulletsList.push(...slideData.bullets.slice(0, 4));
      } else if (Array.isArray(slideData.bullets) && slideData.bullets.length > 0) {
        bulletsList.push(...slideData.bullets.filter(Boolean).slice(0, 10));
      } else if (slideData.diagram?.nodes?.length) {
        for (const nd of slideData.diagram.nodes.slice(0, 8)) {
          if (nd?.label) bulletsList.push(nd.label);
        }
      }
      if (bulletsList.length > 0) {
        const totalChars = bulletsList.join(' ').length;
        const effFontPt =
          slideData.adjusted_body_font_pt ||
          (isCover
            ? 16
            : totalChars > 650 || bulletsList.length > 7
              ? Math.max(11, bodySize - 5)
              : totalChars > 400 || bulletsList.length > 5
                ? Math.max(13, bodySize - 3)
                : bodySize);
        const effSpacePt = slideData.adjusted_para_space_pt ?? (isCover ? 6 : 8);
        const runs: PptxGenJS.TextProps[] = bulletsList.map((line) => ({
          text: isCover ? line : `• ${line}`,
          options: {
            fontSize: effFontPt,
            fontFace,
            color: bCol,
            bold: isCover,
            breakLine: true,
            paraSpaceAfter: effSpacePt,
          },
        }));
        slide.addText(runs, {
          x: bx,
          y: by,
          w: bw,
          h: bh,
          align: isCover ? 'center' : 'right',
          valign: 'top',
          rtlMode: true,
        });
      }
    }

    const slideImgData = slideData.image_data || (i === 0 ? images[0] : images.length > 1 ? images[(i % (images.length - 1)) + 1] : '');
    if (slideImgData && /^data:image\/(png|jpeg|jpg|webp|gif);base64,/i.test(slideImgData)) {
      try {
        slide.addImage({
          data: slideImgData,
          x: widthIn * 0.05,
          y: heightIn * 0.65,
          w: widthIn * 0.22,
          h: heightIn * 0.28,
        });
      } catch {
        // ignore bad image
      }
    }
  }

  const safeBase = (params.filenamePrefix || meta.name || 'presentation')
    .replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 48) || 'presentation';
  const filename = `${safeBase}_${Date.now()}.pptx`;
  const filePath = path.join(params.outputDir, filename);
  await pptx.writeFile({ fileName: filePath, compression: false });

  return {
    filename,
    filePath,
    themeName: `قالب PDF مرفوع: ${meta.name}`,
    layout: 'uploaded_pdf_template',
  };
}

export async function buildPptxFromUploadedTemplate(params: {
  templateId: string;
  outputDir: string;
  slides: SlideItem[];
  coverData?: Record<string, string> | null;
  templateImages?: string[];
  fontName?: string;
  bodyFontSize?: number;
  filenamePrefix?: string;
  clearTemplateContent?: boolean;
  contentSlideIndex?: number;
}): Promise<{ filename: string; filePath: string; themeName: string; layout: string }> {
  const tplEntry = getUploadedPptxTemplate(params.templateId);
  if (!tplEntry) {
    throw new Error('لم يتم العثور على القالب المرفوع. يرجى إعادة رفع ملف القالب (.pptx) مرة أخرى.');
  }

  if (
    tplEntry.meta.source_type === 'pdf' &&
    tplEntry.meta.slides_summary.some((s) => s.clean_bg_path && fs.existsSync(s.clean_bg_path))
  ) {
    return buildPdfBackedTemplatePptx({
      meta: tplEntry.meta,
      outputDir: params.outputDir,
      slides: params.slides,
      coverData: params.coverData,
      templateImages: params.templateImages,
      fontName: params.fontName,
      bodyFontSize: params.bodyFontSize,
      filenamePrefix: params.filenamePrefix,
      contentSlideIndex: params.contentSlideIndex,
    });
  }

  fs.mkdirSync(params.outputDir, { recursive: true });
  const zip = await JSZip.loadAsync(tplEntry.buffer);

  const [presXml, presRelsXml, ctXml] = await Promise.all([
    zip.files['ppt/presentation.xml'].async('string'),
    zip.files['ppt/_rels/presentation.xml.rels']
      ? zip.files['ppt/_rels/presentation.xml.rels'].async('string')
      : Promise.resolve('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'),
    zip.files['[Content_Types].xml']
      ? zip.files['[Content_Types].xml'].async('string')
      : Promise.resolve('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>'),
  ]);

  const sourceSlidePaths = getOrderedTemplateSlidePaths(zip, presXml, presRelsXml);
  if (sourceSlidePaths.length === 0) {
    throw new Error('القالب المرفوع لا يحتوي على أي شرائح قابلة للاستخدام.');
  }

  const [sourceSlidesXml, sourceSlidesRels] = await Promise.all([
    Promise.all(sourceSlidePaths.map((sPath) => zip.files[sPath].async('string'))),
    Promise.all(
      sourceSlidePaths.map((sPath) => {
        const relsPath = sPath.replace('ppt/slides/', 'ppt/slides/_rels/') + '.rels';
        return zip.files[relsPath]
          ? zip.files[relsPath].async('string')
          : Promise.resolve('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
      })
    ),
  ]);

  const meta = tplEntry.meta;
  const cx = meta.width_emu || 12192000;
  const cy = meta.height_emu || 6858000;
  const primaryHex = (meta.colors[0] || '#1E3A8A').replace('#', '');
  const fontFace = params.fontName && params.fontName !== 'auto' ? params.fontName : (meta.fonts[0] || 'Cairo');
  const bodySize = Math.max(11, Math.min(30, params.bodyFontSize || 17));
  const shouldClear = params.clearTemplateContent !== false;
  const images = (params.templateImages || []).filter((img) => /^data:image\/(png|jpeg|jpg|webp|gif)/i.test(img));
  const cover = params.coverData || {};

  const targetSlides: SlideItem[] = params.slides.length
    ? params.slides
    : [{ title: params.filenamePrefix || meta.name, bullets: ['محتوى العرض التقديمي'], slide_type: 'title' }];

  const contentPool = meta.slides_summary
    .filter((s) => s.role !== 'cover' && s.role !== 'closing')
    .map((s) => s.index);
  if (contentPool.length === 0) {
    for (let k = (sourceSlidePaths.length > 1 ? 1 : 0); k < sourceSlidePaths.length; k++) {
      contentPool.push(k);
    }
  }
  const closingIdx = meta.slides_summary.find((s) => s.role === 'closing')?.index ?? -1;

  const pickSourceIdx = (targetIdx: number): number => {
    const sl = targetSlides[targetIdx];
    if (targetIdx === 0) return 0;
    if (
      targetIdx === targetSlides.length - 1 &&
      closingIdx >= 0 &&
      sl.slide_type === 'closing' &&
      !sl.table_data?.length &&
      (sl.bullets || []).length <= 4
    ) {
      return closingIdx;
    }
    const reqIdx = params.contentSlideIndex;
    if (reqIdx === -2 && contentPool.length > 0) {
      return contentPool[(targetIdx - 1) % contentPool.length];
    }
    if (typeof reqIdx === 'number' && reqIdx >= 0 && reqIdx < sourceSlidePaths.length) {
      return reqIdx;
    }
    return Math.max(0, Math.min(sourceSlidePaths.length - 1, meta.recommended_content_slide_index));
  };

  // Remove old slide files and notesSlides from zip cleanly
  for (const key of Object.keys(zip.files)) {
    if (
      /^ppt\/slides\/slide\d+\.xml$/.test(key) ||
      /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/.test(key) ||
      /^ppt\/notesSlides\//.test(key)
    ) {
      zip.remove(key);
    }
  }

  let extraImgCounter = 1;
  let extraChartCounter = 1;
  const addedImageExtensions = new Set<string>();
  const addedChartPartNames: string[] = [];

  for (let i = 0; i < targetSlides.length; i++) {
    const slideData = targetSlides[i];
    const srcIdx = pickSourceIdx(i);
    const $s = cheerio.load(sourceSlidesXml[srcIdx], { xml: true });
    const $rels = cheerio.load(sourceSlidesRels[srcIdx], { xml: true });

    // Remove dangling notes/comments/chart rels from cloned slide rels
    $rels('Relationship').each((_ri, el) => {
      const t = ($rels(el).attr('Type') || '').toLowerCase();
      if (t.endsWith('/notesslide') || t.endsWith('/comments') || t.endsWith('/chart')) {
        $rels(el).remove();
      }
    });

    const $spTree = $s('p\\:spTree, spTree').first();
    let maxShapeId = 10;
    $spTree.find('p\\:cNvPr, cNvPr').each((_idx, el) => {
      const idNum = Number($s(el).attr('id') || 0);
      if (idNum > maxShapeId) maxShapeId = idNum;
    });

    let titleShape: cheerio.Cheerio<any> | null = null;
    let bodyShape: cheerio.Cheerio<any> | null = null;

    if (shouldClear) {
      // Remove old sample tables, charts, diagrams
      $spTree.find('> p\\:graphicFrame, > graphicFrame').remove();

      // Clear text inside any grouped shapes so old sample labels do not leak
      $spTree.find('> p\\:grpSp, > grpSp').each((_gi, grpEl) => {
        const $grp = $s(grpEl);
        const grpTxt = $grp.find('a\\:t, t').text().trim();
        if (grpTxt) {
          $grp.find('p\\:txBody, txBody').each((_ti, txEl) => {
            $s(txEl).html('<a:bodyPr wrap="square" rtlCol="1"/><a:lstStyle/><a:p><a:endParaRPr lang="ar-SA"/></a:p>');
          });
        }
      });

      interface SpCandidate {
        el: cheerio.Cheerio<any>;
        phType: string;
        hasText: boolean;
        hasFill: boolean;
        x: number;
        y: number;
        w: number;
        h: number;
        maxSz: number;
      }

      const candidates: SpCandidate[] = [];
      $spTree.children().each((_ci, child) => {
        const tag = (child as unknown as { name?: string }).name || '';
        if (tag !== 'p:sp' && tag !== 'sp') return;
        const $sp = $s(child);
        const phType = ($sp.find('p\\:ph, ph').first().attr('type') || '').toLowerCase();
        if (phType === 'sldnum' || phType === 'dt' || phType === 'ftr') return;

        const txt = $sp.find('a\\:t, t').text().replace(/\s+/g, ' ').trim();
        const off = $sp.find('> p\\:spPr a\\:off, > spPr a\\:off, > p\\:spPr off').first();
        const ext = $sp.find('> p\\:spPr a\\:ext, > spPr a\\:ext, > p\\:spPr ext').first();
        const x = Number(off.attr('x')) || 0;
        const y = Number(off.attr('y')) || 0;
        const w = Number(ext.attr('cx')) || Math.round(cx * 0.75);
        const h = Number(ext.attr('cy')) || Math.round(cy * 0.18);
        const hasFill = $sp.find('> p\\:spPr > a\\:solidFill, > p\\:spPr > a\\:gradFill, > p\\:spPr > a\\:blipFill').length > 0;

        let maxSz = 1400;
        $sp.find('a\\:rPr, rPr').each((_ri, rEl) => {
          const sz = Number($s(rEl).attr('sz') || 0);
          if (sz > maxSz) maxSz = sz;
        });

        candidates.push({
          el: $sp,
          phType,
          hasText: txt.length > 0,
          hasFill,
          x,
          y,
          w,
          h,
          maxSz,
        });
      });

      const titlePhCand = candidates.find((c) => c.phType === 'title' || c.phType === 'ctrtitle');
      if (titlePhCand) {
        titleShape = titlePhCand.el;
      } else {
        const textCands = candidates
          .filter((c) => c.hasText)
          .sort((a, b) => (b.maxSz - a.maxSz) || (a.y - b.y));
        if (textCands.length > 0) titleShape = textCands[0].el;
      }

      const bodyPhCand = candidates.find(
        (c) =>
          c.el[0] !== titleShape?.[0] &&
          (c.phType === 'body' || c.phType === 'obj' || (i === 0 && c.phType === 'subtitle'))
      );
      if (bodyPhCand) {
        bodyShape = bodyPhCand.el;
      } else {
        const remTextCands = candidates
          .filter((c) => c.hasText && c.el[0] !== titleShape?.[0])
          .sort((a, b) => b.w * b.h - a.w * a.h);
        if (remTextCands.length > 0) bodyShape = remTextCands[0].el;
      }

      // Remove all other old text-bearing shapes or unused placeholders (preserve purely decorative shapes without text!)
      for (const c of candidates) {
        if (c.el[0] === titleShape?.[0] || c.el[0] === bodyShape?.[0]) continue;
        if (c.hasText || c.phType) {
          c.el.remove();
        }
      }
    }

    // Build Title & Body content for slide i
    const isCover = i === 0;
    const rawTitle = isCover ? (cover.title || slideData.title || meta.name) : (slideData.title || `شريحة ${i + 1}`);
    const titleSizePt =
      slideData.adjusted_title_font_pt ||
      (isCover ? (rawTitle.length > 48 ? 28 : 34) : (rawTitle.length > 56 ? 20 : 24));

    if (titleShape) {
      const tColor = pickShapeTextColorHex($s, titleShape, isCover ? '0F172A' : primaryHex);
      const $txBody = titleShape.find('p\\:txBody, txBody').first();
      const titlePara = buildRtlParagraphXml({
        text: rawTitle,
        fontSizePt: titleSizePt,
        fontFace,
        colorHex: tColor,
        bold: true,
        align: isCover ? 'ctr' : 'r',
        spaceAfterPts: 4,
      });
      if ($txBody.length) {
        $txBody.html(`<a:bodyPr wrap="square" rtlCol="1" anchor="ctr"/><a:lstStyle/>${titlePara}`);
      } else {
        titleShape.append(`<p:txBody><a:bodyPr wrap="square" rtlCol="1" anchor="ctr"/><a:lstStyle/>${titlePara}</p:txBody>`);
      }
      // Ensure reasonable width if title box was narrow
      const $tExt = titleShape.find('> p\\:spPr a\\:ext, > spPr a\\:ext').first();
      const $tOff = titleShape.find('> p\\:spPr a\\:off, > spPr a\\:off').first();
      if ($tExt.length && $tOff.length) {
        const curW = Number($tExt.attr('cx') || 0);
        if (curW > 0 && curW < cx * 0.45) {
          const newW = Math.round(cx * 0.84);
          $tOff.attr('x', String(Math.round((cx - newW) / 2)));
          $tExt.attr('cx', String(newW));
        }
      }
    } else {
      const wBox = Math.round(cx * 0.86);
      const xBox = Math.round((cx - wBox) / 2);
      const yBox = isCover ? Math.round(cy * 0.28) : Math.round(cy * 0.06);
      const hBox = isCover ? Math.round(cy * 0.2) : Math.round(cy * 0.14);
      $spTree.append(
        buildInjectedTextShapeXml({
          id: ++maxShapeId,
          name: `InjectedTitle_${i + 1}`,
          x: xBox,
          y: yBox,
          w: wBox,
          h: hBox,
          paragraphsXml: buildRtlParagraphXml({
            text: rawTitle,
            fontSizePt: titleSizePt,
            fontFace,
            colorHex: primaryHex,
            bold: true,
            align: isCover ? 'ctr' : 'r',
          }),
        })
      );
    }

    // Prepare body lines / diagram nodes / table_data / chart_data
    const hasTable = Array.isArray(slideData.table_data) && slideData.table_data.length > 0;
    const hasChart =
      slideData.slide_type === 'chart' &&
      Array.isArray(slideData.chart_labels) &&
      slideData.chart_labels.length > 0 &&
      ((Array.isArray(slideData.chart_series) && slideData.chart_series.length > 0) ||
        (Array.isArray(slideData.chart_values) && slideData.chart_values.length > 0));
    const bulletsList: string[] = [];
    if (isCover) {
      if (slideData.subtitle) bulletsList.push(slideData.subtitle);
      if (Array.isArray(slideData.cover_meta) && slideData.cover_meta.length) {
        bulletsList.push(...slideData.cover_meta.slice(0, 4));
      }
      if (cover.subtitle) bulletsList.push(cover.subtitle);
      if (cover.org) bulletsList.push(`الجهة: ${cover.org}`);
      if (cover.presenter) bulletsList.push(`إعداد: ${cover.presenter}`);
      if (cover.date) bulletsList.push(cover.date);
      if (!bulletsList.length && Array.isArray(slideData.bullets)) {
        bulletsList.push(...slideData.bullets.slice(0, 4));
      }
    } else if (Array.isArray(slideData.bullets) && slideData.bullets.length > 0) {
      bulletsList.push(...slideData.bullets.filter(Boolean).slice(0, 10));
    } else if (slideData.diagram && Array.isArray(slideData.diagram.nodes) && slideData.diagram.nodes.length > 0) {
      for (const nd of slideData.diagram.nodes.slice(0, 8)) {
        if (nd?.label) bulletsList.push(nd.label);
      }
    }

    if (hasChart && slideData.chart_labels) {
      if (bodyShape) {
        bodyShape.remove();
        bodyShape = null;
      }
      const chartIdx = extraChartCounter++;
      const chartFilename = `chart_tpl_${chartIdx}.xml`;
      const xlsxFilename = `Microsoft_Excel_Worksheet_tpl_${chartIdx}.xlsx`;
      const chartRid = `rIdTplChart${chartIdx}`;
      const series =
        Array.isArray(slideData.chart_series) && slideData.chart_series.length > 0
          ? slideData.chart_series
          : [{ name: slideData.chart_title || 'القيم', values: slideData.chart_values || [] }];

      const bundle = await buildNativeChartBundle({
        chartType: slideData.chart_type || 'bar',
        chartTitle: slideData.chart_title || slideData.title || '',
        labels: slideData.chart_labels,
        series,
        paletteHex: meta.colors.length ? meta.colors : ['#1E3A8A', '#F59E0B', '#0EA5E9'],
        fontFace,
      });

      const updatedRelsXml = bundle.chartRelsXml.replace(
        /Target="[^"]*\.xlsx"/i,
        `Target="../embeddings/${xlsxFilename}"`
      );
      zip.file(`ppt/charts/${chartFilename}`, bundle.chartXml);
      zip.file(`ppt/charts/_rels/${chartFilename}.rels`, updatedRelsXml);
      zip.file(`ppt/embeddings/${xlsxFilename}`, bundle.xlsxBuffer);
      addedChartPartNames.push(`/ppt/charts/${chartFilename}`);

      $rels('Relationships').append(
        `<Relationship Id="${chartRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/${chartFilename}"/>`
      );

      const chW = Math.round(cx * 0.86);
      const chX = Math.round((cx - chW) / 2);
      const chY = Math.round(cy * 0.23);
      const chH = Math.round(cy * 0.67);
      $spTree.append(
        `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${++maxShapeId}" name="EditableChart_${chartIdx}" descr=""/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${chX}" y="${chY}"/><a:ext cx="${chW}" cy="${chH}"/></p:xfrm><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="${chartRid}" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/></a:graphicData></a:graphic></p:graphicFrame>`
      );
    } else if (hasTable && slideData.table_data) {
      if (bodyShape) {
        bodyShape.remove();
        bodyShape = null;
      }
      const tblW = Math.round(cx * 0.88);
      const tblX = Math.round((cx - tblW) / 2);
      const tblY = Math.round(cy * 0.24);
      const tblH = Math.round(cy * 0.66);
      $spTree.append(
        buildInjectedTableGraphicFrameXml({
          id: ++maxShapeId,
          name: `InjectedTable_${i + 1}`,
          x: tblX,
          y: tblY,
          w: tblW,
          h: tblH,
          table: slideData.table_data,
          headerBgHex: primaryHex,
          fontFace,
        })
      );
    } else if (bulletsList.length > 0) {
      const totalChars = bulletsList.join(' ').length;
      const effFontPt =
        slideData.adjusted_body_font_pt ||
        (isCover
          ? 16
          : totalChars > 650 || bulletsList.length > 7
            ? Math.max(11, bodySize - 5)
            : totalChars > 400 || bulletsList.length > 5
              ? Math.max(13, bodySize - 3)
              : bodySize);
      const effSpacePt = slideData.adjusted_para_space_pt ?? (isCover ? 6 : 8);

      const bodyParasXml = bulletsList
        .map((line) =>
          buildRtlParagraphXml({
            text: isCover ? line : `• ${line}`,
            fontSizePt: effFontPt,
            fontFace,
            colorHex: bodyShape ? pickShapeTextColorHex($s, bodyShape, '0F172A') : '0F172A',
            bold: isCover,
            align: isCover ? 'ctr' : 'r',
            spaceAfterPts: effSpacePt,
          })
        )
        .join('');

      if (bodyShape) {
        const $bTx = bodyShape.find('p\\:txBody, txBody').first();
        if ($bTx.length) {
          $bTx.html(`<a:bodyPr wrap="square" rtlCol="1" anchor="t"><a:normAutofit/></a:bodyPr><a:lstStyle/>${bodyParasXml}`);
        } else {
          bodyShape.append(`<p:txBody><a:bodyPr wrap="square" rtlCol="1" anchor="t"><a:normAutofit/></a:bodyPr><a:lstStyle/>${bodyParasXml}</p:txBody>`);
        }
        // Expand body height safely if template sample box was tiny
        const $bOff = bodyShape.find('> p\\:spPr a\\:off, > spPr a\\:off').first();
        const $bExt = bodyShape.find('> p\\:spPr a\\:ext, > spPr a\\:ext').first();
        if ($bOff.length && $bExt.length) {
          const by = Number($bOff.attr('y') || Math.round(cy * 0.24));
          const bw = Number($bExt.attr('cx') || Math.round(cx * 0.84));
          const bh = Number($bExt.attr('cy') || 0);
          const minNeededH = Math.round(cy * (isCover ? 0.28 : 0.56));
          if (bh < minNeededH) {
            $bExt.attr('cy', String(Math.min(Math.round(cy * 0.92 - by), minNeededH)));
          }
          // Expand only genuinely tiny boxes; keep intentional split-layout boxes (>=34% width) intact
          if (bw < cx * 0.30) {
            const nw = Math.round(cx * 0.84);
            $bOff.attr('x', String(Math.round((cx - nw) / 2)));
            $bExt.attr('cx', String(nw));
          }
        }
      } else {
        const bW = Math.round(cx * 0.86);
        const bX = Math.round((cx - bW) / 2);
        const bY = isCover ? Math.round(cy * 0.52) : Math.round(cy * 0.23);
        const bH = isCover ? Math.round(cy * 0.34) : Math.round(cy * 0.68);
        $spTree.append(
          buildInjectedTextShapeXml({
            id: ++maxShapeId,
            name: `InjectedBody_${i + 1}`,
            x: bX,
            y: bY,
            w: bW,
            h: bH,
            paragraphsXml: bodyParasXml,
          })
        );
      }
    } else if (bodyShape) {
      const $bTx = bodyShape.find('p\\:txBody, txBody').first();
      if ($bTx.length) {
        $bTx.html('<a:bodyPr wrap="square" rtlCol="1"/><a:lstStyle/><a:p><a:endParaRPr lang="ar-SA"/></a:p>');
      }
    }

    // Optional uploaded image attachment on slide
    const slideImgData = slideData.image_data || (i === 0 ? images[0] : images.length > 1 ? images[(i % (images.length - 1)) + 1] : '');
    if (slideImgData && /^data:image\/(png|jpeg|jpg|webp|gif);base64,/i.test(slideImgData)) {
      const m = slideImgData.match(/^data:image\/([a-zA-Z0-9]+);base64,([\s\S]+)$/);
      if (m) {
        const ext = m[1].toLowerCase() === 'jpeg' ? 'jpg' : m[1].toLowerCase();
        const mediaName = `tpl_injected_img_${extraImgCounter++}.${ext}`;
        zip.file(`ppt/media/${mediaName}`, Buffer.from(m[2], 'base64'));
        addedImageExtensions.add(ext);
        const imgRid = `rIdTplImg${extraImgCounter}`;
        $rels('Relationships').append(
          `<Relationship Id="${imgRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/>`
        );
        const picW = Math.round(cx * 0.22);
        const picH = Math.round(cy * 0.28);
        const picX = Math.round(cx * 0.05);
        const picY = Math.round(cy * 0.65);
        $spTree.append(
          `<p:pic><p:nvPicPr><p:cNvPr id="${++maxShapeId}" name="InjectedPic_${extraImgCounter}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${imgRid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${picX}" y="${picY}"/><a:ext cx="${picW}" cy="${picH}"/></a:xfrm><a:prstGeom pr="roundRect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
        );
      }
    }

    zip.file(`ppt/slides/slide${i + 1}.xml`, $s.xml());
    zip.file(`ppt/slides/_rels/slide${i + 1}.xml.rels`, $rels.xml());
  }

  // Sync ppt/_rels/presentation.xml.rels & ppt/presentation.xml
  const $presRels = cheerio.load(presRelsXml, { xml: true });
  $presRels('Relationship').each((_ri, el) => {
    const t = ($presRels(el).attr('Type') || '').toLowerCase();
    if (t.endsWith('/slide') || t.endsWith('/notesslide')) {
      $presRels(el).remove();
    }
  });
  let maxRelNum = 100;
  $presRels('Relationship').each((_ri, el) => {
    const num = Number(($presRels(el).attr('Id') || '').replace(/\D+/g, ''));
    if (num >= maxRelNum) maxRelNum = num + 1;
  });

  const $pres = cheerio.load(presXml, { xml: true });
  let $sldIdLst = $pres('p\\:sldIdLst, sldIdLst').first();
  if (!$sldIdLst.length) {
    $pres('p\\:presentation, presentation').first().append('<p:sldIdLst/>');
    $sldIdLst = $pres('p\\:sldIdLst, sldIdLst').first();
  }
  $sldIdLst.empty();

  for (let i = 0; i < targetSlides.length; i++) {
    const rid = `rIdSlideGen${maxRelNum + i + 1}`;
    $presRels('Relationships').append(
      `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`
    );
    $sldIdLst.append(`<p:sldId id="${256 + i}" r:id="${rid}"/>`);
  }

  // Sync [Content_Types].xml
  const $ct = cheerio.load(ctXml, { xml: true });
  const existingOverrides = new Set<string>();
  $ct('Override').each((_ri, el) => {
    const pn = ($ct(el).attr('PartName') || '').toLowerCase();
    if (/^\/ppt\/slides\/slide\d+\.xml$/.test(pn) || /^\/ppt\/notesslides\//.test(pn)) {
      $ct(el).remove();
    } else if (pn) {
      existingOverrides.add(pn);
    }
  });
  for (let i = 0; i < targetSlides.length; i++) {
    $ct('Types').append(
      `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    );
  }
  for (const chartPartName of addedChartPartNames) {
    if (!existingOverrides.has(chartPartName.toLowerCase())) {
      $ct('Types').append(
        `<Override PartName="${chartPartName}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`
      );
      existingOverrides.add(chartPartName.toLowerCase());
    }
  }
  if (addedChartPartNames.length > 0 && $ct('Default[Extension="xlsx"]').length === 0) {
    $ct('Types').append(
      '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
    );
  }
  for (const ext of addedImageExtensions) {
    const hasDef = $ct(`Default[Extension="${ext}"]`).length > 0;
    if (!hasDef) {
      const mime = ext === 'png' ? 'image/png' : ext === 'gif' ? 'image/gif' : ext === 'webp' ? 'image/webp' : 'image/jpeg';
      $ct('Types').append(`<Default Extension="${ext}" ContentType="${mime}"/>`);
    }
  }

  zip.file('ppt/_rels/presentation.xml.rels', $presRels.xml());
  zip.file('ppt/presentation.xml', $pres.xml());
  zip.file('[Content_Types].xml', $ct.xml());

  const outBuf = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 1 },
  });
  const safeBase = (params.filenamePrefix || meta.name || 'presentation')
    .replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 48) || 'presentation';
  const filename = `${safeBase}_${Date.now()}.pptx`;
  const filePath = path.join(params.outputDir, filename);
  fs.writeFileSync(filePath, outBuf);

  return {
    filename,
    filePath,
    themeName: `قالب مرفوع: ${meta.name}`,
    layout: 'uploaded_pptx_template',
  };
}

/* ============================================================================
 * مُنشئ ملفات PDF بهيئة شرائح PowerPoint (16:9 Landscape + دعم العربية RTL)
 * ============================================================================ */

function wrapCanvasTextRtl(
  ctx: ReturnType<ReturnType<typeof createCanvas>['getContext']>,
  text: string,
  maxWidth: number
): string[] {
  const words = String(text || '').trim().split(/\s+/).filter(Boolean);
  if (!words.length) return [];
  const lines: string[] = [];
  let cur = words[0];
  for (let i = 1; i < words.length; i++) {
    const test = `${cur} ${words[i]}`;
    if (ctx.measureText(test).width <= maxWidth) {
      cur = test;
    } else {
      lines.push(cur);
      cur = words[i];
    }
  }
  lines.push(cur);
  return lines;
}

export async function buildSlidePdfFile(params: {
  outputDir: string;
  slides: SlideItem[];
  themeColor?: string;
  customTemplates?: StudioCanvaTemplate[];
  coverData?: Record<string, string> | null;
  uploadedTemplateId?: string;
  contentSlideIndex?: number;
  htmlTheme?: HtmlExtractedTheme | null;
  preserveHtmlTheme?: boolean;
  filenamePrefix?: string;
}): Promise<{ filename: string; filePath: string; numPages: number; themeName: string }> {
  registerStudioCanvasFonts();
  fs.mkdirSync(params.outputDir, { recursive: true });

  const uploadedEntry = params.uploadedTemplateId
    ? getUploadedPptxTemplate(params.uploadedTemplateId)
    : null;
  const meta = uploadedEntry?.meta || null;

  let c: ThemeColors = { ...CLASSIC_THEMES.blue };
  let themeName = (params.themeColor && CLASSIC_THEMES[params.themeColor]?.name) || CLASSIC_THEMES.blue.name;

  if (params.preserveHtmlTheme && params.htmlTheme) {
    c = { ...params.htmlTheme.colors };
    themeName = params.htmlTheme.name || 'تصميم HTML الأصلي';
  } else if (meta) {
    const primaryCol = meta.colors.find((hx) => hexLuma(hx) < 145) || '#1E3A8A';
    const secondaryCol = meta.colors.find((hx) => hx !== primaryCol && hexLuma(hx) < 170) || '#0F766E';
    const accentCol = meta.colors.find((hx) => hx !== primaryCol && hx !== secondaryCol) || '#F59E0B';
    c = {
      primary: primaryCol,
      secondary: secondaryCol,
      accent: accentCol,
      bg: '#FFFFFF',
      card_bg: '#F8FAFC',
      text_dark: '#0F172A',
      text_light: '#FFFFFF',
    };
    themeName = `${meta.source_type === 'pdf' ? 'قالب PDF مرفوع' : 'قالب مرفوع'}: ${meta.name}`;
  } else {
    const matchedTpl = (params.customTemplates || PRESENTATION_CANVA_TEMPLATES).find(
      (t) => t.id === params.themeColor
    );
    if (matchedTpl) {
      c = { ...matchedTpl.colors };
      themeName = matchedTpl.name;
    } else if (params.themeColor && CLASSIC_THEMES[params.themeColor]) {
      c = { ...CLASSIC_THEMES[params.themeColor] };
      themeName = CLASSIC_THEMES[params.themeColor].name;
    }
  }

  const ratio = meta ? meta.width_in / Math.max(0.1, meta.height_in) : 16 / 9;
  const cw = 1440;
  const ch = Math.max(600, Math.round(cw / ratio));

  const targetSlides: SlideItem[] = params.slides.length
    ? params.slides
    : [{ title: params.filenamePrefix || 'عرض تقديمي', bullets: ['محتوى العرض'], slide_type: 'title' }];

  const contentPool = meta
    ? meta.slides_summary.filter((s) => s.role !== 'cover' && s.role !== 'closing').map((s) => s.index)
    : [];
  const closingIdx = meta?.slides_summary.find((s) => s.role === 'closing')?.index ?? -1;

  const pickPdfBgIdx = (targetIdx: number): number => {
    if (!meta || !meta.slides_summary.length) return -1;
    if (targetIdx === 0) return 0;
    const sl = targetSlides[targetIdx];
    if (
      targetIdx === targetSlides.length - 1 &&
      closingIdx >= 0 &&
      sl.slide_type === 'closing' &&
      !sl.table_data?.length
    ) {
      return closingIdx;
    }
    const reqIdx = params.contentSlideIndex;
    if (reqIdx === -2 && contentPool.length > 0) {
      return contentPool[(targetIdx - 1) % contentPool.length];
    }
    if (typeof reqIdx === 'number' && reqIdx >= 0 && reqIdx < meta.slides_summary.length) {
      return reqIdx;
    }
    return Math.max(0, Math.min(meta.slides_summary.length - 1, meta.recommended_content_slide_index));
  };

  const pdfDoc = await PDFDocument.create();
  const pdfPageW = 960;
  const pdfPageH = Math.round((pdfPageW * ch) / cw);
  const cover = params.coverData || {};

  // Cache loaded background PNGs by path
  const bgImgCache = new Map<string, Awaited<ReturnType<typeof loadImage>>>();

  for (let i = 0; i < targetSlides.length; i++) {
    const sl = targetSlides[i];
    const isCover = i === 0;
    const cvs = createCanvas(cw, ch);
    const ctx = cvs.getContext('2d');

    const bgIdx = pickPdfBgIdx(i);
    const bgMeta = bgIdx >= 0 && meta ? meta.slides_summary[bgIdx] : null;
    const cleanBgPath = bgMeta?.clean_bg_path;

    let hasPhotoBg = false;
    if (cleanBgPath && fs.existsSync(cleanBgPath)) {
      let bgImg = bgImgCache.get(cleanBgPath);
      if (!bgImg) {
        bgImg = await loadImage(cleanBgPath);
        bgImgCache.set(cleanBgPath, bgImg);
      }
      ctx.drawImage(bgImg, 0, 0, cw, ch);
      hasPhotoBg = true;
    } else {
      // Draw sleek PowerPoint slide background matching theme colors
      if (isCover) {
        const grad = ctx.createLinearGradient(0, 0, cw, ch);
        grad.addColorStop(0, c.primary || '#1E3A8A');
        grad.addColorStop(1, c.secondary || '#0F766E');
        ctx.fillStyle = grad;
        ctx.fillRect(0, 0, cw, ch);
        // Subtle geometric accent card on cover
        ctx.fillStyle = 'rgba(255,255,255,0.08)';
        ctx.fillRect(cw * 0.06, ch * 0.14, cw * 0.88, ch * 0.72);
        ctx.fillStyle = c.accent || '#F59E0B';
        ctx.fillRect(cw * 0.06, ch * 0.14, cw * 0.88, 12);
      } else {
        ctx.fillStyle = c.bg || '#FFFFFF';
        ctx.fillRect(0, 0, cw, ch);
        // Top header bar
        ctx.fillStyle = c.primary || '#1E3A8A';
        ctx.fillRect(0, 0, cw, 16);
        // Header bottom divider
        ctx.fillStyle = '#E2E8F0';
        ctx.fillRect(cw * 0.06, ch * 0.19, cw * 0.88, 3);
        // Bottom accent strip
        ctx.fillStyle = c.accent || '#F59E0B';
        ctx.fillRect(0, ch - 8, cw, 8);
      }
    }

    const titleBox = bgMeta?.title_box || (isCover ? { x: 0.1, y: 0.24, w: 0.8, h: 0.2 } : { x: 0.07, y: 0.05, w: 0.86, h: 0.13 });
    const bodyBox = bgMeta?.body_box || (isCover ? { x: 0.14, y: 0.48, w: 0.72, h: 0.36 } : { x: 0.07, y: 0.23, w: 0.86, h: 0.68 });
    const titleColor = hasPhotoBg
      ? bgMeta?.title_color || (isCover ? '#FACC15' : c.primary)
      : isCover
        ? '#FFFFFF'
        : c.primary || '#1E3A8A';
    const bodyColor = hasPhotoBg
      ? bgMeta?.body_color || '#0F172A'
      : isCover
        ? '#F1F5F9'
        : c.text_dark || '#0F172A';

    // Draw Slide Title
    const rawTitle = isCover ? cover.title || sl.title || meta?.name || 'عرض تقديمي' : sl.title || `شريحة ${i + 1}`;
    const tFontSize = sl.adjusted_title_font_pt
      ? Math.round(sl.adjusted_title_font_pt * 1.45)
      : (isCover ? (rawTitle.length > 42 ? 40 : 48) : rawTitle.length > 52 ? 28 : 34);
    ctx.direction = 'rtl';
    ctx.font = `bold ${tFontSize}px "Noto Kufi Arabic Bold", "Noto Sans Arabic Bold", "DejaVu Sans Bold"`;
    ctx.fillStyle = titleColor;
    const tBoxW = Math.max(240, titleBox.w * cw - 20);
    const tLines = wrapCanvasTextRtl(ctx, rawTitle, tBoxW).slice(0, 3);
    const tLineH = tFontSize * 1.4;
    const tStartY = titleBox.y * ch + Math.max(tFontSize, (titleBox.h * ch - tLines.length * tLineH) / 2 + tFontSize * 0.75);
    ctx.textAlign = isCover ? 'center' : 'right';
    const tX = isCover ? (titleBox.x + titleBox.w / 2) * cw : (titleBox.x + titleBox.w) * cw - 12;
    tLines.forEach((ln, li) => {
      ctx.fillText(ln, tX, tStartY + li * tLineH);
    });

    // Draw Body Content (Chart, Table, or Bullets)
    const hasTable = Array.isArray(sl.table_data) && sl.table_data.length > 0;
    const hasChart =
      sl.slide_type === 'chart' &&
      Array.isArray(sl.chart_labels) &&
      sl.chart_labels.length > 0 &&
      ((Array.isArray(sl.chart_series) && sl.chart_series.length > 0) ||
        (Array.isArray(sl.chart_values) && sl.chart_values.length > 0));
    const bX = bodyBox.x * cw;
    const bY = bodyBox.y * ch;
    const bW = Math.max(240, bodyBox.w * cw);
    const bH = Math.max(160, bodyBox.h * ch);

    if (hasChart && sl.chart_labels) {
      const labels = sl.chart_labels.slice(0, 10);
      const vals = (sl.chart_series?.[0]?.values || sl.chart_values || []).slice(0, labels.length);
      const maxVal = Math.max(1, ...vals.map((v) => Math.abs(Number(v) || 0)));
      const plotX = bX + 60;
      const plotY = bY + 40;
      const plotW = Math.max(200, bW - 120);
      const plotH = Math.max(140, bH - 110);
      ctx.fillStyle = '#F8FAFC';
      ctx.fillRect(bX, bY, bW, bH);
      ctx.strokeStyle = '#E2E8F0';
      ctx.lineWidth = 2;
      ctx.strokeRect(bX, bY, bW, bH);
      const palette = [c.primary || '#1E3A8A', c.accent || '#F59E0B', c.secondary || '#0F766E', '#0EA5E9', '#10B981', '#8B5CF6'];
      const slotW = plotW / Math.max(1, labels.length);
      const barW = Math.min(72, slotW * 0.56);
      labels.forEach((lbl, li) => {
        const v = Number(vals[li]) || 0;
        const barH = Math.max(6, (Math.abs(v) / maxVal) * (plotH - 30));
        const bx = plotX + li * slotW + (slotW - barW) / 2;
        const by = plotY + plotH - barH;
        ctx.fillStyle = palette[li % palette.length];
        ctx.fillRect(bx, by, barW, barH);
        ctx.font = 'bold 16px "Noto Kufi Arabic Bold", "DejaVu Sans Bold"';
        ctx.fillStyle = '#0F172A';
        ctx.textAlign = 'center';
        ctx.fillText(String(v), bx + barW / 2, by - 8);
        ctx.font = '15px "Noto Kufi Arabic", "DejaVu Sans"';
        ctx.fillText(String(lbl).slice(0, 16), bx + barW / 2, plotY + plotH + 26, slotW - 6);
      });
    } else if (hasTable && sl.table_data) {
      const rows = sl.table_data.slice(0, 12);
      const colCnt = Math.max(1, ...rows.map((r) => r.length));
      const rowH = Math.min(62, Math.max(34, Math.floor(bH / Math.max(1, rows.length))));
      const colW = bW / colCnt;
      const tblFontSz = rows.length > 8 ? 16 : 20;
      for (let ri = 0; ri < rows.length; ri++) {
        const isHdr = ri === 0;
        const ry = bY + ri * rowH;
        for (let ci = 0; ci < colCnt; ci++) {
          // RTL visual order: column 0 on the right
          const rx = bX + (colCnt - 1 - ci) * colW;
          ctx.fillStyle = isHdr ? c.primary || '#1E3A8A' : ri % 2 === 1 ? '#F8FAFC' : '#FFFFFF';
          ctx.fillRect(rx, ry, colW, rowH);
          ctx.strokeStyle = '#CBD5E1';
          ctx.lineWidth = 1.5;
          ctx.strokeRect(rx, ry, colW, rowH);
          ctx.font = `${isHdr ? 'bold ' : ''}${tblFontSz}px "Noto Kufi Arabic Bold", "Noto Kufi Arabic", "DejaVu Sans"`;
          ctx.fillStyle = isHdr ? '#FFFFFF' : '#0F172A';
          ctx.textAlign = 'center';
          ctx.direction = 'rtl';
          const cellText = String(rows[ri][ci] ?? '').trim().slice(0, 46);
          ctx.fillText(cellText, rx + colW / 2, ry + rowH * 0.62, colW - 14);
        }
      }
    } else {
      const bodyLines: string[] = [];
      if (isCover) {
        if (sl.subtitle) bodyLines.push(sl.subtitle);
        if (Array.isArray(sl.cover_meta)) bodyLines.push(...sl.cover_meta.slice(0, 4));
        if (cover.subtitle) bodyLines.push(cover.subtitle);
        if (cover.org) bodyLines.push(`الجهة: ${cover.org}`);
        if (cover.presenter) bodyLines.push(`إعداد: ${cover.presenter}`);
        if (cover.date) bodyLines.push(cover.date);
        if (!bodyLines.length && Array.isArray(sl.bullets)) bodyLines.push(...sl.bullets.slice(0, 5));
      } else if (Array.isArray(sl.bullets) && sl.bullets.length > 0) {
        bodyLines.push(...sl.bullets.filter(Boolean).slice(0, 10));
      } else if (sl.diagram?.nodes?.length) {
        for (const nd of sl.diagram.nodes.slice(0, 8)) {
          if (nd?.label) bodyLines.push(nd.label);
        }
      }

      const totalChars = bodyLines.join(' ').length;
      const bFontSize = sl.adjusted_body_font_pt
        ? Math.max(17, Math.round(sl.adjusted_body_font_pt * 1.35))
        : (isCover ? 26 : totalChars > 600 || bodyLines.length > 7 ? 20 : totalChars > 350 || bodyLines.length > 5 ? 23 : 26);
      ctx.font = `${isCover ? 'bold ' : ''}${bFontSize}px "Noto Kufi Arabic Bold", "Noto Kufi Arabic", "DejaVu Sans"`;
      ctx.fillStyle = bodyColor;
      ctx.direction = 'rtl';
      ctx.textAlign = isCover ? 'center' : 'right';

      let curY = bY + bFontSize * 1.15;
      const lineStep = bFontSize * 1.55;
      const maxY = bY + bH;
      const anchorX = isCover ? bX + bW / 2 : bX + bW - 22;

      for (const item of bodyLines) {
        const prefix = isCover ? '' : '• ';
        const wrapped = wrapCanvasTextRtl(ctx, `${prefix}${item}`, Math.max(200, bW - 32));
        for (const wline of wrapped) {
          if (curY > maxY) break;
          ctx.fillText(wline, anchorX, curY);
          curY += lineStep;
        }
        curY += 6;
        if (curY > maxY) break;
      }
    }

    // Slide number badge on non-cover slides
    if (!isCover && !hasPhotoBg) {
      ctx.font = 'bold 16px "Noto Kufi Arabic Bold", "DejaVu Sans Bold"';
      ctx.fillStyle = '#64748B';
      ctx.textAlign = 'left';
      ctx.direction = 'ltr';
      ctx.fillText(`${i + 1} / ${targetSlides.length}`, 36, ch - 26);
    }

    const jpegBuf = cvs.toBuffer('image/jpeg', 84);
    const pdfImg = await pdfDoc.embedJpg(jpegBuf);
    const pdfPage = pdfDoc.addPage([pdfPageW, pdfPageH]);
    pdfPage.drawImage(pdfImg, { x: 0, y: 0, width: pdfPageW, height: pdfPageH });
  }

  const pdfBytes = await pdfDoc.save();
  const safeBase =
    (params.filenamePrefix || meta?.name || 'presentation')
      .replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 48) || 'presentation';
  const filename = `${safeBase}_slides_${Date.now()}.pdf`;
  const filePath = path.join(params.outputDir, filename);
  fs.writeFileSync(filePath, pdfBytes);

  return {
    filename,
    filePath,
    numPages: targetSlides.length,
    themeName,
  };
}

