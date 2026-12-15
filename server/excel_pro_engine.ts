import { createCanvas } from '@napi-rs/canvas';
import { GoogleGenAI } from '@google/genai';
import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';

export interface ExcelChartSpec {
  hasChart: boolean;
  chartType: 'bar' | 'line' | 'pie';
  title: string;
  labels: string[];
  series: Array<{ name: string; values: number[] }>;
}

export interface ExcelExtractionResult {
  sheetName: string;
  contentKind: 'table' | 'text' | 'chart' | 'mixed';
  hasHeader: boolean;
  rows: string[][];
  summaryNotes: string;
  chart?: ExcelChartSpec;
}

export interface ExcelImportSheet {
  name: string;
  rows: string[][];
  hasHeader: boolean;
  colWidths?: number[];
  merges?: Array<{ s: { r: number; c: number }; e: { r: number; c: number } }>;
}

export interface ExcelExportSheetInput {
  name: string;
  rows: string[][];
  hasHeader?: boolean;
  colWidths?: number[];
  merges?: Array<{ s: { r: number; c: number }; e: { r: number; c: number } }>;
  chart?: ExcelChartSpec | null;
  sourceImageBase64?: string | null;
  sourceImageMimeType?: string | null;
  includeSourceImage?: boolean;
}

function getExcelGeminiClient(): GoogleGenAI | null {
  const key = (process.env.GEMINI_API_KEY || '').trim();
  if (!key || key === 'MY_GEMINI_API_KEY') return null;
  return new GoogleGenAI({
    apiKey: key,
    httpOptions: { headers: { 'User-Agent': 'aistudio-build' }, timeout: 45000 },
  });
}

function sanitizeSheetName(rawName: string, usedNames: Set<string>, fallbackIndex: number): string {
  let clean = String(rawName || '')
    .replace(/[\\/?*[\]:]/g, '_')
    .replace(/^'+|'+$/g, '')
    .trim();
  if (!clean) clean = `ورقة_${fallbackIndex}`;
  if (clean.length > 31) clean = clean.slice(0, 31).trim();

  let candidate = clean;
  let suffix = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const tag = `_${suffix}`;
    candidate = `${clean.slice(0, Math.max(1, 31 - tag.length))}${tag}`;
    suffix++;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

function normalizeRowsMatrix(rawRows: unknown): string[][] {
  if (!Array.isArray(rawRows) || rawRows.length === 0) {
    return [['']];
  }
  let maxCols = 1;
  const rows: string[][] = rawRows.map((row) => {
    if (!Array.isArray(row)) {
      return [row === null || row === undefined ? '' : String(row)];
    }
    if (row.length > maxCols) maxCols = row.length;
    return row.map((cell) => (cell === null || cell === undefined ? '' : String(cell)));
  });
  return rows.map((row) => {
    const copy = [...row];
    while (copy.length < maxCols) copy.push('');
    return copy;
  });
}

const EXTRACTION_JSON_SCHEMA = {
  type: 'object',
  properties: {
    sheetName: {
      type: 'string',
      description: 'Short clear sheet name (under 25 chars, Arabic or English matching content).',
    },
    contentKind: {
      type: 'string',
      description: 'One of: table, text, chart, mixed',
    },
    hasHeader: {
      type: 'boolean',
      description: 'True if the first row contains column headers.',
    },
    rows: {
      type: 'array',
      description: '2D array of extracted spreadsheet rows and columns.',
      items: {
        type: 'array',
        items: { type: 'string' },
      },
    },
    summaryNotes: {
      type: 'string',
      description: 'Brief 1-sentence Arabic summary of extracted content.',
    },
    chart: {
      type: 'object',
      description: 'Structured chart specification if the input contains numeric chart or series data.',
      properties: {
        hasChart: { type: 'boolean' },
        chartType: { type: 'string', description: 'bar, line, or pie' },
        title: { type: 'string' },
        labels: { type: 'array', items: { type: 'string' } },
        series: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              name: { type: 'string' },
              values: { type: 'array', items: { type: 'number' } },
            },
            required: ['name', 'values'],
          },
        },
      },
      required: ['hasChart', 'chartType', 'title', 'labels', 'series'],
    },
  },
  required: ['sheetName', 'contentKind', 'hasHeader', 'rows', 'summaryNotes'],
};

async function runGeminiStructuredExtraction(
  input: Parameters<GoogleGenAI['interactions']['create']>[0]['input']
): Promise<ExcelExtractionResult> {
  const ai = getExcelGeminiClient();
  if (!ai) {
    throw new Error('مفتاح Gemini API غير مهيأ على الخادم. يرجى التحقق من إعدادات البيئة (Settings > Secrets).');
  }

  let lastError: unknown;
  let delayMs = 800;

  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      const interaction = await ai.interactions.create({
        model: 'gemini-4-hydrogen',
        input,
        system_instruction:
          'أنت خبير استخراج وهيكلة بيانات Excel محترف. استخرج البيانات بدقة تامة دون اختلاق أرقام أو صفوف. حافظ على الأصفار البادئة في أرقام الجوالات والهويات والرموز. عند وجود جدول أو فاتورة أو نص غير منسق أو رسم بياني، حوّل المحتوى إلى مصفوفة صفوف وأعمدة منظمة ومناسبة لملف إكسل، مع تعبئة حقل chart إذا تضمّن المحتوى رسماً بيانياً أو بيانات قابلة للتمثيل البياني.',
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: EXTRACTION_JSON_SCHEMA,
        },
      });

      const rawText = interaction.output_text?.trim();
      if (!rawText) {
        throw new Error('لم يُرجع النموذج استجابة نصية صالحة.');
      }
      const parsed = JSON.parse(rawText) as Partial<ExcelExtractionResult>;
      const rows = normalizeRowsMatrix(parsed.rows);
      const kind =
        parsed.contentKind === 'table' ||
        parsed.contentKind === 'text' ||
        parsed.contentKind === 'chart' ||
        parsed.contentKind === 'mixed'
          ? parsed.contentKind
          : 'table';

      let chart: ExcelChartSpec | undefined;
      if (
        parsed.chart &&
        parsed.chart.hasChart &&
        Array.isArray(parsed.chart.labels) &&
        parsed.chart.labels.length > 0 &&
        Array.isArray(parsed.chart.series) &&
        parsed.chart.series.length > 0
      ) {
        const cType =
          parsed.chart.chartType === 'line' || parsed.chart.chartType === 'pie'
            ? parsed.chart.chartType
            : 'bar';
        chart = {
          hasChart: true,
          chartType: cType,
          title: String(parsed.chart.title || parsed.sheetName || 'رسم بياني'),
          labels: parsed.chart.labels.map((l) => String(l)),
          series: parsed.chart.series.map((s) => ({
            name: String(s.name || 'السلسلة'),
            values: Array.isArray(s.values) ? s.values.map((v) => Number(v) || 0) : [],
          })),
        };
      }

      return {
        sheetName: String(parsed.sheetName || 'بيانات_مستخرجة').slice(0, 28),
        contentKind: kind,
        hasHeader: parsed.hasHeader !== false,
        rows,
        summaryNotes: String(parsed.summaryNotes || 'تم استخراج البيانات وهيكلة الجدول بنجاح.'),
        chart,
      };
    } catch (err) {
      lastError = err;
      const msg = err instanceof Error ? err.message : String(err);
      if (/400|401|403|PERMISSION_DENIED|API_KEY_INVALID/i.test(msg)) {
        break;
      }
      if (attempt < 2) {
        await new Promise((res) => setTimeout(res, delayMs));
        delayMs *= 2;
      }
    }
  }

  const errMsg = lastError instanceof Error ? lastError.message : String(lastError);
  throw new Error(`فشل تحليل البيانات عبر الذكاء الاصطناعي: ${errMsg}`);
}

export async function extractExcelFromImage(params: {
  imageBase64: string;
  mimeType?: string;
  hint?: string;
}): Promise<ExcelExtractionResult> {
  const cleanBase64 = String(params.imageBase64 || '').replace(/^data:[^;]+;base64,/, '').trim();
  if (!cleanBase64) {
    throw new Error('بيانات الصورة غير صالحة أو فارغة.');
  }
  const mimeType = String(params.mimeType || 'image/png').trim() || 'image/png';
  const hint = String(params.hint || '').trim();

  const promptText = [
    'حلّل هذه الصورة بدقة كاملة واستخرج جميع ما تحتويه إلى جدول Excel منظم (صفوف وأعمدة):',
    '1. إذا كانت الصورة جدولاً أو فاتورة أو كشف درجات أو قائمة: انسخ جميع العناوين والصفوف والأرقام بنفس اللغة وبأعلى دقة.',
    '2. إذا كانت الصورة نصاً عادياً أو بطاقة معلومات: نظّم البيانات في أعمدة وعناوين منطقية واضحة.',
    '3. إذا كانت الصورة تحتوي على رسم بياني (أعمدة، خطوط، دائري) أو شكل إحصائي: استخرج القيم والتسميات الدقيقة في جدول Excel، واملأ كائن chart بالكامل لتمثيله بيانياً.',
    hint ? `توجيه إضافي من المستخدم: ${hint}` : '',
  ]
    .filter(Boolean)
    .join('\n');

  return runGeminiStructuredExtraction([
    {
      type: 'image',
      mime_type: mimeType,
      data: cleanBase64,
    },
    {
      type: 'text',
      text: promptText,
    },
  ]);
}

export async function extractExcelFromText(params: { text: string; hint?: string }): Promise<ExcelExtractionResult> {
  const text = String(params.text || '').trim();
  if (!text) {
    throw new Error('يرجى إدخال نص لتحليله.');
  }
  const hint = String(params.hint || '').trim();

  const promptText = [
    'قم بتحليل النص التالي واستخراج جميع البيانات والمعلومات الواردة فيه إلى جدول Excel احترافي بأعمدة وصفوف متسقة:',
    '- اجعل الصف الأول عناوين أعمدة واضحة ومختصرة.',
    '- حافظ على القيم النصية والأصفار البادئة (مثل أرقام الهواتف والرموز) كما هي.',
    '- إذا تضمن النص سلاسل رقمية أو إحصائية مناسبة للرسم البياني، أدرج مواصفاتها في حقل chart.',
    hint ? `توجيه إضافي: ${hint}` : '',
    '',
    'النص:',
    text,
  ]
    .filter(Boolean)
    .join('\n');

  return runGeminiStructuredExtraction(promptText);
}

function formatExcelJsCellValue(rawVal: ExcelJS.CellValue): string {
  if (rawVal === null || rawVal === undefined) return '';
  if (rawVal instanceof Date) {
    return rawVal.toISOString().slice(0, 10);
  }
  if (typeof rawVal === 'object') {
    if ('formula' in rawVal && typeof rawVal.formula === 'string') {
      return `=${rawVal.formula}`;
    }
    if ('sharedFormula' in rawVal && 'result' in rawVal && rawVal.result !== undefined) {
      return String(rawVal.result);
    }
    if ('richText' in rawVal && Array.isArray(rawVal.richText)) {
      return rawVal.richText.map((t) => t.text || '').join('');
    }
    if ('text' in rawVal && typeof rawVal.text === 'string') {
      return rawVal.text;
    }
    if ('hyperlink' in rawVal && 'text' in rawVal) {
      return String(rawVal.text || rawVal.hyperlink || '');
    }
    if ('result' in rawVal && rawVal.result !== undefined) {
      return String(rawVal.result);
    }
    return '';
  }
  return String(rawVal);
}

export async function importExcelBuffer(params: {
  buffer: Buffer;
  filename: string;
}): Promise<{ fileName: string; sheets: ExcelImportSheet[] }> {
  const baseName = params.filename.replace(/\.[^/.]+$/, '') || 'ملف_بيانات';
  const ext = params.filename.toLowerCase().split('.').pop() || '';

  if (ext === 'xlsx') {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(params.buffer as unknown as ArrayBuffer);
    const sheets: ExcelImportSheet[] = [];

    wb.eachSheet((ws) => {
      const rowCount = Math.max(ws.rowCount || 0, 15);
      let colCount = Math.max(ws.columnCount || 0, 8);
      const grid: string[][] = [];

      for (let r = 1; r <= rowCount; r++) {
        const row = ws.getRow(r);
        const rowArr: string[] = [];
        const effectiveCols = Math.max(colCount, row.cellCount || 0);
        if (effectiveCols > colCount) colCount = effectiveCols;
        for (let c = 1; c <= colCount; c++) {
          rowArr.push(formatExcelJsCellValue(row.getCell(c).value));
        }
        grid.push(rowArr);
      }

      const normalized = grid.map((r) => {
        const copy = [...r];
        while (copy.length < colCount) copy.push('');
        return copy;
      });

      const colWidths: number[] = [];
      for (let c = 1; c <= colCount; c++) {
        const col = ws.getColumn(c);
        colWidths.push(col.width ? Math.round(col.width * 8.5) : 130);
      }

      const merges: Array<{ s: { r: number; c: number }; e: { r: number; c: number } }> = [];
      const modelMerges = (ws.model as { merges?: string[] })?.merges || [];
      for (const ref of modelMerges) {
        try {
          const decoded = XLSX.utils.decode_range(ref);
          merges.push({ s: decoded.s, e: decoded.e });
        } catch {
          // skip invalid merge ref
        }
      }

      sheets.push({
        name: ws.name,
        rows: normalized,
        hasHeader: true,
        colWidths,
        merges,
      });
    });

    if (sheets.length > 0) {
      return { fileName: baseName, sheets };
    }
  }

  // Fallback for .xls / .csv / edge .xlsx via SheetJS
  const wb = XLSX.read(params.buffer, { type: 'buffer', cellDates: true });
  const sheets: ExcelImportSheet[] = wb.SheetNames.map((sheetName) => {
    const ws = wb.Sheets[sheetName];
    const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '', raw: false });
    const rows = Math.max(aoa.length, 15);
    const maxCols = Math.max(
      8,
      aoa.reduce((acc, r) => Math.max(acc, Array.isArray(r) ? r.length : 0), 0)
    );
    const grid = Array.from({ length: rows }, (_, rIdx) => {
      const src = Array.isArray(aoa[rIdx]) ? aoa[rIdx] : [];
      return Array.from({ length: maxCols }, (_, cIdx) => {
        const val = src[cIdx];
        if (val instanceof Date) return val.toISOString().slice(0, 10);
        return val !== undefined && val !== null ? String(val) : '';
      });
    });

    // Preserve formulas from ws cells where present
    for (const addr of Object.keys(ws)) {
      if (addr.startsWith('!')) continue;
      const cell = ws[addr] as XLSX.CellObject | undefined;
      if (cell?.f) {
        const pos = XLSX.utils.decode_cell(addr);
        if (grid[pos.r] && pos.c < maxCols) {
          grid[pos.r][pos.c] = `=${cell.f}`;
        }
      }
    }

    const merges = Array.isArray(ws['!merges']) ? ws['!merges'] : [];
    return {
      name: sheetName,
      rows: grid,
      hasHeader: true,
      merges,
    };
  });

  return { fileName: baseName, sheets };
}

function shouldKeepAsString(val: string): boolean {
  const s = val.trim();
  if (!s) return true;
  // Keep leading zero numbers like "0551234567" or "0012" as strings
  if (/^0\d+$/.test(s)) return true;
  // Keep phone/ID patterns with dashes, spaces, plus, or >15 digits (Excel precision limit)
  if (/[+\-\s/]/.test(s)) return true;
  if (/^\d{13,}$/.test(s)) return true;
  return false;
}

function trimGridBounds(grid: string[][]): { rows: string[][]; colCount: number } {
  let maxRow = 0;
  let maxCol = 0;
  for (let r = 0; r < grid.length; r++) {
    const row = grid[r] || [];
    for (let c = 0; c < row.length; c++) {
      if (String(row[c] ?? '').trim() !== '') {
        if (r > maxRow) maxRow = r;
        if (c > maxCol) maxCol = c;
      }
    }
  }
  const rows: string[][] = [];
  for (let r = 0; r <= maxRow; r++) {
    const src = grid[r] || [];
    const slice: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      slice.push(src[c] !== undefined && src[c] !== null ? String(src[c]) : '');
    }
    rows.push(slice);
  }
  return { rows: rows.length ? rows : [['']], colCount: maxCol + 1 };
}

function renderChartPngBuffer(chart: ExcelChartSpec): Buffer {
  const width = 760;
  const height = 430;
  const canvas = createCanvas(width, height);
  const ctx = canvas.getContext('2d');

  // Clean crisp background
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, width, height);
  ctx.strokeStyle = '#E2E8F0';
  ctx.lineWidth = 2;
  ctx.strokeRect(1, 1, width - 2, height - 2);

  // Header band
  ctx.fillStyle = '#065F46';
  ctx.fillRect(0, 0, width, 54);
  ctx.fillStyle = '#FFFFFF';
  ctx.font = 'bold 20px sans-serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillText(chart.title || 'الرسم البياني المستخرج', width / 2, 27);

  const labels = chart.labels.slice(0, 14);
  const series = chart.series.slice(0, 4);
  const palette = ['#059669', '#0284C7', '#D97706', '#7C3AED', '#DC2626', '#0D9488'];

  if (chart.chartType === 'pie' && series[0]) {
    const vals = series[0].values.slice(0, labels.length).map((v) => Math.max(0, Number(v) || 0));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = 240;
    const cy = 235;
    const radius = 130;
    let angle = -Math.PI / 2;

    vals.forEach((v, idx) => {
      const sliceAngle = (v / total) * Math.PI * 2;
      ctx.beginPath();
      ctx.moveTo(cx, cy);
      ctx.arc(cx, cy, radius, angle, angle + sliceAngle);
      ctx.closePath();
      ctx.fillStyle = palette[idx % palette.length];
      ctx.fill();
      ctx.strokeStyle = '#FFFFFF';
      ctx.lineWidth = 2;
      ctx.stroke();
      angle += sliceAngle;
    });

    // Legend on right
    ctx.textAlign = 'left';
    ctx.font = '14px sans-serif';
    labels.forEach((lbl, idx) => {
      const y = 95 + idx * 28;
      if (y > height - 25) return;
      ctx.fillStyle = palette[idx % palette.length];
      ctx.fillRect(420, y - 8, 16, 16);
      ctx.fillStyle = '#1E293B';
      const pct = Math.round(((vals[idx] || 0) / total) * 100);
      ctx.fillText(`${lbl} (${vals[idx] ?? 0} - ${pct}%)`, 446, y);
    });
  } else {
    const padLeft = 72;
    const padRight = 32;
    const padTop = 95;
    const padBottom = 75;
    const plotW = width - padLeft - padRight;
    const plotH = height - padTop - padBottom;

    let maxVal = 0;
    for (const s of series) {
      for (let i = 0; i < labels.length; i++) {
        const v = Number(s.values[i]) || 0;
        if (v > maxVal) maxVal = v;
      }
    }
    if (maxVal <= 0) maxVal = 10;

    // Grid lines
    ctx.font = '12px sans-serif';
    ctx.textAlign = 'right';
    ctx.textBaseline = 'middle';
    for (let step = 0; step <= 4; step++) {
      const y = padTop + plotH - (step / 4) * plotH;
      const tick = Math.round((maxVal * step) / 4);
      ctx.strokeStyle = step === 0 ? '#94A3B8' : '#E2E8F0';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(padLeft, y);
      ctx.lineTo(padLeft + plotW, y);
      ctx.stroke();
      ctx.fillStyle = '#64748B';
      ctx.fillText(String(tick), padLeft - 8, y);
    }

    const groupW = plotW / Math.max(1, labels.length);

    if (chart.chartType === 'line') {
      series.forEach((s, sIdx) => {
        ctx.strokeStyle = palette[sIdx % palette.length];
        ctx.lineWidth = 3;
        ctx.beginPath();
        labels.forEach((_, i) => {
          const x = padLeft + groupW * i + groupW / 2;
          const v = Math.max(0, Number(s.values[i]) || 0);
          const y = padTop + plotH - (v / maxVal) * plotH;
          if (i === 0) ctx.moveTo(x, y);
          else ctx.lineTo(x, y);
        });
        ctx.stroke();

        labels.forEach((_, i) => {
          const x = padLeft + groupW * i + groupW / 2;
          const v = Math.max(0, Number(s.values[i]) || 0);
          const y = padTop + plotH - (v / maxVal) * plotH;
          ctx.fillStyle = '#FFFFFF';
          ctx.beginPath();
          ctx.arc(x, y, 5, 0, Math.PI * 2);
          ctx.fill();
          ctx.strokeStyle = palette[sIdx % palette.length];
          ctx.lineWidth = 2.5;
          ctx.stroke();
        });
      });
    } else {
      const barSpan = Math.min(groupW * 0.72, 68);
      const barW = Math.max(8, barSpan / Math.max(1, series.length));
      series.forEach((s, sIdx) => {
        labels.forEach((_, i) => {
          const v = Math.max(0, Number(s.values[i]) || 0);
          const barH = (v / maxVal) * plotH;
          const x = padLeft + groupW * i + (groupW - barW * series.length) / 2 + sIdx * barW;
          const y = padTop + plotH - barH;
          ctx.fillStyle = palette[sIdx % palette.length];
          ctx.fillRect(x, y, Math.max(4, barW - 2), barH);

          if (series.length <= 2 && labels.length <= 8) {
            ctx.fillStyle = '#0F172A';
            ctx.font = 'bold 11px sans-serif';
            ctx.textAlign = 'center';
            ctx.fillText(String(v), x + (barW - 2) / 2, Math.max(padTop + 8, y - 8));
          }
        });
      });
    }

    // X labels
    ctx.fillStyle = '#334155';
    ctx.font = '12px sans-serif';
    ctx.textAlign = 'center';
    labels.forEach((lbl, i) => {
      const x = padLeft + groupW * i + groupW / 2;
      const text = lbl.length > 14 ? `${lbl.slice(0, 12)}..` : lbl;
      ctx.fillText(text, x, padTop + plotH + 22);
    });

    // Series legend
    if (series.length > 0) {
      let lx = padLeft;
      ctx.textAlign = 'left';
      ctx.font = 'bold 12px sans-serif';
      series.forEach((s, idx) => {
        ctx.fillStyle = palette[idx % palette.length];
        ctx.fillRect(lx, 66, 12, 12);
        ctx.fillStyle = '#1E293B';
        ctx.fillText(s.name, lx + 18, 72);
        lx += Math.max(95, s.name.length * 8 + 36);
      });
    }
  }

  return canvas.toBuffer('image/png');
}

export async function buildStyledExcelBuffer(params: {
  fileName: string;
  sheets: ExcelExportSheetInput[];
}): Promise<{ buffer: Buffer; safeFileName: string }> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'إكسل برو الذكي';
  wb.created = new Date();
  const usedNames = new Set<string>();

  const sheetsInput = Array.isArray(params.sheets) && params.sheets.length > 0
    ? params.sheets
    : [{ name: 'ورقة1', rows: [['']], hasHeader: true }];

  sheetsInput.forEach((sheetInput, idx) => {
    const safeName = sanitizeSheetName(sheetInput.name, usedNames, idx + 1);
    const hasHeader = sheetInput.hasHeader !== false;
    const { rows, colCount } = trimGridBounds(sheetInput.rows || [['']]);

    const ws = wb.addWorksheet(safeName, {
      views: [
        {
          rightToLeft: true,
          ...(hasHeader && rows.length > 1 ? { state: 'frozen', ySplit: 1 } : {}),
        },
      ],
    });

    const colMaxLens: number[] = Array(colCount).fill(12);

    rows.forEach((rowArr, rIdx) => {
      const excelRow = ws.getRow(rIdx + 1);
      const isHeaderRow = hasHeader && rIdx === 0;
      excelRow.height = isHeaderRow ? 28 : 22;

      rowArr.forEach((rawStr, cIdx) => {
        const valStr = String(rawStr ?? '').trim();
        const cell = excelRow.getCell(cIdx + 1);

        if (valStr.startsWith('=') && valStr.length > 1) {
          cell.value = { formula: valStr.slice(1) };
        } else if (valStr !== '' && !shouldKeepAsString(valStr) && !Number.isNaN(Number(valStr))) {
          cell.value = Number(valStr);
        } else {
          cell.value = rawStr;
        }

        const displayLen = Math.min(48, Math.max(12, valStr.length + 5));
        if (displayLen > colMaxLens[cIdx]) colMaxLens[cIdx] = displayLen;

        if (isHeaderRow) {
          cell.font = { name: 'Tajawal', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF065F46' } };
          cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
          cell.border = {
            top: { style: 'thin', color: { argb: 'FF047857' } },
            left: { style: 'thin', color: { argb: 'FF047857' } },
            bottom: { style: 'medium', color: { argb: 'FF064E3B' } },
            right: { style: 'thin', color: { argb: 'FF047857' } },
          };
        } else {
          const isNumeric = typeof cell.value === 'number' || (typeof cell.value === 'object' && cell.value !== null && 'formula' in cell.value);
          cell.font = { name: 'Tajawal', size: 11, color: { argb: 'FF0F172A' } };
          if (rIdx % 2 === 1) {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
          }
          cell.alignment = {
            vertical: 'middle',
            horizontal: isNumeric ? 'center' : 'right',
            wrapText: true,
          };
          cell.border = {
            top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
            left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
            bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
            right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          };
        }
      });
    });

    for (let c = 0; c < colCount; c++) {
      const customPx = sheetInput.colWidths?.[c];
      const wch = customPx ? Math.max(10, Math.min(60, Math.round(customPx / 8.2))) : colMaxLens[c];
      ws.getColumn(c + 1).width = wch;
    }

    // Re-apply valid merges within row/col bounds
    if (Array.isArray(sheetInput.merges)) {
      for (const m of sheetInput.merges) {
        if (
          m?.s &&
          m?.e &&
          m.s.r >= 0 &&
          m.s.c >= 0 &&
          m.e.r < rows.length &&
          m.e.c < colCount &&
          (m.e.r > m.s.r || m.e.c > m.s.c)
        ) {
          try {
            ws.mergeCells(m.s.r + 1, m.s.c + 1, m.e.r + 1, m.e.c + 1);
          } catch {
            // ignore conflicting merge
          }
        }
      }
    }

    // Embed generated Chart PNG right beside the table if chart data exists
    let nextEmbedRow = 1;
    const anchorCol = Math.max(colCount + 1, 3);
    if (sheetInput.chart && sheetInput.chart.hasChart && sheetInput.chart.labels?.length > 0) {
      try {
        const chartPng = renderChartPngBuffer(sheetInput.chart);
        const imgId = wb.addImage({
          buffer: chartPng as unknown as ExcelJS.Buffer,
          extension: 'png',
        });
        ws.addImage(imgId, {
          tl: { col: anchorCol, row: nextEmbedRow - 1 },
          ext: { width: 520, height: 295 },
        });
        nextEmbedRow += 16;
      } catch {
        // non-fatal chart embed error
      }
    }

    // Embed uploaded source image beside or below chart if requested
    if (sheetInput.includeSourceImage && sheetInput.sourceImageBase64) {
      try {
        const cleanB64 = String(sheetInput.sourceImageBase64).replace(/^data:[^;]+;base64,/, '');
        const rawBuf = Buffer.from(cleanB64, 'base64');
        const mime = String(sheetInput.sourceImageMimeType || 'image/png').toLowerCase();
        const ext: 'png' | 'jpeg' | 'gif' = mime.includes('jpeg') || mime.includes('jpg') ? 'jpeg' : mime.includes('gif') ? 'gif' : 'png';
        const srcImgId = wb.addImage({
          buffer: rawBuf as unknown as ExcelJS.Buffer,
          extension: ext,
        });
        ws.addImage(srcImgId, {
          tl: { col: anchorCol, row: nextEmbedRow - 1 },
          ext: { width: 420, height: 280 },
        });
      } catch {
        // ignore invalid image buffer
      }
    }
  });

  const outArr = await wb.xlsx.writeBuffer();
  const safeFileName = (String(params.fileName || 'ملف_بيانات').replace(/[\\/?*<>|":]/g, '_').trim() || 'ملف_بيانات');
  return {
    buffer: Buffer.from(outArr),
    safeFileName,
  };
}
