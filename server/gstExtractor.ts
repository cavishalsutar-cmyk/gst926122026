import { GoogleGenAI } from '@google/genai';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import XLSX from 'xlsx';
import type {
  Drc03ActionItem,
  Gstr1OutwardBreakup,
  Gstr3bPaymentLine,
  Gstr3bTaxPaymentSummary,
  Gstr9RecoLine,
  Gstr9SystemSummary,
  Gstr9Table9Row,
  Gstr9WorkingRow,
  HsnSummaryItem,
  MonthlyGstRecord,
  ParsedSourceInfo,
  Table8aRegisterSummary,
  Table8BridgeRow,
  Table8CoreRow,
  Table8HeadAmounts,
  Table8ReconciliationReport,
  Table8WorkflowCheckItem,
  TaxBreakdown,
  TaxLiabilityComparisonMonth,
  TaxLiabilityComparisonSummary,
  TransactionMismatchItem,
  VarianceFlag,
  VarianceSeverity,
  VendorRecoSummaryItem,
} from '../src/types/gst.ts';
import { FY_2025_26_MONTHS } from '../src/types/gst.ts';

function round2(n: unknown): number {
  const num = parseNumeric(n);
  return Math.round(num * 100) / 100;
}

function emptyBreakdown(): TaxBreakdown {
  return { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
}

function addBreakdowns(a: TaxBreakdown, b: TaxBreakdown): TaxBreakdown {
  return {
    taxableValue: round2(a.taxableValue + b.taxableValue),
    igst: round2(a.igst + b.igst),
    cgst: round2(a.cgst + b.cgst),
    sgst: round2(a.sgst + b.sgst),
  };
}

function subtractBreakdowns(a: TaxBreakdown, b: TaxBreakdown): TaxBreakdown {
  return {
    taxableValue: round2(a.taxableValue - b.taxableValue),
    igst: round2(a.igst - b.igst),
    cgst: round2(a.cgst - b.cgst),
    sgst: round2(a.sgst - b.sgst),
  };
}

function emptyGstr1Breakup(): Gstr1OutwardBreakup {
  return {
    b2c: emptyBreakdown(),
    b2b: emptyBreakdown(),
    exports: emptyBreakdown(),
    sez: emptyBreakdown(),
    deemedExports: emptyBreakdown(),
    advances: emptyBreakdown(),
    creditNotes: emptyBreakdown(),
    debitNotes: emptyBreakdown(),
    amendmentsPlus: emptyBreakdown(),
    amendmentsMinus: emptyBreakdown(),
    exemptNil: emptyBreakdown(),
  };
}

function mergeGstr1Breakup(a: Gstr1OutwardBreakup, b: Gstr1OutwardBreakup): Gstr1OutwardBreakup {
  return {
    b2c: addBreakdowns(a.b2c, b.b2c),
    b2b: addBreakdowns(a.b2b, b.b2b),
    exports: addBreakdowns(a.exports, b.exports),
    sez: addBreakdowns(a.sez, b.sez),
    deemedExports: addBreakdowns(a.deemedExports, b.deemedExports),
    advances: addBreakdowns(a.advances, b.advances),
    creditNotes: addBreakdowns(a.creditNotes, b.creditNotes),
    debitNotes: addBreakdowns(a.debitNotes, b.debitNotes),
    amendmentsPlus: addBreakdowns(a.amendmentsPlus, b.amendmentsPlus),
    amendmentsMinus: addBreakdowns(a.amendmentsMinus, b.amendmentsMinus),
    exemptNil: addBreakdowns(a.exemptNil, b.exemptNil),
  };
}

function emptyPaymentLine(): Gstr3bPaymentLine {
  return { payable: 0, paidCash: 0, itcIgst: 0, itcCgst: 0, itcSgst: 0, totalPaid: 0 };
}

function emptyTaxPaymentSummary(): Gstr3bTaxPaymentSummary {
  return {
    igst: emptyPaymentLine(),
    cgst: emptyPaymentLine(),
    sgst: emptyPaymentLine(),
    cess: emptyPaymentLine(),
    interestPaidCash: 0,
    lateFeePaidCash: 0,
  };
}

function addPaymentLine(a: Gstr3bPaymentLine, b: Gstr3bPaymentLine): Gstr3bPaymentLine {
  return {
    payable: round2(a.payable + b.payable),
    paidCash: round2(a.paidCash + b.paidCash),
    itcIgst: round2(a.itcIgst + b.itcIgst),
    itcCgst: round2(a.itcCgst + b.itcCgst),
    itcSgst: round2(a.itcSgst + b.itcSgst),
    totalPaid: round2(a.totalPaid + b.totalPaid),
  };
}

function mergeTaxPaymentSummary(a: Gstr3bTaxPaymentSummary, b: Gstr3bTaxPaymentSummary): Gstr3bTaxPaymentSummary {
  return {
    igst: addPaymentLine(a.igst, b.igst),
    cgst: addPaymentLine(a.cgst, b.cgst),
    sgst: addPaymentLine(a.sgst, b.sgst),
    cess: addPaymentLine(a.cess, b.cess),
    interestPaidCash: round2(a.interestPaidCash + b.interestPaidCash),
    lateFeePaidCash: round2(a.lateFeePaidCash + b.lateFeePaidCash),
  };
}

function parseNumeric(val: unknown): number {
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : 0;
  }
  if (typeof val === 'string') {
    const trimmed = val.trim();
    if (!trimmed || trimmed === '-' || trimmed === '--') return 0;
    const isCr = /\bcr\.?$/i.test(trimmed);
    const isDr = /\bdr\.?$/i.test(trimmed);
    let cleaned = trimmed
      .replace(/(?:rs\.?|inr|₹)/gi, '')
      .replace(/\s*(?:dr|cr)\.?$/i, '')
      .replace(/[,\s]/g, '')
      .replace(/^\(([^)]+)\)$/, '-$1');
    const parsed = Number.parseFloat(cleaned);
    if (!Number.isFinite(parsed)) return 0;
    void isCr;
    void isDr;
    return parsed;
  }
  return 0;
}

function detectFileFormat(fileName: string, mimeType?: string): 'pdf' | 'spreadsheet' {
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.pdf') || mimeType === 'application/pdf') {
    return 'pdf';
  }
  if (
    lower.endsWith('.xlsx') ||
    lower.endsWith('.xls') ||
    lower.endsWith('.csv') ||
    mimeType?.includes('spreadsheet') ||
    mimeType?.includes('excel') ||
    mimeType?.includes('csv')
  ) {
    return 'spreadsheet';
  }
  throw new Error(
    `Unsupported file format for "${fileName}". Accepted formats are Excel (.xlsx, .xls), CSV (.csv), and PDF (.pdf).`,
  );
}

const MONTH_NAME_MAP: Record<string, number> = {
  jan: 1,
  january: 1,
  feb: 2,
  february: 2,
  mar: 3,
  march: 3,
  apr: 4,
  april: 4,
  may: 5,
  jun: 6,
  june: 6,
  jul: 7,
  july: 7,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  nov: 11,
  november: 11,
  dec: 12,
  december: 12,
};

interface FinancialYearRange {
  startYear: number;
  endYear: number;
}

const DEFAULT_FY_2025_26: FinancialYearRange = { startYear: 2025, endYear: 2026 };

function normalizeHeaderCell(val: unknown): string {
  return String(val ?? '')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function parseFinancialYear(text: string): FinancialYearRange | null {
  const s = text.replace(/\s+/g, ' ').trim();
  if (!s) return null;
  const match = s.match(/(?:fy\s*)?(20\d{2})\s*[-/]\s*(\d{2,4})\b/i) || s.match(/\bfy\s*(\d{2})\s*[-/]\s*(\d{2})\b/i);
  if (!match) return null;
  let startYear = Number(match[1]);
  if (startYear < 100) startYear += 2000;
  let endYear = Number(match[2]);
  if (endYear < 100) {
    endYear += Math.floor(startYear / 100) * 100;
  }
  if (endYear === startYear + 1 && startYear >= 2000 && startYear <= 2099) {
    return { startYear, endYear };
  }
  return null;
}

function resolveMonthWithFy(monthNum: number, fy: FinancialYearRange): string {
  const year = monthNum >= 4 ? fy.startYear : fy.endYear;
  return `${year}-${String(monthNum).padStart(2, '0')}`;
}

function fileNameExplicitlySays2025JanToMar(fileName?: string): boolean {
  if (!fileName) return false;
  return /(?:2025[-_/]?0[123]|0[123][-_ /]?2025|(?:jan|feb|mar)[a-z]*[-_/ ']*(?:20)?25\b)/i.test(fileName);
}

function extractMonthFromFileName(fileName?: string, defaultFy: FinancialYearRange = DEFAULT_FY_2025_26): string | null {
  if (!fileName) return null;
  const base = fileName.replace(/\.[^.]+$/, '');
  const cleaned = base.replace(/[_]+/g, ' ');
  const fyInName = parseFinancialYear(cleaned);

  // Explicit 2026-01 / 2025-04
  const iso = cleaned.match(/\b(20\d{2})[-/ ](\d{1,2})\b/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    if (m >= 1 && m <= 12) return `${y}-${String(m).padStart(2, '0')}`;
  }

  // MM-YYYY or MM/YYYY or MMYYYY (e.g. 012026, 01-2026)
  const mmyyyy = cleaned.match(/\b(0?[1-9]|1[0-2])[-/ ]?(20\d{2})\b/);
  if (mmyyyy) {
    const m = Number(mmyyyy[1]);
    const y = Number(mmyyyy[2]);
    if (m >= 1 && m <= 12) return `${y}-${String(m).padStart(2, '0')}`;
  }

  // Month name + year (even joined like Jan26 or January_2026)
  const textMonthYear = cleaned
    .toLowerCase()
    .match(/\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)[-,/\s']*(\d{2,4})\b/i);
  if (textMonthYear) {
    const m = MONTH_NAME_MAP[textMonthYear[1].toLowerCase()];
    let y = Number(textMonthYear[2]);
    if (y < 100) y += 2000;
    if (m && y >= 2000 && y <= 2099) return `${y}-${String(m).padStart(2, '0')}`;
  }

  // Standalone month name + FY in filename (or default FY 2025-26)
  const standalone = cleaned
    .toLowerCase()
    .match(/\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b/i);
  if (standalone) {
    const m = MONTH_NAME_MAP[standalone[1].toLowerCase()];
    if (m) {
      return resolveMonthWithFy(m, fyInName ?? defaultFy);
    }
  }

  return null;
}

export function normalizeMonthKey(raw: unknown, fyHint?: FinancialYearRange, date1904 = false): string | null {
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const y = raw.getUTCFullYear();
    const m = String(raw.getUTCMonth() + 1).padStart(2, '0');
    return `${y}-${m}`;
  }
  if (typeof raw === 'number') {
    // Handle YYYYMMDD numeric dates (e.g. 20250415)
    if (raw >= 20000101 && raw <= 20991231 && Number.isInteger(raw)) {
      const y = Math.floor(raw / 10000);
      const m = Math.floor((raw % 10000) / 100);
      const d = raw % 100;
      if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        return `${y}-${String(m).padStart(2, '0')}`;
      }
    }
    // Excel serial dates (1900 or 1904 date system)
    if (raw > 25000 && raw < 80000) {
      const baseUtc = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
      const utcDate = new Date(baseUtc + Math.floor(raw) * 86400000);
      if (!Number.isNaN(utcDate.getTime())) {
        return `${utcDate.getUTCFullYear()}-${String(utcDate.getUTCMonth() + 1).padStart(2, '0')}`;
      }
    }
  }
  if (typeof raw !== 'string') return null;
  const s = raw.replace(/[\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim();
  if (!s) return null;

  // YYYYMMDD string (e.g. "20250415")
  const yyyymmdd = s.match(/^(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$/);
  if (yyyymmdd) {
    return `${yyyymmdd[1]}-${yyyymmdd[2]}`;
  }

  // YYYY-MM or YYYY/MM or YYYY-MM-DD (with optional timestamp; avoids matching "2025-26")
  const isoMatch = s.match(/^(20\d{2})[-/](\d{1,2})(?:[-/]\d{1,2})?(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[ap]m)?)?(?:\b|$)/i);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    if (m >= 1 && m <= 12) return `${y}-${String(m).padStart(2, '0')}`;
  }

  // DD-MM-YYYY or DD/MM/YYYY or DD.MM.YYYY (with optional timestamp)
  const dmyMatch = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[ap]m)?)?$/i);
  if (dmyMatch) {
    const m = Number(dmyMatch[2]);
    let y = Number(dmyMatch[3]);
    if (y < 100) y += 2000;
    if (m >= 1 && m <= 12 && y >= 2000 && y <= 2099) return `${y}-${String(m).padStart(2, '0')}`;
  }

  // MM/YYYY or MM-YYYY
  const mySlash = s.match(/^(0?[1-9]|1[0-2])[-/](20\d{2})$/);
  if (mySlash) {
    const m = Number(mySlash[1]);
    const y = Number(mySlash[2]);
    if (m >= 1 && m <= 12) return `${y}-${String(m).padStart(2, '0')}`;
  }

  // MMYYYY (e.g. 042025, 012026)
  const mmYyyy = s.match(/\b(0[1-9]|1[0-2])(20\d{2})\b/);
  if (mmYyyy) {
    const m = Number(mmYyyy[1]);
    const y = Number(mmYyyy[2]);
    if (m >= 1 && m <= 12) return `${y}-${String(m).padStart(2, '0')}`;
  }

  // YYYY-MMM or YYYY MMM (e.g. 2026-Jan)
  const yearFirstMonth = s
    .toLowerCase()
    .match(/\b(20\d{2})[-,\s/']+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b/i);
  if (yearFirstMonth) {
    const y = Number(yearFirstMonth[1]);
    const m = MONTH_NAME_MAP[yearFirstMonth[2].toLowerCase()];
    if (m) return `${y}-${String(m).padStart(2, '0')}`;
  }

  // DD-MMM-YY or DD-MMM-YYYY or MMM YYYY or Month YYYY or Jan'26
  const textMonthMatch = s
    .toLowerCase()
    .match(/\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b[-,\s/']*(\d{2,4})\b/i);
  if (textMonthMatch) {
    const m = MONTH_NAME_MAP[textMonthMatch[1].toLowerCase()];
    let y = Number(textMonthMatch[2]);
    if (y < 100) y += 2000;
    if (m && y >= 2000 && y <= 2099) return `${y}-${String(m).padStart(2, '0')}`;
  }

  // Standalone month name resolved via Financial Year hint (e.g. "January" in FY 2025-26 -> 2026-01)
  if (fyHint) {
    const standalone = s
      .toLowerCase()
      .match(/\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b/i);
    if (standalone) {
      const m = MONTH_NAME_MAP[standalone[1].toLowerCase()];
      if (m) return resolveMonthWithFy(m, fyHint);
    }
  }

  return null;
}

function adjustIndianFyMonthKey(
  rawMonthKey: string,
  opts?: { financialYear?: string; periodLabel?: string; fileName?: string; fallbackMonthKey?: string },
): string {
  const mMatch = rawMonthKey.match(/^(\d{4})-(\d{2})$/);
  if (!mMatch) return rawMonthKey;
  const year = Number(mMatch[1]);
  const monthNum = Number(mMatch[2]);

  if (year === 2025 && monthNum >= 1 && monthNum <= 3) {
    const fy =
      (opts?.financialYear ? parseFinancialYear(opts.financialYear) : null) ||
      (opts?.periodLabel ? parseFinancialYear(opts.periodLabel) : null) ||
      (opts?.fileName ? parseFinancialYear(opts.fileName) : null);

    const fileMonth = extractMonthFromFileName(opts?.fileName);
    const fallbackMatches2026 = opts?.fallbackMonthKey === `2026-${String(monthNum).padStart(2, '0')}`;

    if (
      (fy && fy.startYear === 2025 && fy.endYear === 2026) ||
      fileMonth === `2026-${String(monthNum).padStart(2, '0')}` ||
      fallbackMatches2026 ||
      !fileNameExplicitlySays2025JanToMar(opts?.fileName)
    ) {
      return `2026-${String(monthNum).padStart(2, '0')}`;
    }
  }

  return rawMonthKey;
}

function extractPeriodFromRows(
  rows: unknown[][],
  maxRows = 25,
  sheetName?: string,
  fileName?: string,
): { monthKey: string | null; fy: FinancialYearRange | null } {
  let detectedFy: FinancialYearRange | null = null;
  const limit = Math.min(maxRows, rows.length);

  for (let r = 0; r < limit; r++) {
    const row = rows[r] || [];
    for (const cell of row) {
      const fy = parseFinancialYear(String(cell ?? ''));
      if (fy) {
        detectedFy = fy;
        break;
      }
    }
    if (detectedFy) break;
  }

  if (!detectedFy && fileName) {
    detectedFy = parseFinancialYear(fileName);
  }

  const effectiveFy = detectedFy ?? DEFAULT_FY_2025_26;

  // First pass: check explicit period/month labeled rows (skipping generation/filing dates)
  for (let r = 0; r < limit; r++) {
    const row = rows[r] || [];
    const lowerRow = row.map((v) => normalizeHeaderCell(v)).join(' ');
    if (
      lowerRow.includes('generation') ||
      lowerRow.includes('generated') ||
      lowerRow.includes('filing date') ||
      lowerRow.includes('arn date')
    ) {
      continue;
    }

    const isPeriodRow =
      lowerRow.includes('tax period') ||
      lowerRow.includes('return period') ||
      lowerRow.includes('gstr-2b period') ||
      lowerRow.includes('period') ||
      lowerRow.includes('month');

    if (!isPeriodRow) continue;

    for (const cell of row) {
      const str = String(cell ?? '').trim();
      if (!str) continue;
      const explicit = normalizeMonthKey(cell);
      if (explicit) {
        return { monthKey: adjustIndianFyMonthKey(explicit, { financialYear: detectedFy ? `${detectedFy.startYear}-${detectedFy.endYear}` : undefined, fileName }), fy: detectedFy };
      }
      const withFy = normalizeMonthKey(cell, effectiveFy);
      if (withFy) {
        return { monthKey: withFy, fy: detectedFy };
      }
      // Check numeric period like "01", "1", "12" on a Tax/Return Period row
      if (/^(0?[1-9]|1[0-2])$/.test(str)) {
        const mNum = Number(str);
        return { monthKey: resolveMonthWithFy(mNum, effectiveFy), fy: detectedFy };
      }
    }
  }

  // Second pass: scan non-generation cells for explicit month+year strings (like "January 2026", "012026")
  for (let r = 0; r < limit; r++) {
    const row = rows[r] || [];
    const lowerRow = row.map((v) => normalizeHeaderCell(v)).join(' ');
    if (lowerRow.includes('generation') || lowerRow.includes('generated') || lowerRow.includes('filing date')) {
      continue;
    }
    for (const cell of row) {
      const explicit = normalizeMonthKey(cell);
      if (explicit) {
        return { monthKey: adjustIndianFyMonthKey(explicit, { fileName }), fy: detectedFy };
      }
    }
  }

  // Third pass: sheet name or file name
  if (sheetName) {
    const fromSheet = extractMonthFromFileName(sheetName, effectiveFy);
    if (fromSheet) return { monthKey: fromSheet, fy: detectedFy };
  }
  if (fileName) {
    const fromFile = extractMonthFromFileName(fileName, effectiveFy);
    if (fromFile) return { monthKey: fromFile, fy: detectedFy };
  }

  return { monthKey: null, fy: detectedFy };
}

export function getMonthMeta(monthKey: string): { monthLabel: string; fyIndex: number } {
  const known = FY_2025_26_MONTHS.find((item) => item.monthKey === monthKey);
  if (known) {
    return { monthLabel: known.monthLabel, fyIndex: known.fyIndex };
  }
  const [yStr, mStr] = monthKey.split('-');
  const y = Number(yStr);
  const m = Number(mStr);
  const monthNames = [
    'January',
    'February',
    'March',
    'April',
    'May',
    'June',
    'July',
    'August',
    'September',
    'October',
    'November',
    'December',
  ];
  const label = `${monthNames[(m - 1) % 12] ?? monthKey} ${y}`;
  const fyIndex = (y - 2025) * 12 + (m - 4);
  return { monthLabel: label, fyIndex: fyIndex >= 0 && fyIndex < 12 ? fyIndex : -1 };
}

function getGeminiClient(contextLabel?: string, offlineHint?: string): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    const target = contextLabel ? ` for ${contextLabel}` : '';
    const detail = offlineHint ? ` (${offlineHint})` : '';
    throw new GeminiApiError(
      `Offline mode active (no API key required for standard GST Excel/CSV & text PDFs). Could not auto-parse${target}${detail}. Please ensure the file is a standard text-based GST Portal / Tally PDF or Excel/CSV export (or add a Gemini API key only for scanned/image PDFs).`,
      400,
    );
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      timeout: 18000,
      headers: { 'User-Agent': 'aistudio-build' },
    },
  });
}

export class GeminiApiError extends Error {
  statusCode: number;
  constructor(message: string, statusCode = 500) {
    super(message);
    this.name = 'GeminiApiError';
    this.statusCode = statusCode;
  }
}

function parseGeminiSdkError(err: unknown): { statusCode: number; rawMessage: string } {
  const e = err as Record<string, any> | undefined;
  const statusCode =
    Number(e?.statusCode) ||
    Number(e?.data$?.error?.code) ||
    Number(e?.status) ||
    500;
  const rawMessage =
    String(e?.data$?.error?.message || e?.message || 'Unknown Gemini API error');
  return { statusCode, rawMessage };
}

function isTransientError(statusCode: number, msg: string): boolean {
  const lower = msg.toLowerCase();
  return (
    statusCode === 503 ||
    statusCode === 502 ||
    statusCode === 504 ||
    statusCode === 429 ||
    lower.includes('high demand') ||
    lower.includes('unavailable') ||
    lower.includes('overloaded') ||
    lower.includes('timeout')
  );
}

async function callGeminiStructuredJson(
  input: any,
  schema: Record<string, any>,
  contextLabel: string,
  offlineHint?: string,
): Promise<Record<string, any>> {
  const ai = getGeminiClient(contextLabel, offlineHint);
  const modelsToTry = ['gemini-4-hydrogen', 'gemini-3.5-flash-lite'];
  let lastStatus = 500;
  let lastMessage = 'Failed to parse document with Gemini.';

  for (let i = 0; i < modelsToTry.length; i++) {
    const model = modelsToTry[i];
    try {
      const interaction = await ai.interactions.create({
        model,
        input,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema,
        },
      });
      const rawText = interaction.output_text?.trim();
      if (!rawText) {
        throw new GeminiApiError(`Gemini returned an empty response while parsing ${contextLabel}.`, 502);
      }
      return JSON.parse(rawText);
    } catch (err) {
      if (err instanceof GeminiApiError) throw err;
      const { statusCode, rawMessage } = parseGeminiSdkError(err);
      lastStatus = statusCode;
      lastMessage = rawMessage;

      if (statusCode === 403 || rawMessage.toLowerCase().includes('api_key_invalid')) {
        throw new GeminiApiError(
          'Gemini API key is invalid or unauthorized. Please check your key in Settings > Secrets.',
          403,
        );
      }

      if (isTransientError(statusCode, rawMessage) && i < modelsToTry.length - 1) {
        await new Promise((resolve) => setTimeout(resolve, 600));
        continue;
      }
      break;
    }
  }

  if (lastStatus === 429) {
    throw new GeminiApiError(
      `Gemini API quota/rate limit reached while parsing ${contextLabel}. Please wait a moment and retry, or upload Excel/CSV files.`,
      429,
    );
  }
  if (lastStatus === 503) {
    throw new GeminiApiError(
      `Gemini document extraction is temporarily experiencing high demand while parsing ${contextLabel}. Please retry in a few seconds, or upload Excel/CSV files.`,
      503,
    );
  }
  throw new GeminiApiError(`Failed to parse ${contextLabel}: ${lastMessage}`, lastStatus >= 400 ? lastStatus : 500);
}

function workbookToTextPreview(workbook: XLSX.WorkBook, maxChars = 60000): string {
  const text = workbook.SheetNames.map((name) => {
    const sheet = workbook.Sheets[name];
    const csv = XLSX.utils.sheet_to_csv(sheet, { blankrows: false });
    return `--- Sheet: ${name} ---\n${csv}`;
  }).join('\n\n');
  return text.length > maxChars ? text.slice(0, maxChars) : text;
}

async function extractPdfTextLines(buffer: Buffer): Promise<string[]> {
  try {
    const doc = await pdfjsLib.getDocument({
      data: new Uint8Array(buffer),
      useSystemFonts: true,
      disableFontFace: true,
      verbosity: 0,
    }).promise;

    const lines: string[] = [];
    for (let p = 1; p <= doc.numPages; p++) {
      const page = await doc.getPage(p);
      const content = await page.getTextContent();
      const rows: Array<{ y: number; items: Array<{ x: number; text: string }> }> = [];
      for (const rawItem of content.items as Array<{ str?: string; transform?: number[] }>) {
        if (!rawItem.str || !rawItem.str.trim() || !Array.isArray(rawItem.transform)) continue;
        const x = rawItem.transform[4] ?? 0;
        const y = rawItem.transform[5] ?? 0;
        let row = rows.find((r) => Math.abs(r.y - y) <= 3.5);
        if (!row) {
          row = { y, items: [] };
          rows.push(row);
        }
        row.items.push({ x, text: rawItem.str });
      }
      rows.sort((a, b) => b.y - a.y);
      for (const r of rows) {
        r.items.sort((a, b) => a.x - b.x);
        const line = r.items.map((it) => it.text).join(' ').replace(/\s+/g, ' ').trim();
        if (line) lines.push(line);
      }
    }
    return lines;
  } catch {
    return [];
  }
}

function extractTrailingPdfNumbers(line: string, allowBlankDashes = false): number[] {
  const tokens = line
    .replace(/\|/g, ' ')
    .replace(/(?:rs\.?|inr|₹)/gi, ' ')
    .trim()
    .split(/\s+/)
    .filter(Boolean);

  const nums: number[] = [];
  let dashCount = 0;
  for (let i = tokens.length - 1; i >= 0; i--) {
    let tok = tokens[i].trim();
    if (/^\(?(?:dr|cr)\.?\)?$/i.test(tok)) {
      continue;
    }
    const isParenNeg = /^\([\d,]+(?:\.\d+)?\)$/.test(tok);
    if (isParenNeg) {
      tok = `-${tok.slice(1, -1)}`;
    }
    if (/^-?\d{1,3}(?:,\d{2,3})*(?:\.\d+)?$/.test(tok) || /^-?\d+(?:\.\d+)?$/.test(tok)) {
      while (dashCount > 0) {
        nums.unshift(0);
        dashCount--;
      }
      nums.unshift(round2(tok));
      continue;
    }
    if (tok === '-' || tok === '--' || tok === '—' || /^nil$/i.test(tok) || /^n\/?a$/i.test(tok)) {
      if (nums.length > 0) {
        nums.unshift(0);
        continue;
      }
      if (allowBlankDashes) {
        dashCount++;
        continue;
      }
      continue;
    }
    if (nums.length > 0) break;
    if (allowBlankDashes && dashCount >= 3) break;
    if (dashCount > 0 && dashCount < 3) dashCount = 0;
  }
  if (nums.length === 0 && allowBlankDashes && dashCount >= 3) {
    return new Array(Math.min(dashCount, 5)).fill(0);
  }
  return nums;
}

/**
 * Joins wrapped GST/Tally PDF label lines across up to maxLookahead lines when numbers
 * appear on a subsequent line, stopping early if a new row marker starts.
 */
function collectPdfRowWindow(
  lines: string[],
  startIdx: number,
  options?: {
    maxLookahead?: number;
    stopPattern?: RegExp;
    minNumbers?: number;
    allowBlankDashes?: boolean;
  },
): { text: string; nums: number[]; endIdx: number } {
  const maxLookahead = options?.maxLookahead ?? 3;
  const minNumbers = options?.minNumbers ?? 3;
  const allowBlankDashes = options?.allowBlankDashes ?? false;

  const firstNums = extractTrailingPdfNumbers(lines[startIdx] || '', allowBlankDashes);
  if (firstNums.length >= minNumbers) {
    return { text: lines[startIdx] || '', nums: firstNums, endIdx: startIdx };
  }

  let combined = lines[startIdx] || '';
  for (let offset = 1; offset <= maxLookahead && startIdx + offset < lines.length; offset++) {
    const candidate = lines[startIdx + offset] || '';
    if (options?.stopPattern && options.stopPattern.test(candidate.trim())) {
      break;
    }
    combined = `${combined} ${candidate}`.replace(/\s+/g, ' ').trim();
    const cNums = extractTrailingPdfNumbers(candidate, allowBlankDashes);
    if (cNums.length >= minNumbers) {
      return { text: combined, nums: cNums, endIdx: startIdx + offset };
    }
  }

  return { text: combined, nums: firstNums, endIdx: startIdx };
}

function pdfDiagnosticHint(pdfLines: string[]): string {
  if (pdfLines.length === 0) {
    return 'scanned/image-only PDF with 0 extractable text lines';
  }
  const preview = pdfLines
    .filter((l) => l.trim().length > 0)
    .slice(0, 4)
    .join(' | ')
    .slice(0, 180);
  return `extracted ${pdfLines.length} PDF text lines but layout did not match standard GST/Tally tables (sample: "${preview}")`;
}

function extractPdfPeriodMonth(
  lines: string[],
  fallbackMonthKey?: string,
  fileName?: string,
): string {
  const topRows = lines.slice(0, 45).map((l) => {
    const parts = l.split(/\s{2,}|\||:/).map((p) => p.trim()).filter(Boolean);
    return parts.length > 0 ? parts : [l];
  });
  const periodRes = extractPeriodFromRows(topRows, 45, undefined, fileName);
  if (periodRes.monthKey) return periodRes.monthKey;

  const fullTop = lines.slice(0, 45).join(' ');
  const fyHint = parseFinancialYear(fullTop) ?? DEFAULT_FY_2025_26;
  for (const line of lines.slice(0, 45)) {
    const lower = line.toLowerCase();
    if (lower.includes('generation') || lower.includes('generated') || lower.includes('filing date')) {
      continue;
    }
    const mm = normalizeMonthKey(line, fyHint);
    if (mm) return adjustIndianFyMonthKey(mm, { financialYear: `${fyHint.startYear}-${fyHint.endYear}`, fileName, fallbackMonthKey });
    const periodNum = line.match(/(?:tax\s*period|return\s*period|period|month)\s*[:\-]?\s*(0?[1-9]|1[0-2])\b/i);
    if (periodNum) {
      return resolveMonthWithFy(Number(periodNum[1]), fyHint);
    }
  }
  return extractMonthFromFileName(fileName, fyHint) || fallbackMonthKey || '2025-04';
}

export interface Gstr3bExtraction {
  monthKey: string;
  periodLabel: string;
  table31a: TaxBreakdown;
  table31d: TaxBreakdown;
  table4a3: TaxBreakdown;
  table4a5: TaxBreakdown;
  table4b1: TaxBreakdown; // Rule 38, 42 & 43 of CGST Rules and Section 17(5)
  table4b2: TaxBreakdown; // Others
  table4c: TaxBreakdown; // Net ITC available (A-B)
  table4d1?: TaxBreakdown; // ITC reclaimed reversed under Table 4(B)(2) -> GSTR-9 6H
  creditNoteItc: TaxBreakdown;
  taxPayment3b?: Gstr3bTaxPaymentSummary | null;
}

const GSTR3B_SCHEMA = {
  type: 'object',
  properties: {
    monthKey: { type: 'string', description: 'YYYY-MM format e.g. 2025-04 or 2026-01 for January of FY 2025-26' },
    periodLabel: { type: 'string', description: 'Month YYYY e.g. January 2026' },
    financialYear: { type: 'string', description: 'Financial year shown on return e.g. 2025-26' },
    table31a: {
      type: 'object',
      properties: {
        taxableValue: { type: 'number' },
        igst: { type: 'number' },
        cgst: { type: 'number' },
        sgst: { type: 'number' },
      },
      required: ['taxableValue', 'igst', 'cgst', 'sgst'],
    },
    table31d: {
      type: 'object',
      properties: {
        taxableValue: { type: 'number' },
        igst: { type: 'number' },
        cgst: { type: 'number' },
        sgst: { type: 'number' },
      },
      required: ['taxableValue', 'igst', 'cgst', 'sgst'],
    },
    table4a3: {
      type: 'object',
      properties: {
        igst: { type: 'number' },
        cgst: { type: 'number' },
        sgst: { type: 'number' },
      },
      required: ['igst', 'cgst', 'sgst'],
    },
    table4a5: {
      type: 'object',
      properties: {
        igst: { type: 'number' },
        cgst: { type: 'number' },
        sgst: { type: 'number' },
      },
      required: ['igst', 'cgst', 'sgst'],
    },
    table4b1: {
      type: 'object',
      properties: {
        igst: { type: 'number' },
        cgst: { type: 'number' },
        sgst: { type: 'number' },
      },
    },
    table4b2: {
      type: 'object',
      properties: {
        igst: { type: 'number' },
        cgst: { type: 'number' },
        sgst: { type: 'number' },
      },
    },
    table4c: {
      type: 'object',
      properties: {
        igst: { type: 'number' },
        cgst: { type: 'number' },
        sgst: { type: 'number' },
      },
    },
    creditNoteItc: {
      type: 'object',
      properties: {
        taxableValue: { type: 'number' },
        igst: { type: 'number' },
        cgst: { type: 'number' },
        sgst: { type: 'number' },
      },
      required: ['taxableValue', 'igst', 'cgst', 'sgst'],
    },
  },
  required: ['monthKey', 'periodLabel', 'financialYear', 'table31a', 'table31d', 'table4a3', 'table4a5', 'creditNoteItc'],
};

const GSTR3B_PROMPT = [
  'Extract exact Indian GST GSTR-3B return figures from this document.',
  '1. Identify the Financial Year (e.g. 2025-26) and Return Period / Month (return monthKey as YYYY-MM and periodLabel like "January 2026").',
  'CRITICAL Indian FY rule: In Financial Year "2025-26", April–December are 2025 (2025-04 to 2025-12), while January, February, and March are calendar year 2026 ("2026-01", "2026-02", "2026-03"), NOT 2025!',
  '2. Table 3.1(a): "Outward taxable supplies (other than zero rated, nil rated and exempted)" -> taxableValue, igst, cgst, sgst.',
  '3. Table 3.1(d): "Inward supplies (liable to reverse charge)" -> taxableValue, igst, cgst, sgst.',
  '4. Table 4(A)(3): "Inward supplies liable to reverse charge (other than 1 & 2 above)" -> igst, cgst, sgst.',
  '5. Table 4(A)(5): "All other ITC" -> igst, cgst, sgst.',
  '6. Table 4(B)(1): "As per rules 38,42 & 43 of CGST Rules and section 17(5)" -> igst, cgst, sgst (0 if blank).',
  '7. Table 4(B)(2): ITC Reversed "Others" (under section B. ITC Reversed, NOT 4(D)(1) reclaimed) -> igst, cgst, sgst.',
  '8. Table 4(C): "Net ITC available (A-B)" -> igst, cgst, sgst.',
  '9. creditNoteItc: Only if credit notes ITC are explicitly & separately disclosed in Table 4; otherwise set all fields to 0.',
  'Return exact numeric values (0 if blank or nil or dash). Do not round away decimals.',
].join('\n');

function finalizeGstr3bReversalAndNet(
  table4a3: TaxBreakdown,
  table4a5: TaxBreakdown,
  table4b1: TaxBreakdown,
  table4b2: TaxBreakdown,
  parsed4c: TaxBreakdown | null,
): { table4b1: TaxBreakdown; table4b2: TaxBreakdown; table4c: TaxBreakdown } {
  const has4b =
    table4b1.igst !== 0 ||
    table4b1.cgst !== 0 ||
    table4b1.sgst !== 0 ||
    table4b2.igst !== 0 ||
    table4b2.cgst !== 0 ||
    table4b2.sgst !== 0;
  const hasParsed4c = Boolean(
    parsed4c && (parsed4c.igst !== 0 || parsed4c.cgst !== 0 || parsed4c.sgst !== 0),
  );
  const gross4a = addBreakdowns(table4a5, table4a3);

  let final4b1 = table4b1;
  if (!has4b && hasParsed4c && parsed4c) {
    const inferred = subtractBreakdowns(gross4a, parsed4c);
    if (inferred.igst > 0.01 || inferred.cgst > 0.01 || inferred.sgst > 0.01) {
      final4b1 = {
        taxableValue: 0,
        igst: Math.max(0, inferred.igst),
        cgst: Math.max(0, inferred.cgst),
        sgst: Math.max(0, inferred.sgst),
      };
    }
  }

  const final4c =
    hasParsed4c && parsed4c
      ? parsed4c
      : subtractBreakdowns(gross4a, addBreakdowns(final4b1, table4b2));
  return { table4b1: final4b1, table4b2, table4c: final4c };
}

function extractGstr3bPaymentDetailsFromPdf(lines: string[]): Gstr3bTaxPaymentSummary | null {
  const out = emptyTaxPaymentSummary();
  let inTable61 = false;
  let inTable51 = false;
  let hits = 0;

  const parse61Row = (nums: number[]): Gstr3bPaymentLine & { interest: number; lateFee: number } => {
    const payable = round2(nums[0] ?? 0);
    const itcIgst = round2(nums[1] ?? 0);
    const itcCgst = round2(nums[2] ?? 0);
    const itcSgst = round2(nums[3] ?? 0);
    const itcSum = round2(itcIgst + itcCgst + itcSgst);
    const remNeed = Math.max(0, round2(payable - itcSum));
    let paidCash = remNeed;
    let cashIdx = -1;

    if (nums.length >= 6) {
      // Find column index >= 4 whose value closely matches remaining cash payable (handles Cess=0 / TDS / TCS columns)
      for (let idx = 4; idx < nums.length; idx++) {
        if (Math.abs(nums[idx] - remNeed) <= 1.5 && (nums[idx] > 0 || remNeed === 0)) {
          paidCash = round2(nums[idx]);
          cashIdx = idx;
          break;
        }
      }
      if (cashIdx === -1 && nums.length >= 6) {
        paidCash = round2(nums[5] ?? remNeed);
        cashIdx = 5;
      }
    }

    const interest = cashIdx >= 0 && cashIdx + 1 < nums.length ? round2(nums[cashIdx + 1]) : 0;
    const lateFee = cashIdx >= 0 && cashIdx + 2 < nums.length ? round2(nums[cashIdx + 2]) : 0;
    const totalPaid = round2(itcSum + paidCash);
    return { payable, paidCash, itcIgst, itcCgst, itcSgst, totalPaid, interest, lateFee };
  };

  for (let i = 0; i < lines.length; i++) {
    const lower = lines[i].toLowerCase().trim();
    if (/6\.1\b|payment of tax/i.test(lower)) {
      inTable61 = true;
      inTable51 = false;
      continue;
    }
    if (/5\.1\b|interest and late fee/i.test(lower)) {
      inTable51 = true;
      inTable61 = false;
      continue;
    }
    if (/^6\.2\b|^7\b|verification/i.test(lower)) {
      inTable61 = false;
      inTable51 = false;
    }

    if (inTable51) {
      const nums = extractTrailingPdfNumbers(lines[i], true);
      if (lower.includes('interest') && nums.length >= 3) {
        const sumNums = nums.reduce((a, b) => a + b, 0);
        out.interestPaidCash = round2(out.interestPaidCash + sumNums);
        hits++;
      } else if (lower.includes('late fee') && nums.length >= 3) {
        const sumNums = nums.reduce((a, b) => a + b, 0);
        out.lateFeePaidCash = round2(out.lateFeePaidCash + sumNums);
        hits++;
      }
    }

    if (inTable61) {
      const win = collectPdfRowWindow(lines, i, {
        maxLookahead: 2,
        stopPattern: /^(?:integrated|central|state|cess|6\.2|verification|note)/i,
        minNumbers: 4,
        allowBlankDashes: true,
      });
      if (win.nums.length < 4) continue;
      const wl = win.text.toLowerCase();
      if (wl.includes('integrated')) {
        const p = parse61Row(win.nums);
        out.igst = p;
        out.interestPaidCash = round2(out.interestPaidCash + p.interest);
        out.lateFeePaidCash = round2(out.lateFeePaidCash + p.lateFee);
        hits++;
        i = win.endIdx;
      } else if (wl.includes('central')) {
        const p = parse61Row(win.nums);
        out.cgst = p;
        out.interestPaidCash = round2(out.interestPaidCash + p.interest);
        out.lateFeePaidCash = round2(out.lateFeePaidCash + p.lateFee);
        hits++;
        i = win.endIdx;
      } else if (wl.includes('state/ut') || wl.includes('state tax')) {
        const p = parse61Row(win.nums);
        out.sgst = p;
        out.interestPaidCash = round2(out.interestPaidCash + p.interest);
        out.lateFeePaidCash = round2(out.lateFeePaidCash + p.lateFee);
        hits++;
        i = win.endIdx;
      } else if (wl.startsWith('cess') || wl.includes(' cess ')) {
        const p = parse61Row(win.nums);
        out.cess = p;
        hits++;
        i = win.endIdx;
      }
    }
  }

  return hits > 0 ? out : null;
}

function normalizeGstr3bParsed(
  parsed: Record<string, any>,
  fallbackMonthKey?: string,
  fileName?: string,
): Gstr3bExtraction {
  const fyHint = parseFinancialYear(String(parsed.financialYear || parsed.periodLabel || '')) ?? DEFAULT_FY_2025_26;
  const rawMonth =
    normalizeMonthKey(parsed.monthKey, fyHint) ||
    normalizeMonthKey(parsed.periodLabel, fyHint) ||
    extractMonthFromFileName(fileName) ||
    fallbackMonthKey ||
    '2025-04';

  const resolvedMonth = adjustIndianFyMonthKey(rawMonth, {
    financialYear: String(parsed.financialYear || ''),
    periodLabel: String(parsed.periodLabel || ''),
    fileName,
    fallbackMonthKey,
  });

  const t4a3: TaxBreakdown = {
    taxableValue: 0,
    igst: round2(parsed.table4a3?.igst),
    cgst: round2(parsed.table4a3?.cgst),
    sgst: round2(parsed.table4a3?.sgst),
  };
  const t4a5: TaxBreakdown = {
    taxableValue: 0,
    igst: round2(parsed.table4a5?.igst),
    cgst: round2(parsed.table4a5?.cgst),
    sgst: round2(parsed.table4a5?.sgst),
  };
  const t4b1: TaxBreakdown = {
    taxableValue: 0,
    igst: round2(parsed.table4b1?.igst),
    cgst: round2(parsed.table4b1?.cgst),
    sgst: round2(parsed.table4b1?.sgst),
  };
  const t4b2: TaxBreakdown = {
    taxableValue: 0,
    igst: round2(parsed.table4b2?.igst),
    cgst: round2(parsed.table4b2?.cgst),
    sgst: round2(parsed.table4b2?.sgst),
  };
  const parsed4c: TaxBreakdown = {
    taxableValue: 0,
    igst: round2(parsed.table4c?.igst),
    cgst: round2(parsed.table4c?.cgst),
    sgst: round2(parsed.table4c?.sgst),
  };
  const finalized = finalizeGstr3bReversalAndNet(t4a3, t4a5, t4b1, t4b2, parsed4c);

  return {
    monthKey: resolvedMonth,
    periodLabel: getMonthMeta(resolvedMonth).monthLabel,
    table31a: {
      taxableValue: round2(parsed.table31a?.taxableValue),
      igst: round2(parsed.table31a?.igst),
      cgst: round2(parsed.table31a?.cgst),
      sgst: round2(parsed.table31a?.sgst),
    },
    table31d: {
      taxableValue: round2(parsed.table31d?.taxableValue),
      igst: round2(parsed.table31d?.igst),
      cgst: round2(parsed.table31d?.cgst),
      sgst: round2(parsed.table31d?.sgst),
    },
    table4a3: t4a3,
    table4a5: t4a5,
    table4b1: finalized.table4b1,
    table4b2: finalized.table4b2,
    table4c: finalized.table4c,
    creditNoteItc: {
      taxableValue: round2(parsed.creditNoteItc?.taxableValue),
      igst: round2(parsed.creditNoteItc?.igst),
      cgst: round2(parsed.creditNoteItc?.cgst),
      sgst: round2(parsed.creditNoteItc?.sgst),
    },
  };
}

function tryDeterministicGstr3bSpreadsheet(
  workbook: XLSX.WorkBook,
  fallbackMonthKey?: string,
  fileName?: string,
): Gstr3bExtraction | null {
  let detectedMonth = '';
  let table31a: TaxBreakdown | null = null;
  let table31d: TaxBreakdown | null = null;
  let table4a3: TaxBreakdown | null = null;
  let table4a5: TaxBreakdown | null = null;
  let table4b1: TaxBreakdown | null = null;
  let table4b2: TaxBreakdown | null = null;
  let table4c: TaxBreakdown | null = null;
  let table4d1: TaxBreakdown | null = null;
  const allSheetLines: string[] = [];

  for (const sheetName of workbook.SheetNames) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[sheetName], {
      header: 1,
      raw: true,
      defval: '',
    });
    for (const r of rows) {
      const joined = (r || []).map((c) => String(c ?? '').trim()).filter(Boolean).join(' ');
      if (joined) allSheetLines.push(joined);
    }

    if (!detectedMonth) {
      const periodRes = extractPeriodFromRows(rows, 25, sheetName, fileName);
      if (periodRes.monthKey) detectedMonth = periodRes.monthKey;
    }

    let taxableCol = -1;
    let igstCol = -1;
    let cgstCol = -1;
    let sgstCol = -1;
    let section4State: 'none' | '4a' | '4b' | '4d' = 'none';

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r] || [];
      const lowerRow = row.map((v) => normalizeHeaderCell(v)).join(' ');
      if (lowerRow.includes('itc available') || lowerRow.includes('4(a)')) section4State = '4a';
      if (
        (lowerRow.includes('itc reversed') && !lowerRow.includes('reclaimed')) ||
        lowerRow.includes('b. itc reversed') ||
        lowerRow.includes('(b) itc reversed')
      ) {
        section4State = '4b';
      }
      if (lowerRow.includes('other details') || lowerRow.includes('(d) other details')) section4State = '4d';

      let rowTaxable = -1;
      let rowIgst = -1;
      let rowCgst = -1;
      let rowSgst = -1;
      row.forEach((cell, idx) => {
        const c = normalizeHeaderCell(cell);
        if (!c || c.length > 55) return;
        if (c === 'taxable' || c.includes('taxable value') || c.includes('taxable amt') || /^value(?:\s*\(|$)/.test(c)) rowTaxable = idx;
        if ((c.includes('igst') || c.includes('integrated')) && !/\brate\b/.test(c)) rowIgst = idx;
        if ((c.includes('cgst') || c.includes('central')) && !/\brate\b/.test(c)) rowCgst = idx;
        if ((c.includes('sgst') || c.includes('utgst') || c.includes('state/ut') || c.includes('state tax')) && !/\brate\b/.test(c)) rowSgst = idx;
      });
      const headerHits = [rowTaxable, rowIgst, rowCgst, rowSgst].filter((v) => v >= 0).length;
      if (headerHits >= 2) {
        taxableCol = rowTaxable;
        igstCol = rowIgst;
        cgstCol = rowCgst;
        sgstCol = rowSgst;
        continue;
      }

      const extractRowNums = (includeTaxable: boolean): TaxBreakdown => {
        if (igstCol >= 0 && cgstCol >= 0 && sgstCol >= 0) {
          return {
            taxableValue: includeTaxable && taxableCol >= 0 ? round2(parseNumeric(row[taxableCol])) : 0,
            igst: round2(parseNumeric(row[igstCol])),
            cgst: round2(parseNumeric(row[cgstCol])),
            sgst: round2(parseNumeric(row[sgstCol])),
          };
        }
        const nums = row
          .map((v) => (typeof v === 'number' || /^[\d,.-]+$/.test(String(v ?? '').trim()) ? parseNumeric(v) : null))
          .filter((v): v is number => v !== null);
        if (includeTaxable && nums.length >= 4) {
          return { taxableValue: round2(nums[0]), igst: round2(nums[1]), cgst: round2(nums[2]), sgst: round2(nums[3]) };
        }
        if (!includeTaxable && nums.length >= 3) {
          const offset = nums.length >= 4 ? 1 : 0;
          return {
            taxableValue: 0,
            igst: round2(nums[offset]),
            cgst: round2(nums[offset + 1]),
            sgst: round2(nums[offset + 2]),
          };
        }
        return emptyBreakdown();
      };

      const compactRow = lowerRow.replace(/\s+/g, '');
      if (
        compactRow.includes('3.1(a)') ||
        lowerRow.includes('outward taxable supplies (other than zero rated') ||
        (lowerRow.includes('(a)') && lowerRow.includes('outward taxable supplies'))
      ) {
        table31a = extractRowNums(true);
      } else if (
        compactRow.includes('3.1(d)') ||
        lowerRow.includes('inward supplies (liable to reverse charge)') ||
        (lowerRow.includes('(d)') && lowerRow.includes('reverse charge'))
      ) {
        table31d = extractRowNums(true);
      } else if (
        compactRow.includes('4(a)(3)') ||
        lowerRow.includes('(3) inward supplies liable to reverse charge')
      ) {
        table4a3 = extractRowNums(false);
      } else if (compactRow.includes('4(a)(5)') || lowerRow.includes('all other itc')) {
        table4a5 = extractRowNums(false);
      } else if (
        !lowerRow.includes('reclaimed') &&
        section4State !== '4d' &&
        (compactRow.includes('4(b)(1)') ||
          lowerRow.includes('rules 38') ||
          lowerRow.includes('rule 38') ||
          lowerRow.includes('rule 42') ||
          lowerRow.includes('42 & 43') ||
          lowerRow.includes('section 17(5)') ||
          lowerRow.includes('sec 17(5)') ||
          (section4State === '4b' && /^\(?1\)?\b/.test(lowerRow.trim())))
      ) {
        table4b1 = extractRowNums(false);
      } else if (
        section4State === '4b' &&
        !lowerRow.includes('reclaimed') &&
        (compactRow.includes('4(b)(2)') || /^\(?2\)?\s*others\b/.test(lowerRow.trim()) || lowerRow.includes('(2) others'))
      ) {
        table4b2 = extractRowNums(false);
      } else if (compactRow.includes('4(d)(1)') || lowerRow.includes('itc reclaimed which was reversed')) {
        table4d1 = extractRowNums(false);
      } else if (compactRow.includes('4(c)') || lowerRow.includes('net itc available')) {
        table4c = extractRowNums(false);
      }
    }
  }

  if (!table31a && !table4a5 && !table31d && !table4a3) {
    return null;
  }

  const resolvedMonth = detectedMonth || extractMonthFromFileName(fileName) || fallbackMonthKey || '2025-04';
  const final4a3 = table4a3 ?? emptyBreakdown();
  const final4a5 = table4a5 ?? emptyBreakdown();
  const finalized = finalizeGstr3bReversalAndNet(
    final4a3,
    final4a5,
    table4b1 ?? emptyBreakdown(),
    table4b2 ?? emptyBreakdown(),
    table4c,
  );
  const taxPayment3b = extractGstr3bPaymentDetailsFromPdf(allSheetLines);
  return {
    monthKey: resolvedMonth,
    periodLabel: getMonthMeta(resolvedMonth).monthLabel,
    table31a: table31a ?? emptyBreakdown(),
    table31d: table31d ?? emptyBreakdown(),
    table4a3: final4a3,
    table4a5: final4a5,
    table4b1: finalized.table4b1,
    table4b2: finalized.table4b2,
    table4c: finalized.table4c,
    table4d1: table4d1 ?? emptyBreakdown(),
    creditNoteItc: emptyBreakdown(),
    taxPayment3b,
  };
}

function tryDeterministicGstr3bPdf(
  lines: string[],
  fallbackMonthKey?: string,
  fileName?: string,
): Gstr3bExtraction | null {
  if (lines.length === 0) return null;

  let table31a: TaxBreakdown | null = null;
  let table31d: TaxBreakdown | null = null;
  let table4a3: TaxBreakdown | null = null;
  let table4a5: TaxBreakdown | null = null;
  let table4b1: TaxBreakdown | null = null;
  let table4b2: TaxBreakdown | null = null;
  let table4c: TaxBreakdown | null = null;
  let table4d1: TaxBreakdown | null = null;
  let section4State: 'none' | '4a' | '4b' | '4d' = 'none';
  const gstr3bStop = /^(?:3\.\d|4\s*\(?[a-d]\)?|5\s*\.\d|\([a-e]\)|\(\d+\)\s*[a-z]|[b-d]\.\s)/i;

  for (let i = 0; i < lines.length; i++) {
    const rawLower = lines[i].toLowerCase().trim();
    if (rawLower.includes('itc available') || rawLower.startsWith('(a) itc available')) section4State = '4a';
    if (
      (rawLower.includes('itc reversed') && !rawLower.includes('reclaimed')) ||
      rawLower.includes('b. itc reversed') ||
      rawLower.includes('(b) itc reversed') ||
      /^4\s*\(?b\)?\s*itc reversed/i.test(rawLower)
    ) {
      section4State = '4b';
    }
    if (rawLower.includes('(d) other details') || rawLower.startsWith('d. other details') || rawLower.includes('net itc available')) {
      section4State = rawLower.includes('net itc available') ? section4State : '4d';
    }
    const win4 = collectPdfRowWindow(lines, i, {
      maxLookahead: 3,
      stopPattern: gstr3bStop,
      minNumbers: 4,
      allowBlankDashes: true,
    });
    const lower4 = win4.text.toLowerCase();
    const compact4 = lower4.replace(/\s+/g, '');

    if (
      !table31a &&
      win4.nums.length >= 4 &&
      (compact4.includes('3.1(a)') ||
        lower4.includes('outward taxable supplies (other') ||
        (lower4.includes('(a)') && lower4.includes('outward taxable supplies')))
    ) {
      table31a = {
        taxableValue: win4.nums[0],
        igst: win4.nums[1],
        cgst: win4.nums[2],
        sgst: win4.nums[3],
      };
      i = win4.endIdx;
      continue;
    }

    if (
      !table31d &&
      win4.nums.length >= 4 &&
      !lower4.includes('(3)') &&
      (compact4.includes('3.1(d)') ||
        lower4.includes('inward supplies (liable to reverse charge)') ||
        (lower4.includes('(d)') && (lower4.includes('reverse charge') || lower4.includes('rcm'))))
    ) {
      table31d = {
        taxableValue: win4.nums[0],
        igst: win4.nums[1],
        cgst: win4.nums[2],
        sgst: win4.nums[3],
      };
      i = win4.endIdx;
      continue;
    }

    const win3 = collectPdfRowWindow(lines, i, {
      maxLookahead: 4,
      stopPattern: gstr3bStop,
      minNumbers: 3,
      allowBlankDashes: true,
    });
    const lower3 = win3.text.toLowerCase();
    const compact3 = lower3.replace(/\s+/g, '');

    if (
      !table4a3 &&
      win3.nums.length >= 3 &&
      (compact3.includes('4(a)(3)') ||
        (lower3.includes('(3)') && (lower3.includes('reverse charge') || lower3.includes('rcm') || lower3.includes('other than 1'))))
    ) {
      table4a3 = {
        taxableValue: 0,
        igst: win3.nums[0],
        cgst: win3.nums[1],
        sgst: win3.nums[2],
      };
      i = win3.endIdx;
      continue;
    }

    if (
      !table4a5 &&
      win3.nums.length >= 3 &&
      (compact3.includes('4(a)(5)') || lower3.includes('all other itc'))
    ) {
      table4a5 = {
        taxableValue: 0,
        igst: win3.nums[0],
        cgst: win3.nums[1],
        sgst: win3.nums[2],
      };
      i = win3.endIdx;
      continue;
    }

    if (
      !table4b1 &&
      win3.nums.length >= 3 &&
      !lower3.includes('reclaimed') &&
      section4State !== '4d' &&
      (compact3.includes('4(b)(1)') ||
        lower3.includes('rules 38') ||
        lower3.includes('rule 38') ||
        lower3.includes('rule 42') ||
        lower3.includes('42 & 43') ||
        lower3.includes('section 17(5)') ||
        lower3.includes('sec 17(5)') ||
        (section4State === '4b' && /^\(?1\)?\b/.test(lower3.trim())))
    ) {
      table4b1 = {
        taxableValue: 0,
        igst: win3.nums[0],
        cgst: win3.nums[1],
        sgst: win3.nums[2],
      };
      i = win3.endIdx;
      continue;
    }

    if (
      !table4b2 &&
      win3.nums.length >= 3 &&
      section4State === '4b' &&
      !lower3.includes('reclaimed') &&
      (compact3.includes('4(b)(2)') || /^\(?2\)?\s*others\b/.test(lower3.trim()) || lower3.includes('(2) others'))
    ) {
      table4b2 = {
        taxableValue: 0,
        igst: win3.nums[0],
        cgst: win3.nums[1],
        sgst: win3.nums[2],
      };
      i = win3.endIdx;
      continue;
    }

    if (
      !table4d1 &&
      win3.nums.length >= 3 &&
      (compact3.includes('4(d)(1)') || lower3.includes('itc reclaimed which was reversed'))
    ) {
      table4d1 = {
        taxableValue: 0,
        igst: win3.nums[0],
        cgst: win3.nums[1],
        sgst: win3.nums[2],
      };
      i = win3.endIdx;
      continue;
    }

    if (
      !table4c &&
      win3.nums.length >= 3 &&
      (compact3.includes('4(c)') || lower3.includes('net itc available'))
    ) {
      table4c = {
        taxableValue: 0,
        igst: win3.nums[0],
        cgst: win3.nums[1],
        sgst: win3.nums[2],
      };
      section4State = '4d';
      i = win3.endIdx;
      continue;
    }
  }

  if (!table31a && !table31d && !table4a3 && !table4a5) {
    return null;
  }

  const resolvedMonth = extractPdfPeriodMonth(lines, fallbackMonthKey, fileName);
  const final4a3 = table4a3 ?? emptyBreakdown();
  const final4a5 = table4a5 ?? emptyBreakdown();
  const finalized = finalizeGstr3bReversalAndNet(
    final4a3,
    final4a5,
    table4b1 ?? emptyBreakdown(),
    table4b2 ?? emptyBreakdown(),
    table4c,
  );
  const taxPayment3b = extractGstr3bPaymentDetailsFromPdf(lines);
  return {
    monthKey: resolvedMonth,
    periodLabel: getMonthMeta(resolvedMonth).monthLabel,
    table31a: table31a ?? emptyBreakdown(),
    table31d: table31d ?? emptyBreakdown(),
    table4a3: final4a3,
    table4a5: final4a5,
    table4b1: finalized.table4b1,
    table4b2: finalized.table4b2,
    table4c: finalized.table4c,
    table4d1: table4d1 ?? emptyBreakdown(),
    creditNoteItc: emptyBreakdown(),
    taxPayment3b,
  };
}

export async function extractGstr3bFile(
  buffer: Buffer,
  fileName: string,
  mimeType?: string,
  fallbackMonthKey?: string,
): Promise<Gstr3bExtraction> {
  const format = detectFileFormat(fileName, mimeType);
  if (format === 'spreadsheet') {
    const isCsv = fileName.toLowerCase().endsWith('.csv');
    const wb = XLSX.read(buffer, isCsv ? { type: 'buffer', raw: true } : { type: 'buffer', cellDates: false });
    const deterministic = tryDeterministicGstr3bSpreadsheet(wb, fallbackMonthKey, fileName);
    if (deterministic) return deterministic;

    const csvText = workbookToTextPreview(wb);
    const parsed = await callGeminiStructuredJson(
      `${GSTR3B_PROMPT}\n\nFilename: "${fileName}"\nSpreadsheet / CSV content:\n${csvText}`,
      GSTR3B_SCHEMA,
      `GSTR-3B "${fileName}"`,
      'spreadsheet missing standard Table 3.1 / Table 4 labels',
    );
    return normalizeGstr3bParsed(parsed, fallbackMonthKey, fileName);
  }

  const pdfLines = await extractPdfTextLines(buffer);
  const deterministicPdf = tryDeterministicGstr3bPdf(pdfLines, fallbackMonthKey, fileName);
  if (deterministicPdf) return deterministicPdf;

  const parsed = await callGeminiStructuredJson(
    [
      { type: 'document', mime_type: 'application/pdf', data: buffer.toString('base64') },
      { type: 'text', text: `${GSTR3B_PROMPT}\n\nFilename context: "${fileName}"` },
    ],
    GSTR3B_SCHEMA,
    `GSTR-3B PDF "${fileName}"`,
    pdfDiagnosticHint(pdfLines),
  );
  return normalizeGstr3bParsed(parsed, fallbackMonthKey, fileName);
}

export interface Gstr1Extraction {
  monthKey: string;
  periodLabel: string;
  totalLiabilityOutward: TaxBreakdown;
  outwardBreakup?: Gstr1OutwardBreakup;
  hsnItems?: HsnSummaryItem[];
}

const GSTR1_SCHEMA = {
  type: 'object',
  properties: {
    entries: {
      type: 'array',
      description: 'One entry per return month present in the GSTR-1 document (usually 1, or multiple if consolidated).',
      items: {
        type: 'object',
        properties: {
          monthKey: { type: 'string', description: 'YYYY-MM format e.g. 2025-04 or 2026-01 for January of FY 2025-26' },
          periodLabel: { type: 'string', description: 'Month YYYY e.g. January 2026' },
          financialYear: { type: 'string', description: 'Financial year shown on return e.g. 2025-26' },
          totalLiabilityOutward: {
            type: 'object',
            properties: {
              taxableValue: { type: 'number' },
              igst: { type: 'number' },
              cgst: { type: 'number' },
              sgst: { type: 'number' },
            },
            required: ['taxableValue', 'igst', 'cgst', 'sgst'],
          },
        },
        required: ['monthKey', 'periodLabel', 'financialYear', 'totalLiabilityOutward'],
      },
    },
  },
  required: ['entries'],
};

const GSTR1_PROMPT = [
  'Extract exact Indian GST GSTR-1 return outward liability summary figures from ALL pages of this document.',
  '1. Identify the Financial Year (e.g. 2025-26) and Tax Period / Month (return monthKey as YYYY-MM and periodLabel like "January 2026"). If the document contains multiple months (e.g. Jan, Feb, Mar), return an item in entries for each month.',
  'CRITICAL Indian FY rule: In Financial Year "2025-26", April–December are 2025 (2025-04 to 2025-12), while January, February, and March are calendar year 2026 ("2026-01", "2026-02", "2026-03"), NOT 2025!',
  '2. Scan ALL pages carefully (often on Page 2 or last summary page) to locate the row "Total Liability (Outward supplies other than Reverse charge)" (or "Total Outward supplies other than Reverse charge"). Do NOT confuse with "Total Liability (Inward supplies liable to reverse charge)".',
  '3. If a summary PDF/sheet only lists individual outward tables without a combined Total Liability row, sum outward taxable supplies excluding reverse charge (B2B + B2CL + Exports + B2CS + net Credit/Debit Notes + net Advances).',
  '4. Extract Value (taxableValue), IGST (igst / Integrated Tax), CGST (cgst / Central Tax), SGST (sgst / State/UT Tax). Return 0 if blank or nil.',
].join('\n');

function normalizeGstr1Entries(
  parsed: Record<string, any>,
  fallbackMonthKey?: string,
  fileName?: string,
): Gstr1Extraction[] {
  const rawList: Array<Record<string, any>> = Array.isArray(parsed.entries)
    ? parsed.entries
    : parsed.totalLiabilityOutward
      ? [parsed]
      : [];

  const mergedByMonth = new Map<string, Gstr1Extraction>();

  for (const item of rawList) {
    const fyHint = parseFinancialYear(String(item.financialYear || item.periodLabel || '')) ?? DEFAULT_FY_2025_26;
    const rawMonth =
      normalizeMonthKey(item.monthKey, fyHint) ||
      normalizeMonthKey(item.periodLabel, fyHint) ||
      extractMonthFromFileName(fileName) ||
      fallbackMonthKey ||
      '2025-04';

    const resolvedMonth = adjustIndianFyMonthKey(rawMonth, {
      financialYear: String(item.financialYear || ''),
      periodLabel: String(item.periodLabel || ''),
      fileName,
      fallbackMonthKey,
    });

    const val: TaxBreakdown = {
      taxableValue: round2(item.totalLiabilityOutward?.taxableValue),
      igst: round2(item.totalLiabilityOutward?.igst),
      cgst: round2(item.totalLiabilityOutward?.cgst),
      sgst: round2(item.totalLiabilityOutward?.sgst),
    };

    const prev = mergedByMonth.get(resolvedMonth);
    mergedByMonth.set(resolvedMonth, {
      monthKey: resolvedMonth,
      periodLabel: getMonthMeta(resolvedMonth).monthLabel,
      totalLiabilityOutward: prev ? addBreakdowns(prev.totalLiabilityOutward, val) : val,
    });
  }

  return Array.from(mergedByMonth.values());
}

function tryDeterministicGstr1Spreadsheet(
  workbook: XLSX.WorkBook,
  fallbackMonthKey?: string,
  fileName?: string,
): Gstr1Extraction[] | null {
  const byMonth = new Map<string, TaxBreakdown>();
  let workbookMonth = '';
  let workbookFy: FinancialYearRange | null = null;

  // Check Read me / first sheet for workbook-level FY & period
  const readmeSheet = findSheetByName(workbook, 'Read me');
  if (readmeSheet) {
    const rmRows = XLSX.utils.sheet_to_json<unknown[]>(readmeSheet, { header: 1, raw: true, defval: '' });
    const rmPeriod = extractPeriodFromRows(rmRows, 25, 'Read me', fileName);
    if (rmPeriod.fy) workbookFy = rmPeriod.fy;
    if (rmPeriod.monthKey) workbookMonth = rmPeriod.monthKey;
  }

  for (const sheetName of workbook.SheetNames) {
    if (sheetName.trim().toLowerCase() === 'read me') continue;

    const rows = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[sheetName], {
      header: 1,
      raw: true,
      defval: '',
    });
    if (rows.length === 0) continue;

    const sheetPeriod = extractPeriodFromRows(rows, 25, sheetName, fileName);
    const activeFy = sheetPeriod.fy ?? workbookFy ?? DEFAULT_FY_2025_26;
    const sheetDefaultMonth =
      sheetPeriod.monthKey || workbookMonth || extractMonthFromFileName(fileName, activeFy) || fallbackMonthKey || '';

    let monthCol = -1;
    let taxableCol = -1;
    let igstCol = -1;
    let cgstCol = -1;
    let sgstCol = -1;

    // Track monthly rows found if the sheet is a Month-by-Month GSTR-1 summary table
    const sheetMonthlyRows: Array<{ monthKey: string; val: TaxBreakdown }> = [];
    let foundExplicitLiabilityRow = false;

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r] || [];
      const lowerRow = row.map((v) => normalizeHeaderCell(v)).join(' ');
      if (!lowerRow) continue;

      let rowMonthCol = -1;
      let rowTaxable = -1;
      let rowIgst = -1;
      let rowCgst = -1;
      let rowSgst = -1;
      row.forEach((cell, idx) => {
        const c = normalizeHeaderCell(cell);
        if (!c || c.length > 55) return;
        if (c === 'month' || c.includes('return period') || c.includes('tax period') || c === 'period') {
          rowMonthCol = idx;
        }
        if (
          c === 'taxable' ||
          c.includes('taxable value') ||
          c.includes('taxable amt') ||
          /^value(?:\s*\(|$)/.test(c)
        ) {
          rowTaxable = idx;
        }
        if ((c.includes('igst') || c.includes('integrated')) && !/\brate\b/.test(c)) rowIgst = idx;
        if ((c.includes('cgst') || c.includes('central')) && !/\brate\b/.test(c)) rowCgst = idx;
        if ((c.includes('sgst') || c.includes('utgst') || c.includes('state/ut') || c.includes('state tax')) && !/\brate\b/.test(c)) {
          rowSgst = idx;
        }
      });

      const headerHits = [rowTaxable, rowIgst, rowCgst, rowSgst].filter((v) => v >= 0).length;
      if (headerHits >= 2) {
        if (rowMonthCol >= 0) monthCol = rowMonthCol;
        taxableCol = rowTaxable;
        igstCol = rowIgst;
        cgstCol = rowCgst;
        sgstCol = rowSgst;
        continue;
      }

      const extractRowBreakdown = (): TaxBreakdown => {
        if (taxableCol >= 0 && igstCol >= 0 && cgstCol >= 0 && sgstCol >= 0) {
          return {
            taxableValue: round2(parseNumeric(row[taxableCol])),
            igst: round2(parseNumeric(row[igstCol])),
            cgst: round2(parseNumeric(row[cgstCol])),
            sgst: round2(parseNumeric(row[sgstCol])),
          };
        }
        const nums = row
          .map((v) => (typeof v === 'number' || /^[\d,.-]+$/.test(String(v ?? '').trim()) ? parseNumeric(v) : null))
          .filter((v): v is number => v !== null);
        return nums.length >= 4
          ? { taxableValue: round2(nums[0]), igst: round2(nums[1]), cgst: round2(nums[2]), sgst: round2(nums[3]) }
          : emptyBreakdown();
      };

      const isOutwardTotalLiability =
        (lowerRow.includes('total liability') &&
          !lowerRow.includes('inward') &&
          !(lowerRow.includes('reverse charge') && !lowerRow.includes('other than reverse charge'))) ||
        lowerRow.includes('outward supplies other than reverse charge');

      if (isOutwardTotalLiability) {
        foundExplicitLiabilityRow = true;
        const rowMonthRaw = monthCol >= 0 ? normalizeMonthKey(row[monthCol], activeFy) : null;
        const resolvedMonth =
          (rowMonthRaw ? adjustIndianFyMonthKey(rowMonthRaw, { fileName, fallbackMonthKey }) : null) ||
          sheetDefaultMonth ||
          '2025-04';
        const out = extractRowBreakdown();
        byMonth.set(resolvedMonth, addBreakdowns(byMonth.get(resolvedMonth) ?? emptyBreakdown(), out));
        continue;
      }

      // If this sheet has a Month/Period column and tax columns, also collect monthly summary rows
      if (monthCol >= 0 && headerHits === 0 && (taxableCol >= 0 || igstCol >= 0 || cgstCol >= 0 || sgstCol >= 0)) {
        const firstCell = normalizeHeaderCell(row[monthCol]);
        if (firstCell && !firstCell.includes('total') && !firstCell.includes('grand')) {
          const mkRaw = normalizeMonthKey(row[monthCol], activeFy);
          if (mkRaw) {
            const mk = adjustIndianFyMonthKey(mkRaw, { fileName, fallbackMonthKey });
            const out = extractRowBreakdown();
            if (out.taxableValue !== 0 || out.igst !== 0 || out.cgst !== 0 || out.sgst !== 0) {
              sheetMonthlyRows.push({ monthKey: mk, val: out });
            }
          }
        }
      }
    }

    if (!foundExplicitLiabilityRow && sheetMonthlyRows.length > 0) {
      for (const item of sheetMonthlyRows) {
        byMonth.set(item.monthKey, addBreakdowns(byMonth.get(item.monthKey) ?? emptyBreakdown(), item.val));
      }
    }
  }

  // Extract tab-level outward breakup & Table 17 HSN summary whenever GSTR-1 tabs (b2b, b2cl, b2cs, exp, cdnr, exemp, hsn) exist
  const breakupByMonth = new Map<string, Gstr1OutwardBreakup>();
  const hsnItems: HsnSummaryItem[] = [];
  const needTotalFromTabs = byMonth.size === 0;
  const gstr1OutwardTabs = /^(?:b2b|b2ba|b2cl|b2cla|b2cs|b2csa|exp|expa|cdnr|cdnra|cdnur|cdnura|at|atadj|exemp|hsn)$/i;

  const getOrInitBreakup = (mk: string) => {
    let b = breakupByMonth.get(mk);
    if (!b) {
      b = emptyGstr1Breakup();
      breakupByMonth.set(mk, b);
    }
    return b;
  };

  for (const sheetName of workbook.SheetNames) {
    const rawLowerTab = sheetName.trim().toLowerCase();
    const cleanTab = rawLowerTab.split(/[\s_(-]/)[0];
    if (!gstr1OutwardTabs.test(cleanTab) && !gstr1OutwardTabs.test(rawLowerTab)) {
      continue;
    }
    const rows = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[sheetName], {
      header: 1,
      raw: true,
      defval: '',
    });
    if (rows.length <= 1) continue;

    // Handle HSN tab -> GSTR-9 Table 17 Outward HSN Summary
    if (cleanTab === 'hsn') {
      let hdrRow = -1;
      let hsnCol = -1;
      let descCol = -1;
      let uqcCol = -1;
      let qtyCol = -1;
      let taxValCol = -1;
      let rateCol = -1;
      let igstCol = -1;
      let cgstCol = -1;
      let sgstCol = -1;
      for (let r = 0; r < Math.min(12, rows.length); r++) {
        const row = rows[r] || [];
        let hits = 0;
        let cHsn = -1, cDesc = -1, cUqc = -1, cQty = -1, cTv = -1, cRate = -1, cI = -1, cC = -1, cS = -1;
        row.forEach((cell, idx) => {
          const c = normalizeHeaderCell(cell);
          if (!c) return;
          if (c === 'hsn' || c.includes('hsn')) { cHsn = idx; hits++; }
          if (c.includes('description')) cDesc = idx;
          if (c === 'uqc' || c.includes('uqc')) cUqc = idx;
          if (c.includes('quantity') || c === 'qty') cQty = idx;
          if (c.includes('taxable')) { cTv = idx; hits++; }
          if (c === 'rate' || c.includes('rate of tax')) cRate = idx;
          if (c.includes('integrated') || c === 'igst') { cI = idx; hits++; }
          if (c.includes('central') || c === 'cgst') cC = idx;
          if (c.includes('state') || c === 'sgst') cS = idx;
        });
        if (hits >= 2 && cHsn >= 0) {
          hdrRow = r;
          hsnCol = cHsn; descCol = cDesc; uqcCol = cUqc; qtyCol = cQty;
          taxValCol = cTv; rateCol = cRate; igstCol = cI; cgstCol = cC; sgstCol = cS;
          break;
        }
      }
      if (hdrRow >= 0 && taxValCol >= 0) {
        for (let r = hdrRow + 1; r < rows.length; r++) {
          const row = rows[r] || [];
          if (row.every((v) => v === '' || v === null || v === undefined)) continue;
          if (isTotalOrColumnNumberRow(row)) continue;
          const hsnCode = String(row[hsnCol] ?? '').trim();
          if (!hsnCode) continue;
          const taxableValue = round2(parseNumeric(row[taxValCol]));
          const igst = igstCol >= 0 ? round2(parseNumeric(row[igstCol])) : 0;
          const cgst = cgstCol >= 0 ? round2(parseNumeric(row[cgstCol])) : 0;
          const sgst = sgstCol >= 0 ? round2(parseNumeric(row[sgstCol])) : 0;
          if (taxableValue === 0 && igst === 0 && cgst === 0 && sgst === 0) continue;
          hsnItems.push({
            hsnCode,
            description: descCol >= 0 ? String(row[descCol] ?? '').trim() : '',
            uqc: uqcCol >= 0 ? String(row[uqcCol] ?? '').trim() : 'NOS',
            totalQuantity: qtyCol >= 0 ? round2(parseNumeric(row[qtyCol])) : 0,
            taxableValue,
            taxRate: rateCol >= 0 ? round2(parseNumeric(row[rateCol])) : 0,
            igst,
            cgst,
            sgst,
            totalTax: round2(igst + cgst + sgst),
          });
        }
      }
      continue;
    }

    // Handle EXEMP (Exempt/Nil/Non-GST) -> GSTR-9 Table 5A–5F / 5M
    if (cleanTab === 'exemp') {
      let exVal = 0;
      for (let r = 0; r < rows.length; r++) {
        const row = rows[r] || [];
        if (isTotalOrColumnNumberRow(row)) continue;
        const text = row.map((v) => normalizeHeaderCell(v)).join(' ');
        if (text.includes('nil rated') || text.includes('exempted') || text.includes('non-gst')) {
          for (const cell of row) {
            if (typeof cell === 'number' || /^\d[\d,.]*$/.test(String(cell ?? '').trim())) {
              exVal = round2(exVal + parseNumeric(cell));
            }
          }
        }
      }
      if (exVal > 0) {
        const exPeriod = extractPeriodFromRows(rows, 3, sheetName, fileName);
        const exFy = exPeriod.fy ?? workbookFy ?? DEFAULT_FY_2025_26;
        const exMonth =
          exPeriod.monthKey || workbookMonth || extractMonthFromFileName(fileName, exFy) || fallbackMonthKey || '2025-04';
        const b = getOrInitBreakup(exMonth);
        b.exemptNil = addBreakdowns(b.exemptNil, { taxableValue: exVal, igst: 0, cgst: 0, sgst: 0 });
      }
      continue;
    }

    const { headerRowIdx, taxableCol, igstCol, cgstCol, sgstCol, periodCol } = findGstr2bHeaderAndCols(rows);
    if (taxableCol === -1 && igstCol === -1 && cgstCol === -1 && sgstCol === -1) continue;

    const sheetPeriod = extractPeriodFromRows(rows, Math.max(1, headerRowIdx), sheetName, fileName);
    const activeFy = sheetPeriod.fy ?? workbookFy ?? DEFAULT_FY_2025_26;
    const defaultMonth =
      sheetPeriod.monthKey || workbookMonth || extractMonthFromFileName(fileName, activeFy) || fallbackMonthKey || '2025-04';

    let noteTypeCol = -1;
    const hdr = rows[Math.max(0, headerRowIdx)] || [];
    hdr.forEach((cell, idx) => {
      const c = normalizeHeaderCell(cell);
      if (noteTypeCol === -1 && (c.includes('note type') || c.includes('document type'))) noteTypeCol = idx;
    });

    const isCreditTab = cleanTab === 'cdnr' || cleanTab === 'cdnra' || cleanTab === 'cdnur' || cleanTab === 'cdnura';
    const isAdjTab = cleanTab === 'atadj';

    for (let r = Math.max(1, headerRowIdx + 1); r < rows.length; r++) {
      const row = rows[r] || [];
      if (row.every((v) => v === '' || v === null || v === undefined)) continue;
      if (isTotalOrColumnNumberRow(row)) continue;

      const taxable = taxableCol >= 0 ? parseNumeric(row[taxableCol]) : 0;
      const igst = igstCol >= 0 ? parseNumeric(row[igstCol]) : 0;
      const cgst = cgstCol >= 0 ? parseNumeric(row[cgstCol]) : 0;
      const sgst = sgstCol >= 0 ? parseNumeric(row[sgstCol]) : 0;
      if (taxable === 0 && igst === 0 && cgst === 0 && sgst === 0) continue;

      const noteType = noteTypeCol >= 0 ? normalizeHeaderCell(row[noteTypeCol]) : '';
      const isDebitNote = noteType === 'd' || noteType === 'dn' || noteType.includes('debit');
      const sign = (isCreditTab && !isDebitNote) || isAdjTab ? -1 : 1;

      let mk = defaultMonth;
      if (periodCol >= 0 && row[periodCol]) {
        const m = normalizeMonthKey(row[periodCol], activeFy);
        if (m) mk = adjustIndianFyMonthKey(m, { fileName, fallbackMonthKey });
      }

      const rawEntry: TaxBreakdown = {
        taxableValue: round2(Math.abs(taxable)),
        igst: round2(Math.abs(igst)),
        cgst: round2(Math.abs(cgst)),
        sgst: round2(Math.abs(sgst)),
      };
      const signedEntry: TaxBreakdown = {
        taxableValue: round2(sign * taxable),
        igst: round2(sign * igst),
        cgst: round2(sign * cgst),
        sgst: round2(sign * sgst),
      };

      const bk = getOrInitBreakup(mk);
      if (cleanTab === 'b2b') bk.b2b = addBreakdowns(bk.b2b, rawEntry);
      else if (cleanTab === 'b2cl' || cleanTab === 'b2cs') bk.b2c = addBreakdowns(bk.b2c, rawEntry);
      else if (cleanTab === 'exp') bk.exports = addBreakdowns(bk.exports, rawEntry);
      else if (cleanTab === 'at') bk.advances = addBreakdowns(bk.advances, rawEntry);
      else if (cleanTab === 'atadj') bk.amendmentsMinus = addBreakdowns(bk.amendmentsMinus, rawEntry);
      else if (isCreditTab) {
        if (isDebitNote) bk.debitNotes = addBreakdowns(bk.debitNotes, rawEntry);
        else bk.creditNotes = addBreakdowns(bk.creditNotes, rawEntry);
      } else if (cleanTab.endsWith('a')) {
        bk.amendmentsPlus = addBreakdowns(bk.amendmentsPlus, rawEntry);
      }

      if (needTotalFromTabs) {
        byMonth.set(mk, addBreakdowns(byMonth.get(mk) ?? emptyBreakdown(), signedEntry));
      }
    }
  }

  if (byMonth.size === 0) return null;

  const sorted = Array.from(byMonth.entries()).sort(([a], [b]) => a.localeCompare(b));
  return sorted.map(([monthKey, totalLiabilityOutward], idx) => ({
    monthKey,
    periodLabel: getMonthMeta(monthKey).monthLabel,
    totalLiabilityOutward,
    outwardBreakup: breakupByMonth.get(monthKey),
    hsnItems: idx === 0 && hsnItems.length > 0 ? hsnItems : undefined,
  }));
}

function pickGstr1RowNumbers(nums: number[], hasInvoiceValueCol: boolean): TaxBreakdown {
  // GST Portal section Total rows typically appear as:
  // 7 nums: [records, totalInvoiceVal, taxableVal, igst, cgst, sgst, cess]
  // 6 nums: [totalInvoiceVal, taxableVal, igst, cgst, sgst, cess] OR [records, taxableVal, igst, cgst, sgst, cess]
  // 5 nums: [taxableVal, igst, cgst, sgst, cess] OR [totalInvoiceVal, taxableVal, igst, cgst, sgst]
  // 4 nums: [taxableVal, igst, cgst, sgst]
  if (nums.length >= 7) {
    return { taxableValue: nums[2], igst: nums[3], cgst: nums[4], sgst: nums[5] };
  }
  if (nums.length === 6) {
    const startIdx = hasInvoiceValueCol || nums[0] > nums[1] + nums[2] + nums[3] + nums[4] - 5 || nums[0] <= 5000 ? 1 : 0;
    return { taxableValue: nums[startIdx], igst: nums[startIdx + 1], cgst: nums[startIdx + 2], sgst: nums[startIdx + 3] };
  }
  if (nums.length === 5) {
    if (hasInvoiceValueCol && Math.abs(nums[0] - (nums[1] + nums[2] + nums[3] + nums[4])) <= Math.max(5, nums[1] * 0.02)) {
      return { taxableValue: nums[1], igst: nums[2], cgst: nums[3], sgst: nums[4] };
    }
    return { taxableValue: nums[0], igst: nums[1], cgst: nums[2], sgst: nums[3] };
  }
  return { taxableValue: nums[0], igst: nums[1], cgst: nums[2], sgst: nums[3] };
}

function tryDeterministicGstr1Pdf(
  lines: string[],
  fallbackMonthKey?: string,
  fileName?: string,
): Gstr1Extraction[] | null {
  if (lines.length === 0) return null;

  const resolvedMonth = extractPdfPeriodMonth(lines, fallbackMonthKey, fileName);
  const fyHint = parseFinancialYear(lines.slice(0, 45).join(' ')) ?? DEFAULT_FY_2025_26;
  let foundExplicitTotal: TaxBreakdown | null = null;

  // Pass 1: Look for explicit "Total Liability (Outward supplies other than Reverse charge)"
  for (let i = 0; i < lines.length; i++) {
    const win = collectPdfRowWindow(lines, i, {
      maxLookahead: 3,
      stopPattern: /^(?:total liability|table\s|\d+[a-c]?\s*-)/i,
      minNumbers: 4,
      allowBlankDashes: true,
    });
    if (win.nums.length < 4) continue;
    const lower = win.text.toLowerCase();

    const isOutwardTotal =
      (lower.includes('total liability') &&
        !lower.includes('inward') &&
        !(lower.includes('reverse charge') && !lower.includes('other than reverse charge'))) ||
      lower.includes('outward supplies other than reverse charge');

    if (isOutwardTotal) {
      const val = pickGstr1RowNumbers(win.nums, lower.includes('invoice value'));
      foundExplicitTotal = foundExplicitTotal ? addBreakdowns(foundExplicitTotal, val) : val;
      i = win.endIdx;
    }
  }

  // Pass 2: Official GST Portal section-by-section GSTR-1 PDF (also extracts GSTR-9 Table 4A..4L & 5M breakup)
  let currentSection: 'b2b' | 'b2c' | 'exp' | 'sez' | 'deemed' | 'adv' | 'cdnr' | 'dn' | 'amd' | 'adv_adj' | 'exemp' | 'hsn' | 'ignore' | null = null;
  let currentHasInvoiceValCol = false;
  let sectionTotal = emptyBreakdown();
  let sectionHits = 0;
  const pdfBreakup = emptyGstr1Breakup();

  for (let i = 0; i < lines.length; i++) {
    const lower = lines[i].toLowerCase().trim();
    if (!lower) continue;

    if (lower.includes('invoice value') || lower.includes('total value')) {
      currentHasInvoiceValCol = true;
    }

    if (/^(?:4a|4b|4c|6c)\b/.test(lower) || lower.includes('taxable outward supplies made to registered')) {
      currentSection = 'b2b';
      currentHasInvoiceValCol = lower.includes('invoice value');
    } else if (/^(?:5a|5b|7a?|7)\b/.test(lower) || lower.includes('taxable outward inter-state supplies') || lower.includes('b2cs') || lower.includes('taxable supplies (net of debit notes')) {
      currentSection = 'b2c';
      currentHasInvoiceValCol = lower.includes('invoice value');
    } else if (/^6a\b/.test(lower) || lower.includes('exports (with/without payment')) {
      currentSection = 'exp';
      currentHasInvoiceValCol = lower.includes('invoice value');
    } else if (/^6b\b/.test(lower) || lower.includes('supplies made to sez')) {
      currentSection = 'sez';
      currentHasInvoiceValCol = lower.includes('invoice value');
    } else if (/^11a\b/.test(lower)) {
      currentSection = 'adv';
      currentHasInvoiceValCol = false;
    } else if (/^9b\b/.test(lower) || lower.includes('credit / debit notes') || lower.includes('credit/debit notes')) {
      currentSection = lower.includes('debit') && !lower.includes('credit') ? 'dn' : 'cdnr';
      currentHasInvoiceValCol = false;
    } else if (/^(?:9a|9c)\b/.test(lower)) {
      currentSection = 'amd';
      currentHasInvoiceValCol = false;
    } else if (/^11b\b/.test(lower) || lower.includes('adjustment of advances')) {
      currentSection = 'adv_adj';
    } else if (/^8\b/.test(lower) || lower.includes('nil rated')) {
      currentSection = 'exemp';
    } else if (/^(?:12|13)\b/.test(lower) || lower.includes('hsn-wise summary') || lower.includes('documents issued')) {
      currentSection = 'ignore';
    }

    if (currentSection && currentSection !== 'ignore' && (/^total\b/i.test(lower) || lower.includes('sub-total') || lower.includes('total taxable'))) {
      const nums = extractTrailingPdfNumbers(lines[i]);
      if (nums.length >= 4) {
        const val = pickGstr1RowNumbers(nums, currentHasInvoiceValCol);
        const absVal: TaxBreakdown = {
          taxableValue: round2(Math.abs(val.taxableValue)),
          igst: round2(Math.abs(val.igst)),
          cgst: round2(Math.abs(val.cgst)),
          sgst: round2(Math.abs(val.sgst)),
        };
        if (currentSection === 'exemp') {
          pdfBreakup.exemptNil = addBreakdowns(pdfBreakup.exemptNil, absVal);
          continue;
        }
        if (currentSection === 'b2b') pdfBreakup.b2b = addBreakdowns(pdfBreakup.b2b, absVal);
        else if (currentSection === 'b2c') pdfBreakup.b2c = addBreakdowns(pdfBreakup.b2c, absVal);
        else if (currentSection === 'exp') pdfBreakup.exports = addBreakdowns(pdfBreakup.exports, absVal);
        else if (currentSection === 'sez') pdfBreakup.sez = addBreakdowns(pdfBreakup.sez, absVal);
        else if (currentSection === 'adv') pdfBreakup.advances = addBreakdowns(pdfBreakup.advances, absVal);
        else if (currentSection === 'dn') pdfBreakup.debitNotes = addBreakdowns(pdfBreakup.debitNotes, absVal);
        else if (currentSection === 'cdnr') {
          if (val.taxableValue < 0 || val.igst < 0 || val.cgst < 0 || val.sgst < 0) {
            pdfBreakup.creditNotes = addBreakdowns(pdfBreakup.creditNotes, absVal);
          } else {
            pdfBreakup.creditNotes = addBreakdowns(pdfBreakup.creditNotes, absVal);
          }
        } else if (currentSection === 'adv_adj') {
          pdfBreakup.amendmentsMinus = addBreakdowns(pdfBreakup.amendmentsMinus, absVal);
        } else if (currentSection === 'amd') {
          pdfBreakup.amendmentsPlus = addBreakdowns(pdfBreakup.amendmentsPlus, absVal);
        }

        const sign = currentSection === 'adv_adj' ? -1 : 1;
        const effectiveSign =
          currentSection === 'cdnr' && val.taxableValue > 0 && (val.igst >= 0 && val.cgst >= 0 && val.sgst >= 0) ? -1 : sign;
        sectionTotal = addBreakdowns(sectionTotal, {
          taxableValue: effectiveSign * val.taxableValue,
          igst: effectiveSign * val.igst,
          cgst: effectiveSign * val.cgst,
          sgst: effectiveSign * val.sgst,
        });
        sectionHits++;
      }
    }
  }

  if (foundExplicitTotal) {
    return [
      {
        monthKey: resolvedMonth,
        periodLabel: getMonthMeta(resolvedMonth).monthLabel,
        totalLiabilityOutward: foundExplicitTotal,
        outwardBreakup: sectionHits > 0 ? pdfBreakup : undefined,
      },
    ];
  }

  if (sectionHits > 0) {
    return [
      {
        monthKey: resolvedMonth,
        periodLabel: getMonthMeta(resolvedMonth).monthLabel,
        totalLiabilityOutward: sectionTotal,
        outwardBreakup: pdfBreakup,
      },
    ];
  }

  // Pass 3: Consolidated Multi-Month GSTR-1 Summary PDF table (lines starting with month names)
  const monthlyEntries = new Map<string, TaxBreakdown>();
  for (const line of lines) {
    const lower = line.toLowerCase();
    if (lower.includes('total') || lower.includes('generation') || lower.includes('filing')) continue;
    const mMatch = line.match(/^(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)(?:\s*[-/]?\s*\d{2,4})?\b/i);
    if (!mMatch) continue;
    const nums = extractTrailingPdfNumbers(line);
    if (nums.length >= 4) {
      const mkRaw = normalizeMonthKey(mMatch[0], fyHint);
      if (mkRaw) {
        const mk = adjustIndianFyMonthKey(mkRaw, { fileName, fallbackMonthKey });
        const val = pickGstr1RowNumbers(nums, false);
        monthlyEntries.set(mk, addBreakdowns(monthlyEntries.get(mk) ?? emptyBreakdown(), val));
      }
    }
  }

  if (monthlyEntries.size > 0) {
    return Array.from(monthlyEntries.entries())
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([monthKey, totalLiabilityOutward]) => ({
        monthKey,
        periodLabel: getMonthMeta(monthKey).monthLabel,
        totalLiabilityOutward,
      }));
  }

  return null;
}

export async function extractGstr1File(
  buffer: Buffer,
  fileName: string,
  mimeType?: string,
  fallbackMonthKey?: string,
): Promise<Gstr1Extraction[]> {
  const format = detectFileFormat(fileName, mimeType);
  if (format === 'spreadsheet') {
    const isCsv = fileName.toLowerCase().endsWith('.csv');
    const wb = XLSX.read(buffer, isCsv ? { type: 'buffer', raw: true } : { type: 'buffer', cellDates: false });
    const deterministic = tryDeterministicGstr1Spreadsheet(wb, fallbackMonthKey, fileName);
    if (deterministic && deterministic.length > 0) return deterministic;

    const csvText = workbookToTextPreview(wb);
    const parsed = await callGeminiStructuredJson(
      `${GSTR1_PROMPT}\n\nFilename: "${fileName}"\nSpreadsheet / CSV content:\n${csvText}`,
      GSTR1_SCHEMA,
      `GSTR-1 "${fileName}"`,
      'spreadsheet missing standard GSTR-1 Total Liability / section tabs',
    );
    return normalizeGstr1Entries(parsed, fallbackMonthKey, fileName);
  }

  const pdfLines = await extractPdfTextLines(buffer);
  const deterministicPdf = tryDeterministicGstr1Pdf(pdfLines, fallbackMonthKey, fileName);
  if (deterministicPdf && deterministicPdf.length > 0) return deterministicPdf;

  const parsed = await callGeminiStructuredJson(
    [
      { type: 'document', mime_type: 'application/pdf', data: buffer.toString('base64') },
      { type: 'text', text: `${GSTR1_PROMPT}\n\nFilename context: "${fileName}"` },
    ],
    GSTR1_SCHEMA,
    `GSTR-1 PDF "${fileName}"`,
    pdfDiagnosticHint(pdfLines),
  );
  return normalizeGstr1Entries(parsed, fallbackMonthKey, fileName);
}

function findSheetByName(
  workbook: XLSX.WorkBook,
  targetName: string,
  excludeTerms: string[] = [],
): XLSX.WorkSheet | null {
  const targetLower = targetName.toLowerCase();
  const exact = workbook.SheetNames.find((n) => n.trim().toLowerCase() === targetLower);
  if (exact) return workbook.Sheets[exact];
  const fuzzy = workbook.SheetNames.find((n) => {
    const lower = n.trim().toLowerCase();
    return lower.includes(targetLower) && !excludeTerms.some((term) => lower.includes(term));
  });
  if (fuzzy) return workbook.Sheets[fuzzy];
  return null;
}

function findGstr2bHeaderAndCols(rows: unknown[][], maxScanRows = 50): {
  headerRowIdx: number;
  taxableCol: number;
  igstCol: number;
  cgstCol: number;
  sgstCol: number;
  periodCol: number;
} {
  const maxScan = Math.min(maxScanRows, rows.length);

  const countDistinctCols = (...cols: number[]) => new Set(cols.filter((v) => v >= 0)).size;

  const isInstructionFieldRow = (row: unknown[]) => {
    const joined = row.slice(0, 6).map((v) => normalizeHeaderCell(v)).filter(Boolean).join(' ');
    return (
      joined.includes('field name') ||
      joined.includes('worksheet name') ||
      joined.includes('gstr-2b table reference')
    );
  };

  const scanRowCols = (row: unknown[]) => {
    let taxable = -1;
    let igst = -1;
    let cgst = -1;
    let sgst = -1;
    let period = -1;
    if (isInstructionFieldRow(row)) return { taxable, igst, cgst, sgst, period };
    for (let c = 0; c < row.length; c++) {
      const cell = normalizeHeaderCell(row[c]);
      if (!cell || cell.length > 75) continue;
      if (
        taxable === -1 &&
        (cell.includes('taxable') || /^value(?:\s*\(|$)/.test(cell)) &&
        !/\brate\b/.test(cell) &&
        !cell.includes('non-taxable') &&
        !cell.includes('non taxable') &&
        !cell.includes('invoice value')
      ) {
        taxable = c;
      }
      if (
        igst === -1 &&
        (cell.includes('igst') || cell.includes('integrated') || /\bi\.?\s*tax\b/.test(cell)) &&
        !/\brate\b/.test(cell)
      ) {
        igst = c;
      }
      if (
        cgst === -1 &&
        (cell.includes('cgst') || cell.includes('central') || /\bc\.?\s*tax\b/.test(cell)) &&
        !/\brate\b/.test(cell)
      ) {
        cgst = c;
      }
      if (
        sgst === -1 &&
        (cell.includes('sgst') || cell.includes('utgst') || cell.includes('state/ut') || cell.includes('state tax') || /\bs\.?\s*tax\b/.test(cell)) &&
        !/\brate\b/.test(cell)
      ) {
        sgst = c;
      }
      if (
        period === -1 &&
        (cell.includes('return period') ||
          cell.includes('tax period') ||
          cell.includes('gstr-2b period') ||
          cell === 'period' ||
          cell === 'month') &&
        !cell.includes('gstr-1') &&
        !cell.includes('iff') &&
        !cell.includes('gstr-5')
      ) {
        period = c;
      }
    }
    return { taxable, igst, cgst, sgst, period };
  };

  // Prefer the first genuine multi-column header block (or 2-row merged header pair r & r+1)
  let best = { headerRowIdx: -1, taxableCol: -1, igstCol: -1, cgstCol: -1, sgstCol: -1, periodCol: -1, score: 0 };

  for (let r = 0; r < maxScan; r++) {
    if (best.score >= 3 && r > best.headerRowIdx + 2) break;
    const cur = scanRowCols(rows[r] || []);
    const next = r + 1 < maxScan ? scanRowCols(rows[r + 1] || []) : null;

    // Single row check (must map to distinct columns!)
    const curHits = countDistinctCols(cur.taxable, cur.igst, cur.cgst, cur.sgst);
    if (curHits >= 2 && curHits >= best.score) {
      best = {
        headerRowIdx: r,
        taxableCol: cur.taxable,
        igstCol: cur.igst,
        cgstCol: cur.cgst,
        sgstCol: cur.sgst,
        periodCol: cur.period,
        score: curHits,
      };
    }

    // Two-row merged header check (e.g. Row 5 has Taxable Value, Row 6 has Integrated/Central/State Tax)
    if (next) {
      const combTaxable = next.taxable >= 0 ? next.taxable : cur.taxable;
      const combIgst = next.igst >= 0 ? next.igst : cur.igst;
      const combCgst = next.cgst >= 0 ? next.cgst : cur.cgst;
      const combSgst = next.sgst >= 0 ? next.sgst : cur.sgst;
      const combPeriod = next.period >= 0 ? next.period : cur.period;
      const combHits = countDistinctCols(combTaxable, combIgst, combCgst, combSgst);
      if (combHits >= 2 && combHits > best.score) {
        best = {
          headerRowIdx: next.igst >= 0 || next.cgst >= 0 || next.sgst >= 0 || next.taxable >= 0 ? r + 1 : r,
          taxableCol: combTaxable,
          igstCol: combIgst,
          cgstCol: combCgst,
          sgstCol: combSgst,
          periodCol: combPeriod,
          score: combHits,
        };
      }
    }
  }

  return {
    headerRowIdx: best.headerRowIdx,
    taxableCol: best.taxableCol,
    igstCol: best.igstCol,
    cgstCol: best.cgstCol,
    sgstCol: best.sgstCol,
    periodCol: best.periodCol,
  };
}

function isTotalOrColumnNumberRow(row: unknown[]): boolean {
  const nonEmpty = row
    .slice(0, 12)
    .map((v) => normalizeHeaderCell(v))
    .filter(Boolean);
  if (nonEmpty.length === 0) return false;

  // GST portal column number rows like (1), (2), (3), ...
  if (nonEmpty.length >= 3 && nonEmpty.every((cell) => /^\(\d+\)$/.test(cell))) {
    return true;
  }

  // Bare sequential column-number rows like 1, 2, 3, 4, ...
  if (
    nonEmpty.length >= 4 &&
    nonEmpty.every((cell, i) => /^\d+$/.test(cell) && Number(cell) === i + 1)
  ) {
    return true;
  }

  // Exact summary labels (avoid falsely skipping suppliers like "Total Energies" or "Total Logistics")
  return nonEmpty.slice(0, 8).some((cell) =>
    /^(total|grand\s*total|sub\s*-?\s*total|total\s+value|total\s+taxable(?:\s+value)?)$/.test(cell),
  );
}

export interface ExtractedInvoiceRow {
  monthKey: string;
  docNo: string;
  date: string;
  partyName: string;
  gstin: string;
  voucherType?: string;
  isCreditNote: boolean;
  isIneligible?: boolean;
  taxableValue: number;
  igst: number;
  cgst: number;
  sgst: number;
}

function findPortalMetadataCols(rows: unknown[][], headerRowIdx: number): {
  gstinCol: number;
  partyCol: number;
  docNoCol: number;
  dateCol: number;
} {
  let gstinCol = -1;
  let partyCol = -1;
  let docNoCol = -1;
  let dateCol = -1;
  for (let r = Math.max(0, headerRowIdx - 1); r <= Math.min(rows.length - 1, headerRowIdx + 1); r++) {
    const row = rows[r] || [];
    for (let c = 0; c < row.length; c++) {
      const cell = normalizeHeaderCell(row[c]);
      if (!cell || cell.length > 60) continue;
      if (gstinCol === -1 && (cell.includes('gstin') || cell.includes('uin'))) gstinCol = c;
      if (
        partyCol === -1 &&
        (cell.includes('trade/legal') ||
          cell.includes('legal name') ||
          cell.includes('supplier name') ||
          cell.includes('party') ||
          cell.includes('particular'))
      ) {
        partyCol = c;
      }
      if (
        docNoCol === -1 &&
        (cell.includes('invoice number') ||
          cell.includes('invoice no') ||
          cell.includes('note number') ||
          cell.includes('note no') ||
          cell.includes('doc no') ||
          cell.includes('document no') ||
          cell.includes('voucher no') ||
          cell.includes('vch no'))
      ) {
        docNoCol = c;
      }
      if (
        dateCol === -1 &&
        (cell === 'date' ||
          cell.includes('invoice date') ||
          cell.includes('note date') ||
          cell.includes('doc date') ||
          cell.includes('voucher date'))
      ) {
        dateCol = c;
      }
    }
  }
  return { gstinCol, partyCol, docNoCol, dateCol };
}

function formatExcelDateScalar(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const dd = String(raw.getUTCDate()).padStart(2, '0');
    const mm = String(raw.getUTCMonth() + 1).padStart(2, '0');
    const yy = raw.getUTCFullYear();
    return `${dd}-${mm}-${yy}`;
  }
  if (typeof raw === 'number' && raw > 25000 && raw < 80000) {
    const utcDate = new Date(Date.UTC(1899, 11, 30) + Math.floor(raw) * 86400000);
    if (!Number.isNaN(utcDate.getTime())) {
      const dd = String(utcDate.getUTCDate()).padStart(2, '0');
      const mm = String(utcDate.getUTCMonth() + 1).padStart(2, '0');
      return `${dd}-${mm}-${utcDate.getUTCFullYear()}`;
    }
  }
  return String(raw).trim();
}

function findGstr2bNoteAndFlagsCols(
  rows: unknown[][],
  headerRowIdx: number,
): { noteTypeCol: number; itcAvailCol: number; rcmCol: number } {
  let noteTypeCol = -1;
  let itcAvailCol = -1;
  let rcmCol = -1;
  for (let r = Math.max(0, headerRowIdx - 1); r <= Math.min(rows.length - 1, headerRowIdx + 1); r++) {
    const row = rows[r] || [];
    for (let c = 0; c < row.length; c++) {
      const cell = normalizeHeaderCell(row[c]);
      if (!cell || cell.length > 60) continue;
      // Rightmost Note/Document type column wins (so Revised Note type beats Original Note type in B2B-CDNRA)
      if (cell === 'note type' || cell.includes('note type') || cell === 'document type' || cell === 'doc type') {
        noteTypeCol = c;
      }
      if (
        itcAvailCol === -1 &&
        (cell.includes('itc avail') || cell.includes('eligib') || cell === 'status' || cell.includes('itc status'))
      ) {
        itcAvailCol = c;
      }
      if (rcmCol === -1 && (cell.includes('reverse charge') || cell === 'rcm')) {
        rcmCol = c;
      }
    }
  }
  return { noteTypeCol, itcAvailCol, rcmCol };
}

type Gstr2bSectionMode = 'b2b' | 'cdnr' | 'dn';

interface Gstr2bSheetAccum {
  b2bByMonth: Map<string, TaxBreakdown>;
  cdnrByMonth: Map<string, TaxBreakdown>;
  b2bRows: number;
  cdnrRows: number;
  headerFound: boolean;
  b2bItems: ExtractedInvoiceRow[];
  cdnrItems: ExtractedInvoiceRow[];
}

function emptyGstr2bAccum(): Gstr2bSheetAccum {
  return {
    b2bByMonth: new Map<string, TaxBreakdown>(),
    cdnrByMonth: new Map<string, TaxBreakdown>(),
    b2bRows: 0,
    cdnrRows: 0,
    headerFound: false,
    b2bItems: [],
    cdnrItems: [],
  };
}

function pushGstr2bClassifiedRow(
  row: unknown[],
  cols: {
    taxableCol: number;
    igstCol: number;
    cgstCol: number;
    sgstCol: number;
    periodCol: number;
    gstinCol: number;
    partyCol: number;
    docNoCol: number;
    dateCol: number;
    noteTypeCol: number;
    itcAvailCol: number;
    rcmCol: number;
  },
  opts: {
    sectionMode: Gstr2bSectionMode;
    defaultMonth: string;
    activeFy: FinancialYearRange;
    fileName?: string;
    fallbackMonthKey?: string;
    allowDateFallback: boolean;
  },
  acc: Gstr2bSheetAccum,
): void {
  const itcAvailVal = cols.itcAvailCol >= 0 ? normalizeHeaderCell(row[cols.itcAvailCol]) : '';
  if (
    itcAvailVal === 'no' ||
    itcAvailVal === 'n' ||
    itcAvailVal.includes('ineligible') ||
    itcAvailVal.includes('not available')
  ) {
    return;
  }

  // Supplies attracting Reverse Charge belong to GSTR-3B 4(A)(3), not All other ITC 4(A)(5)
  const rcmVal = cols.rcmCol >= 0 ? normalizeHeaderCell(row[cols.rcmCol]) : '';
  if (rcmVal === 'yes' || rcmVal === 'y') {
    return;
  }

  const taxable = cols.taxableCol >= 0 ? parseNumeric(row[cols.taxableCol]) : 0;
  const igst = cols.igstCol >= 0 ? parseNumeric(row[cols.igstCol]) : 0;
  const cgst = cols.cgstCol >= 0 ? parseNumeric(row[cols.cgstCol]) : 0;
  const sgst = cols.sgstCol >= 0 ? parseNumeric(row[cols.sgstCol]) : 0;

  if (taxable === 0 && igst === 0 && cgst === 0 && sgst === 0) return;

  let rowMonth = opts.defaultMonth;
  if (cols.periodCol >= 0 && row[cols.periodCol] !== '' && row[cols.periodCol] !== null && row[cols.periodCol] !== undefined) {
    const parsedCellMonth = normalizeMonthKey(row[cols.periodCol], opts.activeFy);
    if (parsedCellMonth) {
      rowMonth = adjustIndianFyMonthKey(parsedCellMonth, { fileName: opts.fileName, fallbackMonthKey: opts.fallbackMonthKey });
    }
  } else if (
    opts.allowDateFallback &&
    cols.dateCol >= 0 &&
    row[cols.dateCol] !== '' &&
    row[cols.dateCol] !== null &&
    row[cols.dateCol] !== undefined
  ) {
    const parsedDateMonth = normalizeMonthKey(row[cols.dateCol], opts.activeFy);
    if (parsedDateMonth) {
      rowMonth = adjustIndianFyMonthKey(parsedDateMonth, { fileName: opts.fileName, fallbackMonthKey: opts.fallbackMonthKey });
    }
  }

  // Route Debit Notes (adds to Input ITC) vs Credit Notes (minuses from ITC)
  const noteTypeVal = cols.noteTypeCol >= 0 ? normalizeHeaderCell(row[cols.noteTypeCol]) : '';
  const explicitlyDebit =
    noteTypeVal.includes('debit') || noteTypeVal === 'dn' || noteTypeVal === 'd' || noteTypeVal === 'db';
  const explicitlyCredit =
    noteTypeVal.includes('credit') || noteTypeVal === 'cn' || noteTypeVal === 'c' || noteTypeVal === 'cr';

  let isCredit = false;
  if (explicitlyDebit || opts.sectionMode === 'dn') {
    isCredit = false;
  } else if (explicitlyCredit || opts.sectionMode === 'cdnr') {
    isCredit = true;
  }

  const item: ExtractedInvoiceRow = {
    monthKey: rowMonth,
    docNo: cols.docNoCol >= 0 ? String(row[cols.docNoCol] ?? '').trim() : '',
    date: cols.dateCol >= 0 ? formatExcelDateScalar(row[cols.dateCol]) : '',
    partyName: cols.partyCol >= 0 ? String(row[cols.partyCol] ?? '').trim() : '',
    gstin: cols.gstinCol >= 0 ? String(row[cols.gstinCol] ?? '').trim().toUpperCase() : '',
    voucherType: explicitlyDebit || opts.sectionMode === 'dn' ? 'Debit Note' : isCredit ? 'Credit Note' : 'Invoice',
    isCreditNote: isCredit,
    taxableValue: round2(taxable),
    igst: round2(igst),
    cgst: round2(cgst),
    sgst: round2(sgst),
  };

  if (isCredit) {
    const prev = acc.cdnrByMonth.get(rowMonth) ?? emptyBreakdown();
    acc.cdnrByMonth.set(rowMonth, addBreakdowns(prev, { taxableValue: taxable, igst, cgst, sgst }));
    acc.cdnrItems.push(item);
    acc.cdnrRows++;
  } else {
    const prev = acc.b2bByMonth.get(rowMonth) ?? emptyBreakdown();
    acc.b2bByMonth.set(rowMonth, addBreakdowns(prev, { taxableValue: taxable, igst, cgst, sgst }));
    acc.b2bItems.push(item);
    acc.b2bRows++;
  }
}

function sumGstr2bSheet(
  sheet: XLSX.WorkSheet | null,
  fallbackMonthKey?: string,
  fileName?: string,
  sheetName?: string,
  sectionMode: Gstr2bSectionMode = 'b2b',
  acc: Gstr2bSheetAccum = emptyGstr2bAccum(),
): Gstr2bSheetAccum {
  if (!sheet) return acc;

  const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, raw: true, defval: '' });
  if (rows.length <= 1) return acc;

  const { headerRowIdx, taxableCol, igstCol, cgstCol, sgstCol, periodCol } = findGstr2bHeaderAndCols(rows);
  if (taxableCol === -1 && igstCol === -1 && cgstCol === -1 && sgstCol === -1) {
    return acc;
  }

  acc.headerFound = true;
  const { gstinCol, partyCol, docNoCol, dateCol } = findPortalMetadataCols(rows, headerRowIdx);
  const { noteTypeCol, itcAvailCol, rcmCol } = findGstr2bNoteAndFlagsCols(rows, headerRowIdx);

  const startRow = Math.max(1, headerRowIdx + 1);
  const sheetPeriod = extractPeriodFromRows(rows, startRow, sheetName, fileName);
  const activeFy = sheetPeriod.fy ?? DEFAULT_FY_2025_26;
  const defaultMonth =
    sheetPeriod.monthKey || fallbackMonthKey || extractMonthFromFileName(fileName, activeFy) || '2025-04';
  const allowDateFallback = !sheetPeriod.monthKey && !fallbackMonthKey;

  for (let r = startRow; r < rows.length; r++) {
    const row = rows[r] || [];
    if (row.every((v) => v === '' || v === null || v === undefined)) continue;
    if (isTotalOrColumnNumberRow(row)) continue;

    pushGstr2bClassifiedRow(
      row,
      { taxableCol, igstCol, cgstCol, sgstCol, periodCol, gstinCol, partyCol, docNoCol, dateCol, noteTypeCol, itcAvailCol, rcmCol },
      { sectionMode, defaultMonth, activeFy, fileName, fallbackMonthKey, allowDateFallback },
      acc,
    );
  }

  return acc;
}

function sumCombinedGstr2bSheetRows(
  rows: unknown[][],
  fallbackMonthKey?: string,
  fileName?: string,
): Gstr2bSheetAccum | null {
  const topLines = rows.slice(0, 350).map((r) => (r || []).map((c) => normalizeHeaderCell(c)).join(' '));
  const looksCombinedPortal =
    topLines.some((l) => l.includes('gstr-2b data entry instructions') || l.includes('form summary - itc available')) &&
    rows.some((r) => {
      const l = (r || []).map((c) => normalizeHeaderCell(c)).join(' ');
      return (
        l.includes('taxable inward supplies received from registered') ||
        l.includes('debit/credit notes (original)') ||
        l.includes('debit notes (original)')
      );
    });

  if (!looksCombinedPortal) return null;

  const acc = emptyGstr2bAccum();
  const topPeriod = extractPeriodFromRows(rows, Math.min(25, rows.length), undefined, fileName);
  const activeFy = topPeriod.fy ?? DEFAULT_FY_2025_26;
  const defaultMonth =
    topPeriod.monthKey || fallbackMonthKey || extractMonthFromFileName(fileName, activeFy) || '2025-04';

  let mode: Gstr2bSectionMode | 'skip' = 'skip';
  let activeCols: {
    taxableCol: number;
    igstCol: number;
    cgstCol: number;
    sgstCol: number;
    periodCol: number;
    gstinCol: number;
    partyCol: number;
    docNoCol: number;
    dateCol: number;
    noteTypeCol: number;
    itcAvailCol: number;
    rcmCol: number;
  } | null = null;

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] || [];
    if (row.every((v) => v === '' || v === null || v === undefined)) continue;

    const firstCells = row
      .slice(0, 4)
      .map((v) => normalizeHeaderCell(v))
      .filter(Boolean);
    const firstJoined = firstCells.join(' ');

    if (
      firstJoined.includes('gstr-2b data entry instructions') ||
      firstJoined.includes('form summary') ||
      firstJoined.includes('itc reversed') ||
      firstJoined.includes('itc rejected') ||
      firstJoined.includes('itc not available') ||
      firstJoined.includes('documents reported by eco') ||
      firstJoined.includes('amendments to documents reported by eco') ||
      firstJoined.includes('isd credits') ||
      firstJoined.includes('amendments isd credits') ||
      firstJoined.includes('import of goods')
    ) {
      mode = 'skip';
      activeCols = null;
      continue;
    }

    if (
      firstJoined.includes('taxable inward supplies received from registered') ||
      firstJoined.includes('amendments to previously filed invoices by supplier')
    ) {
      mode = 'b2b';
      activeCols = null;
      continue;
    }

    if (
      firstJoined.includes('debit/credit notes (original)') ||
      firstJoined.includes('amendments to previously filed credit/debit notes')
    ) {
      mode = 'cdnr';
      activeCols = null;
      continue;
    }

    if (
      firstJoined.includes('debit notes (original)') ||
      firstJoined.includes('amendments to previously filed debit notes')
    ) {
      mode = 'dn';
      activeCols = null;
      continue;
    }

    if (mode === 'skip') continue;

    // Detect 1-row or 2-row merged table header inside active section
    if (!activeCols) {
      const slice2 = rows.slice(r, Math.min(rows.length, r + 2));
      const hdr = findGstr2bHeaderAndCols(slice2);
      if (hdr.taxableCol >= 0 || hdr.igstCol >= 0 || hdr.cgstCol >= 0 || hdr.sgstCol >= 0) {
        const meta = findPortalMetadataCols(slice2, hdr.headerRowIdx);
        const flags = findGstr2bNoteAndFlagsCols(slice2, hdr.headerRowIdx);
        activeCols = {
          taxableCol: hdr.taxableCol,
          igstCol: hdr.igstCol,
          cgstCol: hdr.cgstCol,
          sgstCol: hdr.sgstCol,
          periodCol: hdr.periodCol,
          ...meta,
          ...flags,
        };
        acc.headerFound = true;
        r += hdr.headerRowIdx;
      }
      continue;
    }

    if (isTotalOrColumnNumberRow(row)) continue;

    pushGstr2bClassifiedRow(
      row,
      activeCols,
      {
        sectionMode: mode,
        defaultMonth,
        activeFy,
        fileName,
        fallbackMonthKey,
        allowDateFallback: false,
      },
      acc,
    );
  }

  return acc.headerFound ? acc : null;
}

function tryGstr2bItcAvailableSummary(
  sheet: XLSX.WorkSheet | null,
  fallbackMonthKey: string,
  fileName?: string,
  sheetName?: string,
): { totalsByMonth: Map<string, TaxBreakdown>; rowCount: number } {
  const totalsByMonth = new Map<string, TaxBreakdown>();
  if (!sheet) return { totalsByMonth, rowCount: 0 };

  const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, raw: true, defval: '' });
  const { igstCol, cgstCol, sgstCol } = findGstr2bHeaderAndCols(rows);
  if (igstCol === -1 && cgstCol === -1 && sgstCol === -1) {
    return { totalsByMonth, rowCount: 0 };
  }

  const period = extractPeriodFromRows(rows, 20, sheetName, fileName);
  const monthKey = period.monthKey || fallbackMonthKey || '2025-04';

  for (const row of rows) {
    const lowerRow = row.map((v) => normalizeHeaderCell(v)).join(' ');
    if (
      lowerRow.includes('all other itc') ||
      lowerRow.includes('supplies from registered persons other than reverse charge')
    ) {
      const igst = igstCol >= 0 ? round2(parseNumeric(row[igstCol])) : 0;
      const cgst = cgstCol >= 0 ? round2(parseNumeric(row[cgstCol])) : 0;
      const sgst = sgstCol >= 0 ? round2(parseNumeric(row[sgstCol])) : 0;
      if (igst !== 0 || cgst !== 0 || sgst !== 0) {
        totalsByMonth.set(monthKey, { taxableValue: 0, igst, cgst, sgst });
        return { totalsByMonth, rowCount: 1 };
      }
    }
  }
  return { totalsByMonth, rowCount: 0 };
}

export interface Gstr2bExtraction {
  b2bByMonth: Map<string, TaxBreakdown>;
  cdnrByMonth: Map<string, TaxBreakdown>;
  b2bRows: number;
  cdnrRows: number;
  detectedMonths: string[];
  b2bItems?: ExtractedInvoiceRow[];
  cdnrItems?: ExtractedInvoiceRow[];
}

function tryDeterministicGstr2bPdf(
  lines: string[],
  fallbackMonthKey?: string,
  fileName?: string,
): Gstr2bExtraction | null {
  if (lines.length === 0) return null;

  const monthKey = extractPdfPeriodMonth(lines, fallbackMonthKey, fileName);
  const gstinRegex = /\b\d{2}[A-Z]{5}\d{4}[A-Z][A-Z\d]Z[A-Z\d]\b/;

  let parentAllOtherItc: TaxBreakdown | null = null;
  let b2bChildSum = emptyBreakdown();
  let b2bChildHits = 0;
  let cdnrSum = emptyBreakdown();
  let cdnrHits = 0;
  let headerHasTaxable = false;
  let headerHasOnlyTax = false;
  let inReversalOrCdnr = false;
  let inOtherNegligible = false;

  const extract2bNums = (nums: number[]): TaxBreakdown => {
    if (nums.length >= 5) {
      return { taxableValue: nums[0], igst: nums[1], cgst: nums[2], sgst: nums[3] };
    }
    if (nums.length === 4) {
      if (headerHasOnlyTax && !headerHasTaxable) {
        return { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
      }
      // If last col is 0/small Cess compared to IGST/CGST/SGST and CGST ~= SGST, 4 nums is likely [IGST, CGST, SGST, Cess]
      const looksLikeIgstCgstSgstCess =
        !headerHasTaxable &&
        nums[1] > 0 &&
        Math.abs(nums[1] - nums[2]) <= Math.max(1, nums[1] * 0.02) &&
        nums[3] <= Math.max(1, nums[0] * 0.1);
      if (looksLikeIgstCgstSgstCess) {
        return { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
      }
      return { taxableValue: nums[0], igst: nums[1], cgst: nums[2], sgst: nums[3] };
    }
    return { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
  };

  for (let i = 0; i < lines.length; i++) {
    const win = collectPdfRowWindow(lines, i, {
      maxLookahead: 3,
      stopPattern: /^(?:\([ivx]+\)|part\s*[ab]|b2b\s*-|inward\s+supplies|all\s+other\s+itc)/i,
      minNumbers: 3,
      allowBlankDashes: true,
    });
    const lower = win.text.toLowerCase();

    if (lower.includes('taxable') && (lower.includes('igst') || lower.includes('integrated'))) {
      headerHasTaxable = true;
      headerHasOnlyTax = false;
    } else if ((lower.includes('integrated tax') || lower.includes('igst')) && !lower.includes('taxable')) {
      headerHasOnlyTax = true;
    }

    if (lower.includes('itc not available') || lower.includes('part b') && lower.includes('not available')) {
      inOtherNegligible = true;
    } else if (lower.includes('itc available') || lower.includes('part a')) {
      inOtherNegligible = false;
    }

    if (lower.includes('others') && (lower.includes('reversal') || lower.includes('credit notes'))) {
      inReversalOrCdnr = true;
    }

    if (win.nums.length < 3 || inOtherNegligible) continue;

    if (
      !parentAllOtherItc &&
      (lower.includes('all other itc') ||
        lower.includes('supplies from registered persons other than reverse charge')) &&
      !lower.includes('credit note')
    ) {
      parentAllOtherItc = extract2bNums(win.nums);
      i = win.endIdx;
      continue;
    }

    if (
      lower.includes('b2b - credit note') ||
      lower.includes('b2b-credit note') ||
      lower.includes('credit note') ||
      (inReversalOrCdnr && lower.includes('cdnr'))
    ) {
      const val = extract2bNums(win.nums);
      cdnrSum = addBreakdowns(cdnrSum, {
        taxableValue: Math.abs(val.taxableValue),
        igst: Math.abs(val.igst),
        cgst: Math.abs(val.cgst),
        sgst: Math.abs(val.sgst),
      });
      cdnrHits++;
      i = win.endIdx;
      continue;
    }

    if (
      lower.includes('b2b - invoice') ||
      lower.includes('b2b - debit note') ||
      lower.includes('b2b-invoice') ||
      lower.includes('b2b-debit note')
    ) {
      b2bChildSum = addBreakdowns(b2bChildSum, extract2bNums(win.nums));
      b2bChildHits++;
      i = win.endIdx;
    }
  }

  // Invoice-level GSTIN PDF fallback if Summary headings weren't found
  const b2bItems: ExtractedInvoiceRow[] = [];
  const cdnrItems: ExtractedInvoiceRow[] = [];
  if (!parentAllOtherItc && b2bChildHits === 0) {
    let sectionIsCdnr = false;
    for (const line of lines) {
      const lower = line.toLowerCase();
      if (lower.includes('credit note') || lower.includes('b2b-cdnr') || lower.includes('cdnr')) {
        sectionIsCdnr = true;
      } else if (lower.includes('b2b') && !lower.includes('cdnr')) {
        sectionIsCdnr = false;
      }
      const gMatch = line.match(gstinRegex);
      if (!gMatch) continue;
      const nums = extractTrailingPdfNumbers(line);
      if (nums.length >= 4) {
        const val = pickGstr1RowNumbers(nums, nums.length >= 6);
        const rowIsDebit = /\bdebit\s*note\b/i.test(lower);
        const rowIsCredit = !rowIsDebit && (/\bcredit\s*note\b/i.test(lower) || sectionIsCdnr);
        const item: ExtractedInvoiceRow = {
          monthKey,
          docNo: '',
          date: '',
          partyName: line.slice(gMatch.index! + 15, gMatch.index! + 55).replace(/\d.*$/, '').trim() || gMatch[0],
          gstin: gMatch[0],
          voucherType: rowIsDebit ? 'Debit Note' : rowIsCredit ? 'Credit Note' : 'Invoice',
          isCreditNote: rowIsCredit,
          taxableValue: Math.abs(val.taxableValue),
          igst: Math.abs(val.igst),
          cgst: Math.abs(val.cgst),
          sgst: Math.abs(val.sgst),
        };
        if (rowIsCredit) {
          cdnrItems.push(item);
          cdnrSum = addBreakdowns(cdnrSum, item);
          cdnrHits++;
        } else {
          b2bItems.push(item);
          b2bChildSum = addBreakdowns(b2bChildSum, item);
          b2bChildHits++;
        }
      }
    }
  }

  if (!parentAllOtherItc && b2bChildHits === 0 && cdnrHits === 0) {
    return null;
  }

  const finalB2b = parentAllOtherItc ?? b2bChildSum;
  const b2bByMonth = new Map<string, TaxBreakdown>();
  const cdnrByMonth = new Map<string, TaxBreakdown>();
  b2bByMonth.set(monthKey, finalB2b);
  cdnrByMonth.set(monthKey, cdnrSum);

  return {
    b2bByMonth,
    cdnrByMonth,
    b2bRows: parentAllOtherItc ? 1 : b2bChildHits,
    cdnrRows: cdnrHits,
    detectedMonths: [monthKey],
    b2bItems,
    cdnrItems,
  };
}

export async function extractGstr2bFile(
  buffer: Buffer,
  fileName: string,
  mimeType?: string,
  fallbackMonthKey?: string,
): Promise<Gstr2bExtraction> {
  const format = detectFileFormat(fileName, mimeType);
  if (format === 'pdf') {
    const pdfLines = await extractPdfTextLines(buffer);
    const deterministicPdf = tryDeterministicGstr2bPdf(pdfLines, fallbackMonthKey, fileName);
    if (deterministicPdf) return deterministicPdf;

    const parsed = await callGeminiStructuredJson(
      [
        { type: 'document', mime_type: 'application/pdf', data: buffer.toString('base64') },
        {
          type: 'text',
          text: [
            'Extract Indian GST GSTR-2B summary values from this PDF.',
            '1. Return Period / Month as monthKey (YYYY-MM) and financialYear (e.g. 2025-26).',
            'CRITICAL Indian FY rule: In FY "2025-26", January, February, and March belong to 2026 ("2026-01", "2026-02", "2026-03"), NOT 2025.',
            '2. B2B Inward Supply ("All other ITC - Supplies from registered persons other than reverse charge" / B2B): taxableValue, igst, cgst, sgst.',
            '3. B2B-CDNR Credit Notes (if present, else 0): taxableValue, igst, cgst, sgst.',
            `Filename context: "${fileName}"`,
          ].join('\n'),
        },
      ],
      {
        type: 'object',
        properties: {
          monthKey: { type: 'string' },
          financialYear: { type: 'string' },
          b2b: {
            type: 'object',
            properties: {
              taxableValue: { type: 'number' },
              igst: { type: 'number' },
              cgst: { type: 'number' },
              sgst: { type: 'number' },
            },
            required: ['taxableValue', 'igst', 'cgst', 'sgst'],
          },
          cdnr: {
            type: 'object',
            properties: {
              taxableValue: { type: 'number' },
              igst: { type: 'number' },
              cgst: { type: 'number' },
              sgst: { type: 'number' },
            },
            required: ['taxableValue', 'igst', 'cgst', 'sgst'],
          },
        },
        required: ['monthKey', 'financialYear', 'b2b', 'cdnr'],
      },
      `GSTR-2B PDF "${fileName}"`,
      pdfDiagnosticHint(pdfLines),
    );
    const fyHint = parseFinancialYear(String(parsed.financialYear || '')) ?? DEFAULT_FY_2025_26;
    const rawMonth =
      normalizeMonthKey(parsed.monthKey, fyHint) ||
      extractMonthFromFileName(fileName) ||
      fallbackMonthKey ||
      '2025-04';
    const monthKey = adjustIndianFyMonthKey(rawMonth, {
      financialYear: String(parsed.financialYear || ''),
      fileName,
      fallbackMonthKey,
    });
    const b2bByMonth = new Map<string, TaxBreakdown>();
    const cdnrByMonth = new Map<string, TaxBreakdown>();
    b2bByMonth.set(monthKey, {
      taxableValue: round2(parsed.b2b?.taxableValue),
      igst: round2(parsed.b2b?.igst),
      cgst: round2(parsed.b2b?.cgst),
      sgst: round2(parsed.b2b?.sgst),
    });
    cdnrByMonth.set(monthKey, {
      taxableValue: round2(parsed.cdnr?.taxableValue),
      igst: round2(parsed.cdnr?.igst),
      cgst: round2(parsed.cdnr?.cgst),
      sgst: round2(parsed.cdnr?.sgst),
    });
    return {
      b2bByMonth,
      cdnrByMonth,
      b2bRows: 1,
      cdnrRows: parsed.cdnr?.taxableValue ? 1 : 0,
      detectedMonths: [monthKey],
    };
  }

  const isCsv = fileName.toLowerCase().endsWith('.csv');
  const workbook = XLSX.read(buffer, isCsv ? { type: 'buffer', raw: true } : { type: 'buffer', cellDates: false });
  const isSingleSheetCsv = isCsv || workbook.SheetNames.length === 1;

  // Determine workbook-level Return Period from Read me / ITC Available / filename
  let readmePeriod = fallbackMonthKey;
  const readmeSheet = findSheetByName(workbook, 'Read me');
  if (readmeSheet) {
    const readmeRows = XLSX.utils.sheet_to_json<unknown[]>(readmeSheet, { header: 1, raw: true, defval: '' });
    const parsedRm = extractPeriodFromRows(readmeRows, 30, 'Read me', fileName);
    if (parsedRm.monthKey) readmePeriod = parsedRm.monthKey;
  }
  if (!readmePeriod || readmePeriod === fallbackMonthKey) {
    const fromFile = extractMonthFromFileName(fileName);
    if (fromFile && !fallbackMonthKey) readmePeriod = fromFile;
    else if (fromFile && !readmePeriod) readmePeriod = fromFile;
  }

  const isCdnrFileHint = isSingleSheetCsv && fileName.toLowerCase().includes('cdnr');
  const acc = emptyGstr2bAccum();

  // Check if single-sheet CSV / Excel contains all GSTR-2B sections stacked vertically
  if (isSingleSheetCsv && workbook.SheetNames[0]) {
    const firstRows = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[workbook.SheetNames[0]], {
      header: 1,
      raw: true,
      defval: '',
    });
    const combinedAcc = sumCombinedGstr2bSheetRows(firstRows, readmePeriod, fileName);
    if (combinedAcc) {
      const monthSet = new Set<string>([...combinedAcc.b2bByMonth.keys(), ...combinedAcc.cdnrByMonth.keys()]);
      if (monthSet.size === 0 && readmePeriod) monthSet.add(readmePeriod);
      return {
        b2bByMonth: combinedAcc.b2bByMonth,
        cdnrByMonth: combinedAcc.cdnrByMonth,
        b2bRows: combinedAcc.b2bRows,
        cdnrRows: combinedAcc.cdnrRows,
        detectedMonths: Array.from(monthSet).sort(),
        b2bItems: combinedAcc.b2bItems,
        cdnrItems: combinedAcc.cdnrItems,
      };
    }
  }

  // Scan all eligible portal ITC-available tabs (B2B, B2BA, B2B-DNR, B2B-DNRA, B2B-CDNR, B2B-CDNRA)
  for (const sheetName of workbook.SheetNames) {
    const lower = sheetName.trim().toLowerCase();
    if (
      lower === 'read me' ||
      lower.includes('instruction') ||
      lower.includes('itc available') ||
      lower.includes('not available') ||
      lower.includes('reversal') ||
      lower.includes('rejected') ||
      lower.startsWith('eco') ||
      lower.startsWith('isd') ||
      lower.startsWith('imp')
    ) {
      continue;
    }

    let mode: Gstr2bSectionMode | null = null;
    if (lower.includes('cdnr')) {
      mode = 'cdnr';
    } else if (lower.includes('dnr')) {
      mode = 'dn';
    } else if (lower === 'b2b' || lower === 'b2ba' || (lower.includes('b2b') && !lower.includes('reversal') && !lower.includes('rejected'))) {
      mode = 'b2b';
    } else if (isSingleSheetCsv) {
      mode = isCdnrFileHint ? 'cdnr' : 'b2b';
    } else {
      const rows = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[sheetName], { header: 1, raw: true, defval: '' });
      const cols = findGstr2bHeaderAndCols(rows);
      if (cols.taxableCol >= 0 && (cols.igstCol >= 0 || cols.cgstCol >= 0 || cols.sgstCol >= 0)) {
        mode = 'b2b';
      }
    }

    if (mode) {
      sumGstr2bSheet(workbook.Sheets[sheetName], readmePeriod, fileName, sheetName, mode, acc);
    }
  }

  // If no detail sheet/headers found at all, check "ITC Available" summary sheet
  if (!acc.headerFound && acc.b2bRows === 0 && acc.cdnrRows === 0) {
    const itcAvailName = workbook.SheetNames.find((n) => n.trim().toLowerCase().includes('itc available'));
    if (itcAvailName) {
      const itcRes = tryGstr2bItcAvailableSummary(
        workbook.Sheets[itcAvailName],
        readmePeriod || '2025-04',
        fileName,
        itcAvailName,
      );
      if (itcRes.rowCount > 0) {
        for (const [m, val] of itcRes.totalsByMonth.entries()) {
          acc.b2bByMonth.set(m, addBreakdowns(acc.b2bByMonth.get(m) ?? emptyBreakdown(), val));
        }
        acc.b2bRows = itcRes.rowCount;
      }
    }
  }

  const monthSet = new Set<string>([...acc.b2bByMonth.keys(), ...acc.cdnrByMonth.keys()]);
  if (monthSet.size === 0 && readmePeriod) {
    monthSet.add(readmePeriod);
  }

  return {
    b2bByMonth: acc.b2bByMonth,
    cdnrByMonth: acc.cdnrByMonth,
    b2bRows: acc.b2bRows,
    cdnrRows: acc.cdnrRows,
    detectedMonths: Array.from(monthSet).sort(),
    b2bItems: acc.b2bItems,
    cdnrItems: acc.cdnrItems,
  };
}

export type TallyRegisterType = 'sales' | 'purchase' | 'credit_note' | 'debit_note';

export interface TallyRegisterExtraction {
  totalsByMonth: Map<string, TaxBreakdown>;
  rowCount: number;
  sheetName: string;
  detectedMonths: string[];
  items?: ExtractedInvoiceRow[];
  noteTotalsByMonth?: Map<string, TaxBreakdown>;
  noteItems?: ExtractedInvoiceRow[];
}

type TallyColKind =
  | 'metadata'
  | 'gross_total'
  | 'debit'
  | 'credit'
  | 'explicit_taxable'
  | 'register_taxable'
  | 'fallback_value'
  | 'igst'
  | 'cgst'
  | 'sgst'
  | 'cess'
  | 'round_off'
  | 'unknown';

function classifyTallyColumn(rawCol: string, registerType: TallyRegisterType): TallyColKind {
  const col = normalizeHeaderCell(rawCol);
  if (!col || col.length > 75) return 'unknown';

  // Non-monetary metadata columns
  if (
    col === 'date' ||
    col === 'dt' ||
    col === 'state' ||
    col === 'status' ||
    col.includes('voucher date') ||
    col.includes('vch date') ||
    col.includes('vch. date') ||
    col.includes('invoice date') ||
    col.includes('inv date') ||
    col.includes('bill date') ||
    /^(?:sr\.?\s*no|s\.?\s*no|sl\.?\s*no|voucher\s*(?:type|no|number|ref)|vch\.?\s*(?:type|no|number)|gstin|uin|pan|tin|state\s*(?:name|code)|(?:buyer|supplier|party).*state|place\s*of\s*supply|address|narration|particulars?|party(?:\s*name)?|quantity|qty|uom|unit|rate|gst\s*rate|tax\s*rate|hsn|sac|irn|ack|e-?way|eway|reg(?:istration)?\s*type|salesperson)/.test(
      col,
    )
  ) {
    return 'metadata';
  }

  if (
    col.includes('gross total') ||
    col.includes('grand total') ||
    col.includes('invoice value') ||
    col.includes('invoice total') ||
    col.includes('bill value') ||
    col.includes('bill amount') ||
    col.includes('net total') ||
    col === 'total' ||
    col === 'total amount' ||
    col === 'total value'
  ) {
    return 'gross_total';
  }

  if (/^debit(?:\s*(?:amount|amt))?(?:\s*\(|$)/.test(col)) return 'debit';
  if (/^credit(?:\s*(?:amount|amt))?(?:\s*\(|$)/.test(col)) return 'credit';
  if (/\bcess\b/.test(col) && !/\brate\b/.test(col)) return 'cess';
  if (/\bround(?:ing)?\s*off\b/.test(col)) return 'round_off';

  const hasSales = /\bsales?\b/.test(col) || col.includes('credit note');
  const hasPurchase = /\bpurchases?\b/.test(col) || col.includes('debit note');
  const matchesRegisterWord =
    registerType === 'sales'
      ? hasSales
      : registerType === 'purchase'
        ? hasPurchase
        : hasSales || hasPurchase || col.includes('return');

  const hasIgst = /\bigst\b/.test(col) || col.includes('integrated');
  const hasCgst = /\bcgst\b/.test(col) || col.includes('central tax') || col.includes('central gst');
  const hasSgst =
    /\bsgst\b/.test(col) ||
    /\butgst\b/.test(col) ||
    col.includes('state/ut') ||
    col.includes('state tax') ||
    col.includes('state gst');

  // If explicitly marked Output/Input/Payable/Receivable or "Tax", it is a tax ledger
  const explicitlyTaxDirection =
    /\b(?:output|input|payable|receivable)\b/.test(col) ||
    col.includes('integrated tax') ||
    col.includes('central tax') ||
    col.includes('state tax') ||
    col.includes('state/ut tax');

  if (explicitlyTaxDirection) {
    if (hasIgst && !hasCgst && !hasSgst) return 'igst';
    if (hasCgst && !hasIgst && !hasSgst) return 'cgst';
    if (hasSgst && !hasIgst && !hasCgst) return 'sgst';
  }

  // If column contains BOTH cgst and sgst (e.g. "Local Sales (CGST+SGST)"), it's a taxable sales/purchase ledger
  if (hasCgst && hasSgst && matchesRegisterWord) {
    return 'register_taxable';
  }

  // Explicit Taxable Value / Assessable Value column
  if (
    (col.includes('taxable') || col.includes('assessable')) &&
    !col.includes('non-taxable') &&
    !col.includes('non taxable') &&
    !/\brate\b/.test(col)
  ) {
    return 'explicit_taxable';
  }

  // Check if column is "Sales IGST" / "Purchase CGST" (register word first, tax suffix) vs "IGST Sales @ 18%" (sales ledger)
  if (matchesRegisterWord) {
    const isTaxSuffix = /(?:sales?|purchases?)\s*[-–:/]?\s*(?:igst|cgst|sgst|utgst)\b/.test(col) || /\b(?:igst|cgst|sgst|utgst)\s+on\s+(?:sales?|purchases?)\b/.test(col);
    if (isTaxSuffix) {
      if (hasIgst) return 'igst';
      if (hasCgst) return 'cgst';
      if (hasSgst) return 'sgst';
    }
    if (!col.includes('gross')) {
      return 'register_taxable';
    }
  }

  // Pure tax columns (e.g., "IGST", "IGST @ 18%", "CGST 9%", "SGST/UTGST")
  if (!/\brate\b/.test(col)) {
    if (hasIgst) return 'igst';
    if (hasCgst) return 'cgst';
    if (hasSgst) return 'sgst';
  }

  if (/^(?:value|amount|net\s*amount|basic\s*value|basic\s*amount|turnover)(?:\s*\(|$)/.test(col)) {
    return 'fallback_value';
  }

  return 'unknown';
}

function isTallySummaryOrBlankSkipRow(row: unknown[], colsToCheck: number[]): boolean {
  const checked = colsToCheck
    .filter((c) => c >= 0)
    .map((c) => normalizeHeaderCell(row[c]))
    .filter(Boolean);
  const combined = checked.length > 0 ? checked : row.slice(0, 5).map((v) => normalizeHeaderCell(v)).filter(Boolean);
  return combined.some((txt) =>
    /(?:grand\s*total|sub\s*-?\s*total|monthly\s*total|opening\s*balance|closing\s*balance|\(cancelled\))/.test(txt) ||
    /^total(?:\s*:|\s*\(|$)/.test(txt),
  );
}

function extractTallySheet(
  sheet: XLSX.WorkSheet,
  sheetName: string,
  registerType: TallyRegisterType,
  fileName: string,
  date1904: boolean,
): {
  totalsByMonth: Map<string, TaxBreakdown>;
  rowCount: number;
  items: ExtractedInvoiceRow[];
  noteTotalsByMonth: Map<string, TaxBreakdown>;
  noteItems: ExtractedInvoiceRow[];
} | null {
  const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, raw: true, defval: '' });
  if (rows.length <= 1) return null;

  const isDateHeader = (c: string) =>
    c === 'date' ||
    c === 'dt' ||
    c.includes('voucher date') ||
    c.includes('vch date') ||
    c.includes('vch. date') ||
    c.includes('invoice date') ||
    c.includes('inv date') ||
    c.includes('bill date');

  let headerRowIdx = -1;
  let monthHeaderCol = -1;

  for (let r = 0; r < Math.min(30, rows.length); r++) {
    const row = (rows[r] || []).map((v) => normalizeHeaderCell(v));
    const hasDate = row.some(isDateHeader);
    const hasMonthCol = row.some((c) => c === 'month' || c === 'period' || c === 'tax period');
    const hasTaxOrAmount = row.some(
      (c) =>
        c.includes('particular') ||
        c.includes('igst') ||
        c.includes('cgst') ||
        c.includes('sgst') ||
        c.includes('utgst') ||
        /\bsales?\b/.test(c) ||
        /\bpurchases?\b/.test(c) ||
        c.includes('credit note') ||
        c.includes('debit note') ||
        /\breturn\b/.test(c) ||
        c.includes('taxable') ||
        c.includes('gross total') ||
        c === 'debit' ||
        c === 'credit',
    );
    if ((hasDate || hasMonthCol) && hasTaxOrAmount) {
      headerRowIdx = r;
      if (!hasDate && hasMonthCol) {
        monthHeaderCol = row.findIndex((c) => c === 'month' || c === 'period' || c === 'tax period');
      }
      break;
    }
  }

  // Fallback header scan for single-month Sales/Purchase Excel/CSV sheets without a Date/Month column
  let singleMonthFallbackKey: string | null = null;
  if (headerRowIdx === -1) {
    for (let r = 0; r < Math.min(25, rows.length); r++) {
      const row = (rows[r] || []).map((v) => normalizeHeaderCell(v));
      const hasTaxCol = row.some((c) => c.includes('igst') || c.includes('cgst') || c.includes('sgst') || c.includes('utgst'));
      const hasValCol = row.some(
        (c) =>
          /\bsales?\b/.test(c) ||
          /\bpurchases?\b/.test(c) ||
          c.includes('credit note') ||
          c.includes('debit note') ||
          /\breturn\b/.test(c) ||
          c.includes('taxable') ||
          c.includes('gross total'),
      );
      if (hasTaxCol && hasValCol) {
        headerRowIdx = r;
        const pInfo = extractPeriodFromRows(rows, r + 1, sheetName, fileName);
        singleMonthFallbackKey = pInfo.monthKey || extractMonthFromFileName(fileName, pInfo.fy ?? DEFAULT_FY_2025_26) || '2025-04';
        break;
      }
    }
  }

  // Also check Tally Monthly Summary where Particulars holds month names and no Date column exists
  if (headerRowIdx === -1) {
    for (let r = 0; r < Math.min(25, rows.length); r++) {
      const row = (rows[r] || []).map((v) => normalizeHeaderCell(v));
      const pIdx = row.findIndex((c) => c.includes('particular'));
      const hasTaxOrAmount = row.some(
        (c) =>
          /\bsales?\b/.test(c) ||
          /\bpurchases?\b/.test(c) ||
          c.includes('credit note') ||
          c.includes('debit note') ||
          c.includes('igst') ||
          c.includes('cgst') ||
          c.includes('sgst'),
      );
      if (pIdx >= 0 && hasTaxOrAmount) {
        // Confirm rows below actually contain month names
        const sampleRows = rows.slice(r + 1, r + 8);
        const monthHits = sampleRows.filter((sr) => normalizeMonthKey((sr || [])[pIdx], DEFAULT_FY_2025_26, date1904)).length;
        if (monthHits >= 1) {
          headerRowIdx = r;
          monthHeaderCol = pIdx;
          break;
        }
      }
    }
  }

  if (headerRowIdx === -1) return null;

  const sheetPeriodInfo = extractPeriodFromRows(rows, headerRowIdx + 1, sheetName, fileName);
  const activeFy = sheetPeriodInfo.fy ?? DEFAULT_FY_2025_26;

  // Merge 2nd subheader row if present directly underneath and contains tax/ledger subheaders (not dates)
  const rawHdr1 = (rows[headerRowIdx] || []).map((v) => normalizeHeaderCell(v));
  const rawHdr2 = headerRowIdx + 1 < rows.length ? (rows[headerRowIdx + 1] || []).map((v) => normalizeHeaderCell(v)) : [];
  let effectiveHeaderRow = rawHdr1;
  let dataStartRow = headerRowIdx + 1;

  const hdr2HasDateData = rawHdr2.some((v) => normalizeMonthKey(v, undefined, date1904) !== null);
  const hdr2TaxHits = rawHdr2.filter(
    (c) => c && (c.includes('igst') || c.includes('cgst') || c.includes('sgst') || c.includes('taxable') || c === 'debit' || c === 'credit'),
  ).length;
  if (!hdr2HasDateData && hdr2TaxHits >= 2) {
    const maxLen = Math.max(rawHdr1.length, rawHdr2.length);
    effectiveHeaderRow = Array.from({ length: maxLen }, (_, idx) => {
      const a = rawHdr1[idx] || '';
      const b = rawHdr2[idx] || '';
      return b || a;
    });
    dataStartRow = headerRowIdx + 2;
  }

  const dateCol =
    monthHeaderCol >= 0
      ? monthHeaderCol
      : effectiveHeaderRow.findIndex(isDateHeader);
  const particularsCol = effectiveHeaderRow.findIndex((c) => c.includes('particular') || c.includes('party'));
  const vchTypeCol = effectiveHeaderRow.findIndex((c) => c.includes('voucher type') || c.includes('vch type'));
  const supplierInvCol = effectiveHeaderRow.findIndex(
    (c) =>
      c.includes('supplier inv') ||
      c.includes('supplier invoice') ||
      c.includes('bill no') ||
      c.includes('invoice no') ||
      c.includes('ref no') ||
      c.includes('reference'),
  );
  const vchNoCol = effectiveHeaderRow.findIndex(
    (c) => c.includes('voucher no') || c.includes('vch no') || c.includes('voucher number') || c.includes('vch. no'),
  );
  const docNoCol = supplierInvCol >= 0 ? supplierInvCol : vchNoCol;
  const gstinCol = effectiveHeaderRow.findIndex((c) => c.includes('gstin') || c.includes('uin'));

  const igstCols: number[] = [];
  const cgstCols: number[] = [];
  const sgstCols: number[] = [];
  const cessCols: number[] = [];
  const roundOffCols: number[] = [];
  const explicitTaxableCols: number[] = [];
  const registerTaxableCols: number[] = [];
  const fallbackValueCols: number[] = [];
  let grossTotalCol = -1;
  let debitCol = -1;
  let creditCol = -1;

  effectiveHeaderRow.forEach((col, idx) => {
    if (!col || idx === dateCol || idx === particularsCol || idx === vchTypeCol) return;
    const kind = classifyTallyColumn(col, registerType);
    switch (kind) {
      case 'igst':
        igstCols.push(idx);
        break;
      case 'cgst':
        cgstCols.push(idx);
        break;
      case 'sgst':
        sgstCols.push(idx);
        break;
      case 'cess':
        cessCols.push(idx);
        break;
      case 'round_off':
        roundOffCols.push(idx);
        break;
      case 'explicit_taxable':
        explicitTaxableCols.push(idx);
        break;
      case 'register_taxable':
        registerTaxableCols.push(idx);
        break;
      case 'fallback_value':
        fallbackValueCols.push(idx);
        break;
      case 'gross_total':
        if (grossTotalCol === -1) grossTotalCol = idx;
        break;
      case 'debit':
        if (debitCol === -1) debitCol = idx;
        break;
      case 'credit':
        if (creditCol === -1) creditCol = idx;
        break;
      default:
        break;
    }
  });

  // Resolve taxable column list without double-counting an explicit summary column + rate columns
  let taxableCols: number[] = [];
  if (explicitTaxableCols.length > 0 && registerTaxableCols.length === 0) {
    taxableCols = explicitTaxableCols;
  } else if (registerTaxableCols.length > 0 && explicitTaxableCols.length === 0) {
    taxableCols = registerTaxableCols;
  } else if (explicitTaxableCols.length > 0 && registerTaxableCols.length > 0) {
    // Check sample rows to see if explicitTaxableCols equals sum of registerTaxableCols
    let matchesSumCount = 0;
    let sampled = 0;
    for (let r = dataStartRow; r < Math.min(rows.length, dataStartRow + 15); r++) {
      const row = rows[r] || [];
      const expSum = explicitTaxableCols.reduce((a, c) => a + parseNumeric(row[c]), 0);
      const regSum = registerTaxableCols.reduce((a, c) => a + parseNumeric(row[c]), 0);
      if (expSum !== 0 || regSum !== 0) {
        sampled++;
        if (Math.abs(expSum - regSum) <= 1) matchesSumCount++;
      }
    }
    taxableCols =
      sampled > 0 && matchesSumCount === sampled
        ? explicitTaxableCols
        : Array.from(new Set([...explicitTaxableCols, ...registerTaxableCols]));
  } else {
    taxableCols = fallbackValueCols;
  }

  const isVerticalVoucherMode =
    igstCols.length === 0 &&
    cgstCols.length === 0 &&
    sgstCols.length === 0 &&
    taxableCols.length === 0 &&
    grossTotalCol === -1 &&
    particularsCol >= 0 &&
    (debitCol >= 0 || creditCol >= 0);

  const totalsByMonth = new Map<string, TaxBreakdown>();
  const items: ExtractedInvoiceRow[] = [];
  const noteTotalsByMonth = new Map<string, TaxBreakdown>();
  const noteItems: ExtractedInvoiceRow[] = [];
  let rowCount = 0;
  let currentVerticalMonth: string | null = null;
  const isDedicatedNoteRegister = registerType === 'credit_note' || registerType === 'debit_note';

  for (let r = dataStartRow; r < rows.length; r++) {
    const row = rows[r] || [];
    if (isTallySummaryOrBlankSkipRow(row, [dateCol, particularsCol, vchTypeCol])) {
      continue;
    }

    const rawDate = dateCol >= 0 ? row[dateCol] : '';
    const parsedMonth = rawDate
      ? normalizeMonthKey(rawDate, monthHeaderCol >= 0 ? activeFy : undefined, date1904)
      : singleMonthFallbackKey;
    const monthKey = parsedMonth ? adjustIndianFyMonthKey(parsedMonth, { fileName }) : singleMonthFallbackKey;

    if (isVerticalVoucherMode) {
      if (monthKey) {
        currentVerticalMonth = monthKey;
      }
      if (!currentVerticalMonth) continue;
      const partName = normalizeHeaderCell(row[particularsCol]);
      if (!partName) continue;

      const ledgerKind = classifyTallyColumn(partName, registerType);
      const dr = debitCol >= 0 ? parseNumeric(row[debitCol]) : 0;
      const cr = creditCol >= 0 ? parseNumeric(row[creditCol]) : 0;
      const amt =
        registerType === 'sales'
          ? cr - dr
          : registerType === 'purchase'
            ? dr - cr
            : Math.abs(registerType === 'credit_note' ? cr - dr || dr - cr : dr - cr || cr - dr);
      if (amt === 0) continue;

      let delta: TaxBreakdown | null = null;
      if (ledgerKind === 'explicit_taxable' || ledgerKind === 'register_taxable') {
        delta = { taxableValue: amt, igst: 0, cgst: 0, sgst: 0 };
      } else if (ledgerKind === 'igst') {
        delta = { taxableValue: 0, igst: amt, cgst: 0, sgst: 0 };
      } else if (ledgerKind === 'cgst') {
        delta = { taxableValue: 0, igst: 0, cgst: amt, sgst: 0 };
      } else if (ledgerKind === 'sgst') {
        delta = { taxableValue: 0, igst: 0, cgst: 0, sgst: amt };
      }
      if (delta) {
        const prev = totalsByMonth.get(currentVerticalMonth) ?? emptyBreakdown();
        totalsByMonth.set(currentVerticalMonth, addBreakdowns(prev, delta));
        rowCount++;
      }
      continue;
    }

    if (!monthKey) continue;

    const igst = igstCols.reduce((acc, c) => acc + parseNumeric(row[c]), 0);
    const cgst = cgstCols.reduce((acc, c) => acc + parseNumeric(row[c]), 0);
    const sgst = sgstCols.reduce((acc, c) => acc + parseNumeric(row[c]), 0);
    const cess = cessCols.reduce((acc, c) => acc + parseNumeric(row[c]), 0);
    const roundOff = roundOffCols.reduce((acc, c) => acc + parseNumeric(row[c]), 0);
    const gross = grossTotalCol >= 0 ? parseNumeric(row[grossTotalCol]) : 0;

    let taxable = 0;
    if (taxableCols.length > 0) {
      taxable = taxableCols.reduce((acc, c) => acc + parseNumeric(row[c]), 0);
      // If this voucher row used an alternate ledger column not named sales/purchase, recover net taxable from Gross Total
      if (taxable === 0 && grossTotalCol >= 0 && gross !== 0) {
        taxable = round2(gross - (igst + cgst + sgst + cess + roundOff));
      }
    } else if (grossTotalCol >= 0) {
      taxable = round2(gross - (igst + cgst + sgst + cess + roundOff));
    } else if (debitCol >= 0 || creditCol >= 0) {
      const dr = debitCol >= 0 ? parseNumeric(row[debitCol]) : 0;
      const cr = creditCol >= 0 ? parseNumeric(row[creditCol]) : 0;
      const grossFallback =
        registerType === 'sales' || registerType === 'credit_note' ? cr || dr : dr || cr;
      taxable = round2(grossFallback - (igst + cgst + sgst + cess + roundOff));
    }

    if (taxable === 0 && igst === 0 && cgst === 0 && sgst === 0) continue;

    const vType = vchTypeCol >= 0 ? String(row[vchTypeCol] ?? '').trim() : '';
    const vTypeLower = vType.toLowerCase();
    const fallbackVchNo = vchNoCol >= 0 ? String(row[vchNoCol] ?? '').trim() : '';
    const primaryDocNo = docNoCol >= 0 ? String(row[docNoCol] ?? '').trim() || fallbackVchNo : fallbackVchNo;

    const isEmbeddedSalesCn =
      registerType === 'sales' && (vTypeLower.includes('credit note') || vTypeLower.includes('sales return'));
    const isEmbeddedPurchaseDn =
      registerType === 'purchase' && (vTypeLower.includes('debit note') || vTypeLower.includes('purchase return'));

    if (isDedicatedNoteRegister) {
      const mag: TaxBreakdown = {
        taxableValue: Math.abs(round2(taxable)),
        igst: Math.abs(round2(igst)),
        cgst: Math.abs(round2(cgst)),
        sgst: Math.abs(round2(sgst)),
      };
      totalsByMonth.set(monthKey, addBreakdowns(totalsByMonth.get(monthKey) ?? emptyBreakdown(), mag));
      items.push({
        monthKey,
        docNo: primaryDocNo,
        date: dateCol >= 0 ? formatExcelDateScalar(row[dateCol]) : '',
        partyName: particularsCol >= 0 ? String(row[particularsCol] ?? '').trim() : '',
        gstin: gstinCol >= 0 ? String(row[gstinCol] ?? '').trim().toUpperCase() : '',
        voucherType:
          vType || (registerType === 'debit_note' ? 'Debit Note (Pur. Return)' : 'Credit Note (Sales Return)'),
        isCreditNote: true,
        taxableValue: mag.taxableValue,
        igst: mag.igst,
        cgst: mag.cgst,
        sgst: mag.sgst,
      });
    } else if (isEmbeddedSalesCn || isEmbeddedPurchaseDn) {
      const mag: TaxBreakdown = {
        taxableValue: Math.abs(round2(taxable)),
        igst: Math.abs(round2(igst)),
        cgst: Math.abs(round2(cgst)),
        sgst: Math.abs(round2(sgst)),
      };
      noteTotalsByMonth.set(monthKey, addBreakdowns(noteTotalsByMonth.get(monthKey) ?? emptyBreakdown(), mag));
      noteItems.push({
        monthKey,
        docNo: primaryDocNo,
        date: dateCol >= 0 ? formatExcelDateScalar(row[dateCol]) : '',
        partyName: particularsCol >= 0 ? String(row[particularsCol] ?? '').trim() : '',
        gstin: gstinCol >= 0 ? String(row[gstinCol] ?? '').trim().toUpperCase() : '',
        voucherType: vType || (isEmbeddedPurchaseDn ? 'Debit Note (Pur. Return)' : 'Credit Note (Sales Return)'),
        isCreditNote: true,
        taxableValue: mag.taxableValue,
        igst: mag.igst,
        cgst: mag.cgst,
        sgst: mag.sgst,
      });
    } else {
      const prev = totalsByMonth.get(monthKey) ?? emptyBreakdown();
      totalsByMonth.set(monthKey, addBreakdowns(prev, { taxableValue: taxable, igst, cgst, sgst }));
      items.push({
        monthKey,
        docNo: primaryDocNo,
        date: dateCol >= 0 ? formatExcelDateScalar(row[dateCol]) : '',
        partyName: particularsCol >= 0 ? String(row[particularsCol] ?? '').trim() : '',
        gstin: gstinCol >= 0 ? String(row[gstinCol] ?? '').trim().toUpperCase() : '',
        voucherType: vType || undefined,
        isCreditNote: vTypeLower.includes('credit note') || vTypeLower.includes('debit note') || taxable < 0,
        taxableValue: round2(taxable),
        igst: round2(igst),
        cgst: round2(cgst),
        sgst: round2(sgst),
      });
    }
    rowCount++;
  }

  return { totalsByMonth, rowCount, items, noteTotalsByMonth, noteItems };
}

function pickTallyPdfBreakdown(
  nums: number[],
  opts: { grossFirst?: boolean },
): TaxBreakdown {
  if (nums.length >= 5) {
    const candLastGross = nums[1] + nums[2] + nums[3] + nums[0];
    const candFirstGross = nums[1] + nums[2] + nums[3] + nums[4];
    if (opts.grossFirst || Math.abs(nums[0] - candFirstGross) <= Math.max(5, nums[0] * 0.01)) {
      return { taxableValue: nums[1], igst: nums[2], cgst: nums[3], sgst: nums[4] };
    }
    if (Math.abs(nums[4] - candLastGross) <= Math.max(5, nums[4] * 0.01) || !opts.grossFirst) {
      return { taxableValue: nums[0], igst: nums[1], cgst: nums[2], sgst: nums[3] };
    }
  }
  if (nums.length === 4) {
    return { taxableValue: nums[0], igst: nums[1], cgst: nums[2], sgst: nums[3] };
  }
  if (nums.length === 3) {
    if (nums[0] > nums[1] + nums[2] && Math.abs(nums[1] - nums[2]) <= Math.max(1, nums[1] * 0.05)) {
      return { taxableValue: nums[0], igst: 0, cgst: nums[1], sgst: nums[2] };
    }
    return { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
  }
  return emptyBreakdown();
}

function tryDeterministicTallyPdf(
  lines: string[],
  registerType: TallyRegisterType,
  fileName: string,
): TallyRegisterExtraction | null {
  if (lines.length === 0) return null;

  const fyHint = parseFinancialYear(lines.slice(0, 35).join(' ')) || parseFinancialYear(fileName) || DEFAULT_FY_2025_26;
  const label =
    registerType === 'sales'
      ? 'Sales Register PDF'
      : registerType === 'purchase'
        ? 'Purchase Register PDF'
        : registerType === 'credit_note'
          ? 'Credit Note Register PDF'
          : 'Debit Note Register PDF';
  const isDedicatedNoteRegister = registerType === 'credit_note' || registerType === 'debit_note';
  const gstinRegex = /\b\d{2}[A-Z]{5}\d{4}[A-Z][A-Z\d]Z[A-Z\d]\b/;
  const dateTokenRegex = /\b(?:\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|\d{1,2}[-/\s](?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[-/\s']?\d{2,4}|20\d{2}[-/]\d{2}[-/]\d{2})\b/i;
  const summarySkipRegex = /\b(?:grand\s*total|sub\s*-?\s*total|monthly\s*total|opening\s*balance|closing\s*balance|carried\s*forward|brought\s*forward|\(cancelled\)|total\s+during\s+the\s+period)\b/;
  const isPeriodRangeLine = (l: string) =>
    /\b\d{1,2}[-/\s](?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|[01]?\d)[-/\s]\d{2,4}\s+to\s+\d{1,2}[-/\s]/i.test(l) ||
    /\bfor\s+the\s+period\b/i.test(l);

  let grossFirst = false;
  let hasDebitCreditHeader = false;
  let hasClosingHeader = false;
  for (const line of lines.slice(0, 40)) {
    const l = line.toLowerCase();
    const gIdx = l.search(/\b(?:gross\s*total|invoice\s*value|bill\s*amount)\b/);
    const tIdx = l.search(/\b(?:taxable|assessable|sales|purchase)\b/);
    if (gIdx >= 0 && tIdx >= 0 && gIdx < tIdx) {
      grossFirst = true;
    }
    if (/\bdebit\b/.test(l) && /\bcredit\b/.test(l)) {
      hasDebitCreditHeader = true;
    }
    if (/\bclosing\b/.test(l)) {
      hasClosingHeader = true;
    }
  }

  const totalsByMonth = new Map<string, TaxBreakdown>();
  const items: ExtractedInvoiceRow[] = [];
  let rowCount = 0;

  // Pass 1: Horizontal Columnar Voucher Rows (Date/GSTIN + >= 3 numeric columns)
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const lower = line.toLowerCase();
    if (isPeriodRangeLine(line) || summarySkipRegex.test(lower) || /^total\b/.test(lower)) {
      continue;
    }

    const dMatch = line.match(dateTokenRegex);
    const gMatch = line.match(gstinRegex);
    if (!dMatch && !gMatch) continue;

    const win = collectPdfRowWindow(lines, i, {
      maxLookahead: 2,
      stopPattern: dateTokenRegex,
      minNumbers: 4,
      allowBlankDashes: false,
    });
    const nums = win.nums.length >= 4 ? win.nums : extractTrailingPdfNumbers(line);
    if (nums.length < 3) continue;

    const mkRaw = dMatch ? normalizeMonthKey(dMatch[0], fyHint) : null;
    const monthKey = mkRaw ? adjustIndianFyMonthKey(mkRaw, { fileName }) : extractPdfPeriodMonth(lines, undefined, fileName);
    const rawVal = pickTallyPdfBreakdown(nums, { grossFirst });
    const val: TaxBreakdown = isDedicatedNoteRegister
      ? {
          taxableValue: Math.abs(rawVal.taxableValue),
          igst: Math.abs(rawVal.igst),
          cgst: Math.abs(rawVal.cgst),
          sgst: Math.abs(rawVal.sgst),
        }
      : rawVal;
    if (val.taxableValue === 0 && val.igst === 0 && val.cgst === 0 && val.sgst === 0) continue;

    totalsByMonth.set(monthKey, addBreakdowns(totalsByMonth.get(monthKey) ?? emptyBreakdown(), val));
    items.push({
      monthKey,
      docNo: '',
      date: dMatch ? dMatch[0] : '',
      partyName: win.text
        .replace(dateTokenRegex, '')
        .replace(gstinRegex, '')
        .replace(/\b(?:dr|cr)\b/gi, '')
        .replace(/[\d,.-]+(?:\s+[\d,.-]+)*$/, '')
        .replace(/\s+/g, ' ')
        .trim()
        .slice(0, 60),
      gstin: gMatch ? gMatch[0] : '',
      voucherType: isDedicatedNoteRegister
        ? registerType === 'debit_note'
          ? 'Debit Note (Pur. Return)'
          : 'Credit Note (Sales Return)'
        : undefined,
      isCreditNote:
        isDedicatedNoteRegister || lower.includes('credit note') || lower.includes('debit note') || val.taxableValue < 0,
      taxableValue: round2(val.taxableValue),
      igst: round2(val.igst),
      cgst: round2(val.cgst),
      sgst: round2(val.sgst),
    });
    rowCount++;
    i = win.endIdx;
  }

  // Pass 2a: Tally Detailed Vertical Voucher Breakup (Alt+F5 style: Date header row + Sales/CGST/SGST/IGST sub-rows)
  if (rowCount === 0) {
    let curMonth: string | null = null;
    let curDate = '';
    let curParty = '';
    let curGstin = '';
    let curIsCredit = false;
    let curGross = 0;
    let vchTaxable = 0;
    let vchIgst = 0;
    let vchCgst = 0;
    let vchSgst = 0;
    let hasDetailLedgerLines = false;

    const simpleVoucherTotals = new Map<string, TaxBreakdown>();
    const simpleVoucherItems: ExtractedInvoiceRow[] = [];
    let simpleVoucherCount = 0;

    const flushVerticalVoucher = () => {
      if (!curMonth) return;
      const taxSum = round2(vchIgst + vchCgst + vchSgst);
      if (hasDetailLedgerLines && (vchTaxable !== 0 || taxSum !== 0)) {
        const effectiveTaxable =
          vchTaxable === 0 && curGross > taxSum ? round2(curGross - taxSum) : round2(vchTaxable);
        const val = isDedicatedNoteRegister
          ? {
              taxableValue: Math.abs(effectiveTaxable),
              igst: Math.abs(round2(vchIgst)),
              cgst: Math.abs(round2(vchCgst)),
              sgst: Math.abs(round2(vchSgst)),
            }
          : {
              taxableValue: curIsCredit && effectiveTaxable > 0 ? -effectiveTaxable : effectiveTaxable,
              igst: curIsCredit && vchIgst > 0 ? -vchIgst : round2(vchIgst),
              cgst: curIsCredit && vchCgst > 0 ? -vchCgst : round2(vchCgst),
              sgst: curIsCredit && vchSgst > 0 ? -vchSgst : round2(vchSgst),
            };
        totalsByMonth.set(curMonth, addBreakdowns(totalsByMonth.get(curMonth) ?? emptyBreakdown(), val));
        items.push({
          monthKey: curMonth,
          docNo: '',
          date: curDate,
          partyName: curParty,
          gstin: curGstin,
          voucherType: isDedicatedNoteRegister
            ? registerType === 'debit_note'
              ? 'Debit Note (Pur. Return)'
              : 'Credit Note (Sales Return)'
            : undefined,
          isCreditNote: isDedicatedNoteRegister || curIsCredit || val.taxableValue < 0,
          ...val,
        });
        rowCount++;
      } else if (curGross !== 0) {
        const signedAmt = isDedicatedNoteRegister
          ? Math.abs(round2(curGross))
          : curIsCredit && curGross > 0
            ? -round2(curGross)
            : round2(curGross);
        const sVal = { taxableValue: signedAmt, igst: 0, cgst: 0, sgst: 0 };
        simpleVoucherTotals.set(
          curMonth,
          addBreakdowns(simpleVoucherTotals.get(curMonth) ?? emptyBreakdown(), sVal),
        );
        simpleVoucherItems.push({
          monthKey: curMonth,
          docNo: '',
          date: curDate,
          partyName: curParty,
          gstin: curGstin,
          voucherType: isDedicatedNoteRegister
            ? registerType === 'debit_note'
              ? 'Debit Note (Pur. Return)'
              : 'Credit Note (Sales Return)'
            : undefined,
          isCreditNote: isDedicatedNoteRegister || curIsCredit || signedAmt < 0,
          ...sVal,
        });
        simpleVoucherCount++;
      }
    };

    for (const line of lines) {
      const lower = line.toLowerCase();
      if (isPeriodRangeLine(line) || summarySkipRegex.test(lower) || /^total\b/.test(lower)) {
        continue;
      }
      const dMatch = line.match(dateTokenRegex);
      if (dMatch) {
        flushVerticalVoucher();
        const mkRaw = normalizeMonthKey(dMatch[0], fyHint);
        curMonth = mkRaw ? adjustIndianFyMonthKey(mkRaw, { fileName }) : null;
        curDate = dMatch[0];
        const gMatch = line.match(gstinRegex);
        curGstin = gMatch ? gMatch[0] : '';
        curIsCredit = lower.includes('credit note') || lower.includes('debit note');
        curParty = line
          .replace(dateTokenRegex, '')
          .replace(gstinRegex, '')
          .replace(/\b(?:dr|cr)\b/gi, '')
          .replace(/[\d,.-]+(?:\s+[\d,.-]+)*$/, '')
          .replace(/\s+/g, ' ')
          .trim()
          .slice(0, 60);
        const dNums = extractTrailingPdfNumbers(line);
        curGross = dNums.length >= 2 && hasDebitCreditHeader
          ? (registerType === 'sales' ? dNums[1] || dNums[0] : dNums[0] || dNums[1])
          : dNums[0] ?? 0;
        vchTaxable = 0;
        vchIgst = 0;
        vchCgst = 0;
        vchSgst = 0;
        hasDetailLedgerLines = false;
        continue;
      }

      if (!curMonth) continue;
      const lNums = extractTrailingPdfNumbers(line);
      if (lNums.length === 0) continue;
      const amt = lNums[0];
      if (amt === 0) continue;

      const labelOnly = line
        .replace(/\b(?:dr|cr)\b/gi, '')
        .replace(/[\d,.-]+(?:\s+[\d,.-]+)*$/, '')
        .trim();
      const lKind = classifyTallyColumn(labelOnly, registerType);
      const lLower = labelOnly.toLowerCase();

      if (lKind === 'igst' || /\bigst\b/.test(lLower) || lLower.includes('integrated')) {
        vchIgst += amt;
        hasDetailLedgerLines = true;
      } else if (lKind === 'cgst' || /\bcgst\b/.test(lLower) || lLower.includes('central tax')) {
        vchCgst += amt;
        hasDetailLedgerLines = true;
      } else if (lKind === 'sgst' || /\b(?:sgst|utgst)\b/.test(lLower) || lLower.includes('state tax')) {
        vchSgst += amt;
        hasDetailLedgerLines = true;
      } else if (
        lKind === 'explicit_taxable' ||
        lKind === 'register_taxable' ||
        (registerType === 'sales'
          ? /\bsales?\b/.test(lLower)
          : registerType === 'purchase'
            ? /\bpurchases?\b/.test(lLower)
            : /\b(?:sales?|purchases?|return)\b/.test(lLower))
      ) {
        vchTaxable += amt;
        hasDetailLedgerLines = true;
      }
    }
    flushVerticalVoucher();

    // Pass 2b fallback: Non-detailed Voucher Register PDF (each voucher had only Date + Net/Gross total)
    if (rowCount === 0 && simpleVoucherCount > 0) {
      for (const [m, val] of simpleVoucherTotals.entries()) {
        totalsByMonth.set(m, val);
      }
      items.push(...simpleVoucherItems);
      rowCount = simpleVoucherCount;
    }
  }

  // Pass 3: Tally Monthly Summary PDF (rows for April..March, 1..5 numeric columns)
  if (rowCount === 0) {
    for (const line of lines) {
      const lower = line.toLowerCase();
      if (summarySkipRegex.test(lower) || /\b(?:generation|for the period)\b/.test(lower) || /^total\b/.test(lower)) continue;
      const mMatch = line.match(/^(?:\d+\s+)?(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)(?:\s*[-/]?\s*\d{2,4})?\b/i);
      if (!mMatch) continue;
      const nums = extractTrailingPdfNumbers(line);
      if (nums.length === 0) continue;
      const mkRaw = normalizeMonthKey(mMatch[1] + (mMatch[0].match(/[-/]?\s*\d{2,4}$/)?.[0] || ''), fyHint);
      if (!mkRaw) continue;
      const mk = adjustIndianFyMonthKey(mkRaw, { fileName });

      let val: TaxBreakdown;
      if (nums.length >= 3 && !(hasDebitCreditHeader && nums.length === 3)) {
        val = pickTallyPdfBreakdown(nums, { grossFirst });
      } else if (hasDebitCreditHeader && nums.length >= 2) {
        const idx = nums.length === 3 && hasClosingHeader
          ? (registerType === 'sales' || registerType === 'credit_note' ? 1 : 0)
          : nums.length === 2 && hasClosingHeader
            ? 0
            : (registerType === 'sales' || registerType === 'credit_note' ? 1 : 0);
        val = { taxableValue: nums[idx] ?? nums[0], igst: 0, cgst: 0, sgst: 0 };
      } else {
        val = { taxableValue: nums[0], igst: 0, cgst: 0, sgst: 0 };
      }
      if (isDedicatedNoteRegister) {
        val = {
          taxableValue: Math.abs(val.taxableValue),
          igst: Math.abs(val.igst),
          cgst: Math.abs(val.cgst),
          sgst: Math.abs(val.sgst),
        };
      }

      if (val.taxableValue === 0 && val.igst === 0 && val.cgst === 0 && val.sgst === 0) continue;
      totalsByMonth.set(mk, addBreakdowns(totalsByMonth.get(mk) ?? emptyBreakdown(), val));
      rowCount++;
    }
  }

  if (rowCount === 0 || totalsByMonth.size === 0) return null;

  return {
    totalsByMonth,
    rowCount,
    sheetName: label,
    detectedMonths: Array.from(totalsByMonth.keys()).sort(),
    items,
  };
}

export async function extractTallyFile(
  buffer: Buffer,
  fileName: string,
  registerType: TallyRegisterType,
  mimeType?: string,
): Promise<TallyRegisterExtraction> {
  const label =
    registerType === 'sales'
      ? 'Sales Register'
      : registerType === 'purchase'
        ? 'Purchase Register'
        : registerType === 'credit_note'
          ? 'Credit Note Register'
          : 'Debit Note Register';

  const format = detectFileFormat(fileName, mimeType);
  if (format === 'pdf') {
    const pdfLines = await extractPdfTextLines(buffer);
    const deterministicPdf = tryDeterministicTallyPdf(pdfLines, registerType, fileName);
    if (deterministicPdf) return deterministicPdf;

    const parsed = await callGeminiStructuredJson(
      [
        { type: 'document', mime_type: 'application/pdf', data: buffer.toString('base64') },
        {
          type: 'text',
          text: [
            `Extract monthly totals from this Tally ${label} PDF.`,
            'Group voucher rows by voucher Date month (YYYY-MM). Strictly exclude any Grand Total / Monthly Total / Sub Total summary rows so totals are not double-counted.',
            'CRITICAL Indian FY rule: For FY 2025-26, April–December are 2025 (2025-04..2025-12) and January, February, March are 2026 ("2026-01", "2026-02", "2026-03"), NOT 2025.',
            `For each month return: monthKey (YYYY-MM), taxableValue (sum of ${registerType === 'sales' ? 'Sales' : 'Purchase'} taxable amount), igst, cgst, sgst, rowCount.`,
            `Filename context: "${fileName}"`,
          ].join('\n'),
        },
      ],
      {
        type: 'object',
        properties: {
          months: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                monthKey: { type: 'string' },
                taxableValue: { type: 'number' },
                igst: { type: 'number' },
                cgst: { type: 'number' },
                sgst: { type: 'number' },
                rowCount: { type: 'integer' },
              },
              required: ['monthKey', 'taxableValue', 'igst', 'cgst', 'sgst', 'rowCount'],
            },
          },
        },
        required: ['months'],
      },
      `Tally ${label} PDF "${fileName}"`,
      pdfDiagnosticHint(pdfLines),
    );
    const totalsByMonth = new Map<string, TaxBreakdown>();
    let totalRows = 0;
    for (const item of parsed.months || []) {
      const rawMk = normalizeMonthKey(item.monthKey, DEFAULT_FY_2025_26);
      if (!rawMk) continue;
      const mk = adjustIndianFyMonthKey(rawMk, { fileName });
      const prev = totalsByMonth.get(mk) ?? emptyBreakdown();
      totalsByMonth.set(
        mk,
        addBreakdowns(prev, {
          taxableValue: round2(item.taxableValue),
          igst: round2(item.igst),
          cgst: round2(item.cgst),
          sgst: round2(item.sgst),
        }),
      );
      totalRows += Number(item.rowCount) || 1;
    }
    return {
      totalsByMonth,
      rowCount: totalRows,
      sheetName: 'PDF Document',
      detectedMonths: Array.from(totalsByMonth.keys()).sort(),
    };
  }

  const isCsv = fileName.toLowerCase().endsWith('.csv');
  const workbook = XLSX.read(buffer, isCsv ? { type: 'buffer', raw: true } : { type: 'buffer', cellDates: false });
  const date1904 = Boolean((workbook.Workbook?.WBProps as { date1904?: boolean } | undefined)?.date1904);
  const preferredNames =
    registerType === 'sales'
      ? ['sales register', 'sales']
      : registerType === 'purchase'
        ? ['purchase register', 'purchase']
        : registerType === 'credit_note'
          ? ['credit note register', 'credit note', 'sales return']
          : ['debit note register', 'debit note', 'purchase return'];

  const exactSheetName = workbook.SheetNames.find((n) =>
    preferredNames.includes(n.trim().toLowerCase()),
  );

  // Determine candidate sheets based on registerType
  const candidateSheetNames = workbook.SheetNames.filter((n) => {
    const lower = n.trim().toLowerCase();
    if (registerType === 'credit_note') {
      return lower.includes('credit note') || lower.includes('sales return');
    }
    if (registerType === 'debit_note') {
      return lower.includes('debit note') || lower.includes('purchase return');
    }
    return lower.includes(registerType) && !lower.includes('credit note') && !lower.includes('debit note');
  });

  const sheetsToScan = exactSheetName
    ? [exactSheetName]
    : candidateSheetNames.length > 0
      ? candidateSheetNames
      : workbook.SheetNames;

  const combinedTotals = new Map<string, TaxBreakdown>();
  const combinedItems: ExtractedInvoiceRow[] = [];
  const combinedNotes = new Map<string, TaxBreakdown>();
  const combinedNoteItems: ExtractedInvoiceRow[] = [];
  let totalRows = 0;
  const parsedSheetNames: string[] = [];

  for (const name of sheetsToScan) {
    const res = extractTallySheet(workbook.Sheets[name], name, registerType, fileName, date1904);
    if (res && res.rowCount > 0) {
      parsedSheetNames.push(name);
      totalRows += res.rowCount;
      combinedItems.push(...res.items);
      for (const [m, val] of res.totalsByMonth.entries()) {
        combinedTotals.set(m, addBreakdowns(combinedTotals.get(m) ?? emptyBreakdown(), val));
      }
      for (const [m, val] of res.noteTotalsByMonth.entries()) {
        combinedNotes.set(m, addBreakdowns(combinedNotes.get(m) ?? emptyBreakdown(), val));
      }
      combinedNoteItems.push(...res.noteItems);
    }
  }

  // Also extract embedded companion Credit Note / Debit Note tabs when included inside a Sales/Purchase workbook
  if (registerType === 'sales' || registerType === 'purchase') {
    const companionMode: TallyRegisterType = registerType === 'sales' ? 'credit_note' : 'debit_note';
    const companionSheets = workbook.SheetNames.filter((n) => {
      if (parsedSheetNames.includes(n)) return false;
      const lower = n.trim().toLowerCase();
      return registerType === 'sales'
        ? lower.includes('credit note') || lower.includes('sales return')
        : lower.includes('debit note') || lower.includes('purchase return');
    });
    for (const cName of companionSheets) {
      const cRes = extractTallySheet(workbook.Sheets[cName], cName, companionMode, fileName, date1904);
      if (cRes && cRes.rowCount > 0) {
        parsedSheetNames.push(cName);
        for (const [m, val] of cRes.totalsByMonth.entries()) {
          combinedNotes.set(m, addBreakdowns(combinedNotes.get(m) ?? emptyBreakdown(), val));
        }
        combinedNoteItems.push(...cRes.items);
      }
    }
  }

  if (parsedSheetNames.length > 0) {
    return {
      totalsByMonth: combinedTotals,
      rowCount: totalRows,
      sheetName: parsedSheetNames.join(', '),
      detectedMonths: Array.from(new Set([...combinedTotals.keys(), ...combinedNotes.keys()])).sort(),
      items: combinedItems,
      noteTotalsByMonth: combinedNotes.size > 0 ? combinedNotes : undefined,
      noteItems: combinedNoteItems.length > 0 ? combinedNoteItems : undefined,
    };
  }

  // Fallback to Gemini for non-standard Tally Excel/CSV exports
  const previewText = workbookToTextPreview(workbook);
  try {
    const parsed = await callGeminiStructuredJson(
      [
        `Extract monthly totals from this Tally ${label} spreadsheet ("${fileName}").`,
        'Group rows by voucher Date month (YYYY-MM). Strictly exclude any Grand Total / Monthly Total / Sub Total summary rows so totals are not double-counted.',
        'CRITICAL Indian FY rule: For FY 2025-26, January, February, and March belong to 2026 ("2026-01", "2026-02", "2026-03"), NOT 2025.',
        `For each month return: monthKey (YYYY-MM), taxableValue (sum of ${registerType === 'sales' ? 'Sales' : 'Purchase'} taxable amount), igst, cgst, sgst, rowCount.`,
        `\nContent:\n${previewText}`,
      ].join('\n'),
      {
        type: 'object',
        properties: {
          months: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                monthKey: { type: 'string' },
                taxableValue: { type: 'number' },
                igst: { type: 'number' },
                cgst: { type: 'number' },
                sgst: { type: 'number' },
                rowCount: { type: 'integer' },
              },
              required: ['monthKey', 'taxableValue', 'igst', 'cgst', 'sgst', 'rowCount'],
            },
          },
        },
        required: ['months'],
      },
      `Tally ${label} "${fileName}"`,
    );
    const geminiTotals = new Map<string, TaxBreakdown>();
    let gRows = 0;
    for (const item of parsed.months || []) {
      const rawMk = normalizeMonthKey(item.monthKey, DEFAULT_FY_2025_26);
      if (!rawMk) continue;
      const mk = adjustIndianFyMonthKey(rawMk, { fileName });
      const prev = geminiTotals.get(mk) ?? emptyBreakdown();
      geminiTotals.set(
        mk,
        addBreakdowns(prev, {
          taxableValue: round2(item.taxableValue),
          igst: round2(item.igst),
          cgst: round2(item.cgst),
          sgst: round2(item.sgst),
        }),
      );
      gRows += Number(item.rowCount) || 1;
    }
    return {
      totalsByMonth: geminiTotals,
      rowCount: gRows,
      sheetName: workbook.SheetNames[0] || label,
      detectedMonths: Array.from(geminiTotals.keys()).sort(),
    };
  } catch {
    throw new Error(
      `Could not find header row (Date / ${registerType === 'sales' ? 'Sales' : 'Purchase'} / IGST / CGST / SGST) in "${fileName}".`,
    );
  }
}

function buildVariance(
  monthKey: string,
  monthLabel: string,
  comparison: string,
  a: TaxBreakdown | null,
  b: TaxBreakdown | null,
  compareTaxable: boolean,
): VarianceFlag | null {
  if (!a || !b) return null;
  const taxableDiff = compareTaxable ? round2(a.taxableValue - b.taxableValue) : 0;
  const igstDiff = round2(a.igst - b.igst);
  const cgstDiff = round2(a.cgst - b.cgst);
  const sgstDiff = round2(a.sgst - b.sgst);
  const totalTaxDiff = round2(igstDiff + cgstDiff + sgstDiff);

  const absMax = Math.max(
    Math.abs(taxableDiff),
    Math.abs(igstDiff),
    Math.abs(cgstDiff),
    Math.abs(sgstDiff),
    Math.abs(totalTaxDiff),
  );

  let severity: VarianceSeverity = 'match';
  if (absMax > 10) {
    severity = 'critical';
  } else if (absMax > 0.5) {
    severity = 'minor';
  }

  let note = 'Exact match (within ₹0.50 rounding)';
  if (severity === 'minor') {
    note = 'Minor rounding variance (≤ ₹10.00)';
  } else if (severity === 'critical') {
    const parts: string[] = [];
    if (Math.abs(taxableDiff) > 1) parts.push(`Taxable Δ ₹${taxableDiff.toLocaleString('en-IN')}`);
    if (Math.abs(totalTaxDiff) > 1) parts.push(`Total Tax Δ ₹${totalTaxDiff.toLocaleString('en-IN')}`);
    note = parts.join(' · ') || 'Variance detected';
  }

  return {
    id: `${monthKey}-${comparison}`,
    monthKey,
    monthLabel,
    comparison,
    severity,
    taxableDiff,
    igstDiff,
    cgstDiff,
    sgstDiff,
    totalTaxDiff,
    note,
  };
}

export interface UploadedInputFile {
  buffer: Buffer;
  fileName: string;
  mimeType?: string;
}

export interface ExtractionInputs {
  targetMonthKey?: string;
  gstr3bFiles: UploadedInputFile[];
  gstr1Files: UploadedInputFile[];
  gstr2bFiles: UploadedInputFile[];
  tallySalesFiles: UploadedInputFile[];
  tallyPurchaseFiles: UploadedInputFile[];
  tallyCreditNoteFiles?: UploadedInputFile[];
  tallyDebitNoteFiles?: UploadedInputFile[];
  table8aFiles?: UploadedInputFile[];
  gstr9SystemFiles?: UploadedInputFile[];
  taxLiabilityFiles?: UploadedInputFile[];
}

function emptyGstr9System(): Gstr9SystemSummary {
  return {
    financialYear: '2025-26',
    table4Outward: emptyBreakdown(),
    table5Exempt: emptyBreakdown(),
    table6aItc3b: emptyBreakdown(),
    table6bInputsItc: emptyBreakdown(),
    table8aAutoItc: emptyBreakdown(),
    table9TaxPayable: emptyBreakdown(),
    table9TaxPaidCash: emptyBreakdown(),
    table9TaxPaidItc: emptyBreakdown(),
  };
}

function mergeGstr9Systems(a: Gstr9SystemSummary, b: Gstr9SystemSummary): Gstr9SystemSummary {
  return {
    financialYear: b.financialYear || a.financialYear,
    table4Outward: addBreakdowns(a.table4Outward, b.table4Outward),
    table5Exempt: addBreakdowns(a.table5Exempt, b.table5Exempt),
    table6aItc3b: addBreakdowns(a.table6aItc3b, b.table6aItc3b),
    table6bInputsItc: addBreakdowns(a.table6bInputsItc, b.table6bInputsItc),
    table8aAutoItc: addBreakdowns(a.table8aAutoItc, b.table8aAutoItc),
    table9TaxPayable: addBreakdowns(a.table9TaxPayable, b.table9TaxPayable),
    table9TaxPaidCash: addBreakdowns(a.table9TaxPaidCash, b.table9TaxPaidCash),
    table9TaxPaidItc: addBreakdowns(a.table9TaxPaidItc, b.table9TaxPaidItc),
  };
}

function mergeTable8aRegisters(a: Table8aRegisterSummary, b: Table8aRegisterSummary): Table8aRegisterSummary {
  const eligibleB2b = addBreakdowns(a.eligibleB2b, b.eligibleB2b);
  const creditNotes = addBreakdowns(a.creditNotes, b.creditNotes);
  const ineligible = addBreakdowns(a.ineligible, b.ineligible);
  const wrongPosIneligible = addBreakdowns(
    a.wrongPosIneligible ?? emptyBreakdown(),
    b.wrongPosIneligible ?? emptyBreakdown(),
  );
  const grossB2b = addBreakdowns(a.grossB2b ?? emptyBreakdown(), b.grossB2b ?? emptyBreakdown());
  const rcmExcluded = addBreakdowns(a.rcmExcluded ?? emptyBreakdown(), b.rcmExcluded ?? emptyBreakdown());
  const amendedAdjustment = addBreakdowns(
    a.amendedAdjustment ?? emptyBreakdown(),
    b.amendedAdjustment ?? emptyBreakdown(),
  );
  const nextFySpillover8c = addBreakdowns(
    a.nextFySpillover8c ?? emptyBreakdown(),
    b.nextFySpillover8c ?? emptyBreakdown(),
  );
  return {
    eligibleB2b,
    creditNotes,
    ineligible,
    wrongPosIneligible,
    grossB2b,
    rcmExcluded,
    amendedAdjustment,
    nextFySpillover8c,
    netAvailable8a: {
      taxableValue: round2(eligibleB2b.taxableValue - creditNotes.taxableValue),
      igst: round2(eligibleB2b.igst - creditNotes.igst),
      cgst: round2(eligibleB2b.cgst - creditNotes.cgst),
      sgst: round2(eligibleB2b.sgst - creditNotes.sgst),
    },
    rowCount: a.rowCount + b.rowCount,
    eligibleRows: a.eligibleRows + b.eligibleRows,
    ineligibleRows: a.ineligibleRows + b.ineligibleRows,
    sheetBreakdown: [...a.sheetBreakdown, ...b.sheetBreakdown],
  };
}

function hasUsableTable8a(reg: Table8aRegisterSummary | null | undefined): reg is Table8aRegisterSummary {
  if (!reg) return false;
  const netTax = Math.abs(reg.netAvailable8a.igst) + Math.abs(reg.netAvailable8a.cgst) + Math.abs(reg.netAvailable8a.sgst);
  const ineligTax = Math.abs(reg.ineligible.igst) + Math.abs(reg.ineligible.cgst) + Math.abs(reg.ineligible.sgst);
  return (reg.rowCount > 0 && (netTax > 0 || ineligTax > 0)) || netTax > 0 || ineligTax > 0;
}

export interface Table8aExtractionResult extends Table8aRegisterSummary {
  items?: ExtractedInvoiceRow[];
}

export async function extractTable8aFile(
  buffer: Buffer,
  fileName: string,
  mimeType?: string,
): Promise<Table8aExtractionResult> {
  const format = detectFileFormat(fileName, mimeType);
  if (format === 'pdf') {
    const pdfLines = await extractPdfTextLines(buffer);
    let eligibleB2b = emptyBreakdown();
    let creditNotes = emptyBreakdown();
    let ineligible = emptyBreakdown();
    let rowCount = 0;
    let eligibleRows = 0;
    let ineligibleRows = 0;
    const gstinRegex = /\b\d{2}[A-Z]{5}\d{4}[A-Z][A-Z\d]Z[A-Z\d]\b/;

    for (let i = 0; i < pdfLines.length; i++) {
      const win = collectPdfRowWindow(pdfLines, i, {
        maxLookahead: 2,
        stopPattern: /^(?:b2b|cdnr|ineligible|blocked|total\s+8a|\d{2}[A-Z]{5}\d{4}[A-Z])/i,
        minNumbers: 3,
      });
      const nums = win.nums;
      const lower = win.text.toLowerCase();
      const hasGstin = gstinRegex.test(win.text);

      if (nums.length >= 4 && (lower.includes('ineligible') || lower.includes('blocked') || lower.includes('17(5)'))) {
        const val = pickGstr1RowNumbers(nums, false);
        ineligible = addBreakdowns(ineligible, val);
        rowCount++;
        ineligibleRows++;
        i = win.endIdx;
      } else if (nums.length >= 4 && (lower.includes('credit note') || lower.includes('cdnr'))) {
        const val = pickGstr1RowNumbers(nums, false);
        creditNotes = addBreakdowns(creditNotes, val);
        rowCount++;
        eligibleRows++;
        i = win.endIdx;
      } else if (
        nums.length >= 3 &&
        (lower.includes('b2b') ||
          lower.includes('eligible') ||
          lower.includes('total 8a') ||
          (/\b8a\b/.test(lower) && lower.includes('gstr-2b')) ||
          hasGstin)
      ) {
        const val = pickGstr1RowNumbers(nums, nums.length >= 6);
        eligibleB2b = addBreakdowns(eligibleB2b, val);
        rowCount++;
        eligibleRows++;
        i = win.endIdx;
      }
    }

    if (rowCount > 0) {
      return {
        eligibleB2b,
        creditNotes,
        ineligible,
        netAvailable8a: {
          taxableValue: round2(eligibleB2b.taxableValue - creditNotes.taxableValue),
          igst: round2(eligibleB2b.igst - creditNotes.igst),
          cgst: round2(eligibleB2b.cgst - creditNotes.cgst),
          sgst: round2(eligibleB2b.sgst - creditNotes.sgst),
        },
        rowCount,
        eligibleRows,
        ineligibleRows,
        sheetBreakdown: [
          {
            sheetName: 'PDF Summary',
            rows: rowCount,
            taxableValue: round2(eligibleB2b.taxableValue - creditNotes.taxableValue),
            totalTax: round2(
              eligibleB2b.igst + eligibleB2b.cgst + eligibleB2b.sgst - (creditNotes.igst + creditNotes.cgst + creditNotes.sgst),
            ),
          },
        ],
      };
    }

    const parsed = await callGeminiStructuredJson(
      [
        { type: 'document', mime_type: 'application/pdf', data: buffer.toString('base64') },
        {
          type: 'text',
          text: [
            'Extract Indian GST GSTR-9 Table 8A Register totals from this PDF.',
            'Return eligibleB2b (B2B/B2BA/ISD/IMPG eligible totals), creditNotes (CDNR credit note totals), ineligible (ineligible/blocked ITC totals), and rowCount.',
            `Filename context: "${fileName}"`,
          ].join('\n'),
        },
      ],
      {
        type: 'object',
        properties: {
          eligibleB2b: {
            type: 'object',
            properties: {
              taxableValue: { type: 'number' },
              igst: { type: 'number' },
              cgst: { type: 'number' },
              sgst: { type: 'number' },
            },
            required: ['taxableValue', 'igst', 'cgst', 'sgst'],
          },
          creditNotes: {
            type: 'object',
            properties: {
              taxableValue: { type: 'number' },
              igst: { type: 'number' },
              cgst: { type: 'number' },
              sgst: { type: 'number' },
            },
            required: ['taxableValue', 'igst', 'cgst', 'sgst'],
          },
          ineligible: {
            type: 'object',
            properties: {
              taxableValue: { type: 'number' },
              igst: { type: 'number' },
              cgst: { type: 'number' },
              sgst: { type: 'number' },
            },
            required: ['taxableValue', 'igst', 'cgst', 'sgst'],
          },
          rowCount: { type: 'integer' },
        },
        required: ['eligibleB2b', 'creditNotes', 'ineligible', 'rowCount'],
      },
      `Table 8A PDF "${fileName}"`,
      pdfDiagnosticHint(pdfLines),
    );

    const eB2b: TaxBreakdown = {
      taxableValue: round2(parsed.eligibleB2b?.taxableValue),
      igst: round2(parsed.eligibleB2b?.igst),
      cgst: round2(parsed.eligibleB2b?.cgst),
      sgst: round2(parsed.eligibleB2b?.sgst),
    };
    const cNotes: TaxBreakdown = {
      taxableValue: round2(parsed.creditNotes?.taxableValue),
      igst: round2(parsed.creditNotes?.igst),
      cgst: round2(parsed.creditNotes?.cgst),
      sgst: round2(parsed.creditNotes?.sgst),
    };
    const inelig: TaxBreakdown = {
      taxableValue: round2(parsed.ineligible?.taxableValue),
      igst: round2(parsed.ineligible?.igst),
      cgst: round2(parsed.ineligible?.cgst),
      sgst: round2(parsed.ineligible?.sgst),
    };
    return {
      eligibleB2b: eB2b,
      creditNotes: cNotes,
      ineligible: inelig,
      netAvailable8a: {
        taxableValue: round2(eB2b.taxableValue - cNotes.taxableValue),
        igst: round2(eB2b.igst - cNotes.igst),
        cgst: round2(eB2b.cgst - cNotes.cgst),
        sgst: round2(eB2b.sgst - cNotes.sgst),
      },
      rowCount: Number(parsed.rowCount) || 1,
      eligibleRows: Number(parsed.rowCount) || 1,
      ineligibleRows: 0,
      sheetBreakdown: [
        {
          sheetName: 'PDF Document',
          rows: Number(parsed.rowCount) || 1,
          taxableValue: round2(eB2b.taxableValue - cNotes.taxableValue),
          totalTax: round2(eB2b.igst + eB2b.cgst + eB2b.sgst - (cNotes.igst + cNotes.cgst + cNotes.sgst)),
        },
      ],
    };
  }

  const isCsv = fileName.toLowerCase().endsWith('.csv');
  const workbook = XLSX.read(buffer, isCsv ? { type: 'buffer', raw: true } : { type: 'buffer', cellDates: false });

  let eligibleB2b = emptyBreakdown();
  let creditNotes = emptyBreakdown();
  let ineligible = emptyBreakdown();
  let wrongPosIneligible = emptyBreakdown();
  let grossB2b = emptyBreakdown();
  let rcmExcluded = emptyBreakdown();
  let nextFySpillover8c = emptyBreakdown();
  let rowCount = 0;
  let eligibleRows = 0;
  let ineligibleRows = 0;
  const sheetBreakdown: Table8aRegisterSummary['sheetBreakdown'] = [];
  const items: ExtractedInvoiceRow[] = [];

  const detect8aExtraCols = (
    rows: unknown[][],
    hdrIdx: number,
    baseIgstCol: number,
    baseCgstCol: number,
    baseSgstCol: number,
  ) => {
    let eligibilityCol = -1;
    let reasonCol = -1;
    let noteTypeCol = -1;
    let rcmCol = -1;
    let actualIgstCol = -1;
    let actualCgstCol = -1;
    let actualSgstCol = -1;

    for (let rr = Math.max(0, hdrIdx - 1); rr <= Math.min(rows.length - 1, hdrIdx + 1); rr++) {
      const hdrRow = rows[rr] || [];
      hdrRow.forEach((cell, idx) => {
        const c = normalizeHeaderCell(cell);
        if (!c || c.length > 75) return;
        if (
          eligibilityCol === -1 &&
          (c.includes('itc avail') || c.includes('eligib') || c === 'status' || c.includes('itc status'))
        ) {
          eligibilityCol = idx;
        }
        if (reasonCol === -1 && (c.includes('reason') || c.includes('remark'))) {
          reasonCol = idx;
        }
        if (
          noteTypeCol === -1 &&
          (c.includes('note type') || c.includes('doc type') || c.includes('document type'))
        ) {
          noteTypeCol = idx;
        }
        if (rcmCol === -1 && c.includes('reverse charge')) {
          rcmCol = idx;
        }
      });
    }

    // GSTN R9_8A places "Actual ITC amount considered for 8A Summary computation" right AFTER ITC Availability
    if (eligibilityCol >= 0) {
      for (let rr = Math.max(0, hdrIdx - 1); rr <= Math.min(rows.length - 1, hdrIdx + 1); rr++) {
        const hdrRow = rows[rr] || [];
        hdrRow.forEach((cell, idx) => {
          if (idx <= eligibilityCol) return;
          const c = normalizeHeaderCell(cell);
          if (!c || /\brate\b/.test(c)) return;
          if (actualIgstCol === -1 && (c.includes('igst') || c.includes('integrated'))) actualIgstCol = idx;
          if (actualCgstCol === -1 && (c.includes('cgst') || c.includes('central'))) actualCgstCol = idx;
          if (
            actualSgstCol === -1 &&
            (c.includes('sgst') || c.includes('utgst') || c.includes('state/ut') || c.includes('state tax'))
          ) {
            actualSgstCol = idx;
          }
        });
      }
    }

    const hasActualCols =
      actualIgstCol > baseIgstCol || actualCgstCol > baseCgstCol || actualSgstCol > baseSgstCol;

    return {
      eligibilityCol,
      reasonCol,
      noteTypeCol,
      rcmCol,
      actualIgstCol: hasActualCols ? actualIgstCol : -1,
      actualCgstCol: hasActualCols ? actualCgstCol : -1,
      actualSgstCol: hasActualCols ? actualSgstCol : -1,
    };
  };

  const scanWorkbookSheets = (includeSummaryTabs: boolean) => {
    for (const sheetName of workbook.SheetNames) {
      const lowerSheet = sheetName.trim().toLowerCase();
      if (
        lowerSheet === 'read me' ||
        lowerSheet === 'notes' ||
        lowerSheet.includes('instruction') ||
        (!includeSummaryTabs && lowerSheet === 'summary')
      ) {
        continue;
      }

      const rows = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[sheetName], {
        header: 1,
        raw: true,
        defval: '',
      });
      if (rows.length <= 1) continue;

      let { headerRowIdx, taxableCol, igstCol, cgstCol, sgstCol, periodCol } = findGstr2bHeaderAndCols(
        rows,
        Math.min(rows.length, 600),
      );
      if (taxableCol === -1 && igstCol === -1 && cgstCol === -1 && sgstCol === -1) continue;

      let { gstinCol, partyCol, docNoCol, dateCol } = findPortalMetadataCols(rows, headerRowIdx);
      const sheetPeriod = extractPeriodFromRows(rows, Math.max(1, headerRowIdx + 1), sheetName, fileName);
      const activeFy = sheetPeriod.fy ?? DEFAULT_FY_2025_26;
      const fyEndMonthKey = `${activeFy.endYear}-03`;
      const defaultSheetMonth =
        sheetPeriod.monthKey || extractMonthFromFileName(fileName, activeFy) || `${activeFy.startYear}-04`;

      let extraCols = detect8aExtraCols(rows, headerRowIdx, igstCol, cgstCol, sgstCol);

      const startRow = Math.max(1, headerRowIdx + 1);
      let isCdnrSection = lowerSheet.includes('cdnr') || lowerSheet.includes('credit note');
      let isAmendedSection = /\b(?:b2ba|cdnra|ecoa)\b/i.test(lowerSheet) || lowerSheet.includes('amend');
      let sheetRows = 0;
      let sheetTaxable = 0;
      let sheetTax = 0;

      for (let r = startRow; r < rows.length; r++) {
        const row = rows[r] || [];
        if (row.every((v) => v === '' || v === null || v === undefined)) continue;
        if (isTotalOrColumnNumberRow(row)) continue;

        const firstFewLower = row
          .slice(0, 10)
          .map((v) => normalizeHeaderCell(v))
          .filter(Boolean)
          .join(' ');
        const fullRowLower = row
          .map((v) => normalizeHeaderCell(v))
          .filter(Boolean)
          .join(' ');

        // Handle stacked CSV exports where B2B / B2BA / B2B-CDNR / ECO sections follow sequentially
        if (isCsv) {
          if (fullRowLower.includes('debit/credit notes') || fullRowLower.includes('credit/debit notes')) {
            isCdnrSection = true;
            isAmendedSection = fullRowLower.includes('amendment');
            continue;
          }
          if (fullRowLower.includes('amendments to previously') || fullRowLower.includes('amendments to documents')) {
            isAmendedSection = true;
            isCdnrSection = fullRowLower.includes('credit/debit') || fullRowLower.includes('debit/credit');
            continue;
          }
          if (fullRowLower.includes('documents reported by eco')) {
            isCdnrSection = false;
            isAmendedSection = fullRowLower.includes('amendments');
            continue;
          }
          if (fullRowLower.includes('taxable value') && (fullRowLower.includes('gstin') || fullRowLower.includes('itc avail'))) {
            const subSlice = rows.slice(r, Math.min(rows.length, r + 6));
            const subHdr = findGstr2bHeaderAndCols(subSlice);
            if (subHdr.headerRowIdx >= 0) {
              const absHdr = r + subHdr.headerRowIdx;
              headerRowIdx = absHdr;
              taxableCol = subHdr.taxableCol;
              igstCol = subHdr.igstCol;
              cgstCol = subHdr.cgstCol;
              sgstCol = subHdr.sgstCol;
              periodCol = subHdr.periodCol;
              ({ gstinCol, partyCol, docNoCol, dateCol } = findPortalMetadataCols(rows, absHdr));
              extraCols = detect8aExtraCols(rows, absHdr, igstCol, cgstCol, sgstCol);
              r = absHdr;
              continue;
            }
          }
        }

        // Skip CA working-paper summary footer rows below invoice list (e.g. "Total Purchase As per 8A", "Less: RCM...", "Net ITC...")
        if (/^(?:less\s*:|net\s+itc|total\s+(?:purchase|itc|of))/i.test(firstFewLower)) {
          continue;
        }
        const gstinVal = gstinCol >= 0 ? String(row[gstinCol] ?? '').trim().toUpperCase() : '';
        const docVal = docNoCol >= 0 ? String(row[docNoCol] ?? '').trim() : '';
        if (gstinCol >= 0 && docNoCol >= 0 && !gstinVal && !docVal && /^(?:less|total|net|add|sub)/i.test(firstFewLower)) {
          continue;
        }

        const taxable = taxableCol >= 0 ? parseNumeric(row[taxableCol]) : 0;
        const grossIgst = igstCol >= 0 ? parseNumeric(row[igstCol]) : 0;
        const grossCgst = cgstCol >= 0 ? parseNumeric(row[cgstCol]) : 0;
        const grossSgst = sgstCol >= 0 ? parseNumeric(row[sgstCol]) : 0;
        const {
          eligibilityCol,
          reasonCol,
          noteTypeCol,
          rcmCol,
          actualIgstCol,
          actualCgstCol,
          actualSgstCol,
        } = extraCols;
        const hasDualCols = actualIgstCol >= 0 || actualCgstCol >= 0 || actualSgstCol >= 0;
        const actualIgst = hasDualCols ? (actualIgstCol >= 0 ? parseNumeric(row[actualIgstCol]) : 0) : grossIgst;
        const actualCgst = hasDualCols ? (actualCgstCol >= 0 ? parseNumeric(row[actualCgstCol]) : 0) : grossCgst;
        const actualSgst = hasDualCols ? (actualSgstCol >= 0 ? parseNumeric(row[actualSgstCol]) : 0) : grossSgst;

        const grossTaxSum = round2(grossIgst + grossCgst + grossSgst);
        const actualTaxSum = round2(actualIgst + actualCgst + actualSgst);
        if (taxable === 0 && grossTaxSum === 0 && actualTaxSum === 0) continue;

        const grossEntry: TaxBreakdown = { taxableValue: taxable, igst: grossIgst, cgst: grossCgst, sgst: grossSgst };
        const effectiveEntry: TaxBreakdown = { taxableValue: taxable, igst: actualIgst, cgst: actualCgst, sgst: actualSgst };

        const eligVal = eligibilityCol >= 0 ? normalizeHeaderCell(row[eligibilityCol]) : '';
        const reasonVal = reasonCol >= 0 ? normalizeHeaderCell(row[reasonCol]) : '';
        const rcmVal = rcmCol >= 0 ? normalizeHeaderCell(row[rcmCol]) : '';
        const isRcmRow =
          rcmVal === 'y' ||
          rcmVal === 'yes' ||
          reasonVal.includes('rev charge') ||
          reasonVal.includes('reverse charge');

        const isPosIneligible =
          reasonVal.includes('place of supply') ||
          /\bpos\b/i.test(reasonVal) ||
          eligVal.includes('place of supply') ||
          /\bpos\b/i.test(eligVal);
        const isIneligible =
          !isRcmRow &&
          (eligVal === 'no' ||
            eligVal === 'n' ||
            eligVal.includes('ineligible') ||
            eligVal.includes('blocked') ||
            eligVal.includes('not available') ||
            isPosIneligible);

        const noteTypeVal = noteTypeCol >= 0 ? normalizeHeaderCell(row[noteTypeCol]) : '';
        const isCreditNoteRow =
          isCdnrSection
            ? !(noteTypeVal.includes('debit') || noteTypeVal === 'dn' || noteTypeVal === 'd')
            : noteTypeVal.includes('credit') || noteTypeVal === 'cn' || noteTypeVal === 'c';

        let rowMonth = defaultSheetMonth;
        if (periodCol >= 0 && row[periodCol] !== '' && row[periodCol] !== null && row[periodCol] !== undefined) {
          const parsedCellMonth = normalizeMonthKey(row[periodCol], activeFy);
          if (parsedCellMonth) rowMonth = adjustIndianFyMonthKey(parsedCellMonth, { fileName });
        } else if (dateCol >= 0 && row[dateCol] !== '' && row[dateCol] !== null && row[dateCol] !== undefined) {
          const parsedDateMonth = normalizeMonthKey(row[dateCol], activeFy);
          if (parsedDateMonth) rowMonth = adjustIndianFyMonthKey(parsedDateMonth, { fileName });
        }

        const isSupersededZeroRow = hasDualCols && actualTaxSum === 0 && grossTaxSum > 0;

        if (!isAmendedSection && !isCreditNoteRow) {
          grossB2b = addBreakdowns(grossB2b, grossEntry);
        }

        if (isRcmRow) {
          if (!isAmendedSection && !isCreditNoteRow) {
            rcmExcluded = addBreakdowns(rcmExcluded, grossEntry);
          }
          rowCount++;
          continue;
        }

        if (isIneligible) {
          ineligible = addBreakdowns(ineligible, grossEntry);
          if (isPosIneligible) {
            wrongPosIneligible = addBreakdowns(wrongPosIneligible, grossEntry);
          }
          ineligibleRows++;
        } else if (isCreditNoteRow) {
          if (!isSupersededZeroRow) {
            creditNotes = addBreakdowns(creditNotes, effectiveEntry);
            if (rowMonth > fyEndMonthKey) {
              nextFySpillover8c = subtractBreakdowns(nextFySpillover8c, effectiveEntry);
            }
            eligibleRows++;
          }
        } else {
          if (!isSupersededZeroRow) {
            eligibleB2b = addBreakdowns(eligibleB2b, effectiveEntry);
            if (rowMonth > fyEndMonthKey) {
              nextFySpillover8c = addBreakdowns(nextFySpillover8c, effectiveEntry);
            }
            eligibleRows++;
          }
        }

        if (!isSupersededZeroRow) {
          items.push({
            monthKey: rowMonth,
            docNo: docVal,
            date: dateCol >= 0 ? formatExcelDateScalar(row[dateCol]) : '',
            partyName: partyCol >= 0 ? String(row[partyCol] ?? '').trim() : '',
            gstin: gstinVal,
            isCreditNote: isCreditNoteRow,
            isIneligible,
            taxableValue: round2(effectiveEntry.taxableValue),
            igst: round2(effectiveEntry.igst),
            cgst: round2(effectiveEntry.cgst),
            sgst: round2(effectiveEntry.sgst),
          });
          const sign = isCreditNoteRow && !isIneligible ? -1 : 1;
          sheetTaxable = round2(sheetTaxable + sign * effectiveEntry.taxableValue);
          sheetTax = round2(sheetTax + sign * (effectiveEntry.igst + effectiveEntry.cgst + effectiveEntry.sgst));
        }

        rowCount++;
        sheetRows++;
      }

      if (sheetRows > 0) {
        sheetBreakdown.push({
          sheetName,
          rows: sheetRows,
          taxableValue: sheetTaxable,
          totalTax: sheetTax,
        });
      }
    }
  };

  scanWorkbookSheets(false);
  if (rowCount === 0) {
    scanWorkbookSheets(true);
  }

  const nonRcmIneligGross = subtractBreakdowns(subtractBreakdowns(grossB2b, rcmExcluded), ineligible);
  const amendedAdjustmentRaw = subtractBreakdowns(nonRcmIneligGross, eligibleB2b);
  const amendedAdjustment: TaxBreakdown =
    Math.abs(amendedAdjustmentRaw.taxableValue) > 0.01 ||
    Math.abs(amendedAdjustmentRaw.igst) > 0.01 ||
    Math.abs(amendedAdjustmentRaw.cgst) > 0.01 ||
    Math.abs(amendedAdjustmentRaw.sgst) > 0.01
      ? amendedAdjustmentRaw
      : emptyBreakdown();

  return {
    eligibleB2b,
    creditNotes,
    ineligible,
    wrongPosIneligible,
    grossB2b,
    rcmExcluded,
    amendedAdjustment,
    nextFySpillover8c,
    netAvailable8a: {
      taxableValue: round2(eligibleB2b.taxableValue - creditNotes.taxableValue),
      igst: round2(eligibleB2b.igst - creditNotes.igst),
      cgst: round2(eligibleB2b.cgst - creditNotes.cgst),
      sgst: round2(eligibleB2b.sgst - creditNotes.sgst),
    },
    rowCount,
    eligibleRows,
    ineligibleRows,
    sheetBreakdown,
    items,
  };
}

function tryDeterministicGstr9SystemLines(lines: string[], fileName?: string): Gstr9SystemSummary | null {
  if (lines.length === 0) return null;
  const out = emptyGstr9System();
  const topText = lines.slice(0, 35).join(' ');
  const fy = parseFinancialYear(topText) || (fileName ? parseFinancialYear(fileName) : null);
  if (fy) {
    out.financialYear = `${fy.startYear}-${String(fy.endYear).slice(-2)}`;
  }

  let hits = 0;
  let inTable9Section = false;
  const gstr9Stop = /^(?:4[a-n]\b|5[a-n]\b|6[a-o]\b|7[a-j]\b|8[a-k]\b|9\b|[a-o]\.\s)/i;

  for (let i = 0; i < lines.length; i++) {
    const rawLower = lines[i].toLowerCase().trim();
    if (rawLower.includes('table 9') || rawLower.includes('details of tax paid as declared')) {
      inTable9Section = true;
    } else if (rawLower.includes('table 10') || rawLower.includes('part v')) {
      inTable9Section = false;
    }

    const looksLikeTable5 =
      rawLower.includes('5m') ||
      rawLower.includes('5n') ||
      rawLower.includes('sub-total (5a') ||
      rawLower.includes('sub-total (a to f') ||
      rawLower.includes('not payable');

    const win = collectPdfRowWindow(lines, i, {
      maxLookahead: 3,
      stopPattern: gstr9Stop,
      minNumbers: looksLikeTable5 ? 1 : 3,
      allowBlankDashes: true,
    });
    const nums = win.nums;
    if (nums.length === 0) continue;

    const lower = win.text.toLowerCase();
    const compact = lower.replace(/\s+/g, '');

    // Table 4N / Total Outward Taxable Supplies on which tax is payable
    if (
      nums.length >= 4 &&
      !lower.includes('input tax credit') &&
      !lower.includes('table 4a') &&
      (compact.includes('4n') ||
        lower.includes('4n.') ||
        lower.includes('n. supplies and advances on which tax is to be paid') ||
        lower.includes('supplies and advances on which tax is to be paid') ||
        (/\btable\s*4\b/.test(lower) && lower.includes('total')))
    ) {
      out.table4Outward = { taxableValue: nums[0], igst: nums[1], cgst: nums[2], sgst: nums[3] };
      hits++;
      i = win.endIdx;
      continue;
    }

    // Table 5M / 5N Outward supplies on which tax is not payable (Exempt/Nil/Non-GST)
    if (
      nums.length >= 1 &&
      (compact.includes('5m') ||
        compact.includes('5n') ||
        lower.includes('sub-total (5a to 5f') ||
        lower.includes('sub-total (a to f') ||
        lower.includes('supplies on which tax is not payable'))
    ) {
      out.table5Exempt = { taxableValue: nums[0], igst: 0, cgst: 0, sgst: 0 };
      hits++;
      i = win.endIdx;
      continue;
    }

    // Table 6A: Total ITC availed through FORM GSTR-3B
    if (
      nums.length >= 3 &&
      (compact.includes('6a') ||
        lower.includes('6a.') ||
        lower.includes('total amount of input tax credit availed through form gstr-3b'))
    ) {
      out.table6aItc3b = { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
      hits++;
      i = win.endIdx;
      continue;
    }

    // Table 6O: Total ITC availed
    if (
      nums.length >= 3 &&
      (compact.includes('6o') ||
        lower.includes('6o.') ||
        lower.includes('total itc availed') ||
        lower.includes('o. total itc availed'))
    ) {
      out.table6bInputsItc = { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
      hits++;
      i = win.endIdx;
      continue;
    }

    // Table 8A: ITC as per GSTR-2A / GSTR-2B
    if (
      nums.length >= 3 &&
      (compact.includes('8a') ||
        lower.includes('8a.') ||
        lower.includes('itc as per gstr-2a') ||
        lower.includes('itc as per gstr-2b') ||
        lower.includes('table 8a'))
    ) {
      out.table8aAutoItc = { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
      hits++;
      i = win.endIdx;
      continue;
    }

    // Table 9 Summary-row layout (Tax Payable / Paid in Cash / Paid through ITC rows)
    if (nums.length >= 3 && lower.includes('tax payable') && !lower.includes('not payable') && !lower.includes('paid through cash')) {
      out.table9TaxPayable = { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
      hits++;
      i = win.endIdx;
      continue;
    }
    if (nums.length >= 3 && (lower.includes('paid through cash') || lower.includes('paid in cash')) && !lower.includes('tax payable')) {
      out.table9TaxPaidCash = { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
      hits++;
      i = win.endIdx;
      continue;
    }
    if (nums.length >= 3 && (lower.includes('paid through itc') || lower.includes('paid by itc')) && !lower.includes('tax payable')) {
      out.table9TaxPaidItc = { taxableValue: 0, igst: nums[0], cgst: nums[1], sgst: nums[2] };
      hits++;
      i = win.endIdx;
      continue;
    }

    // Official GST Portal Table 9 per-tax-head rows: [Tax Payable, Paid through Cash, ITC IGST, ITC CGST, ITC SGST, Cess]
    if (inTable9Section && nums.length >= 5) {
      const itcPaidForRow = round2((nums[2] ?? 0) + (nums[3] ?? 0) + (nums[4] ?? 0));
      if (lower.includes('integrated tax')) {
        out.table9TaxPayable.igst = nums[0];
        out.table9TaxPaidCash.igst = nums[1];
        out.table9TaxPaidItc.igst = itcPaidForRow;
        hits++;
        i = win.endIdx;
      } else if (lower.includes('central tax')) {
        out.table9TaxPayable.cgst = nums[0];
        out.table9TaxPaidCash.cgst = nums[1];
        out.table9TaxPaidItc.cgst = itcPaidForRow;
        hits++;
        i = win.endIdx;
      } else if (lower.includes('state/ut tax') || lower.includes('state tax')) {
        out.table9TaxPayable.sgst = nums[0];
        out.table9TaxPaidCash.sgst = nums[1];
        out.table9TaxPaidItc.sgst = itcPaidForRow;
        hits++;
        i = win.endIdx;
      }
    }
  }

  return hits > 0 ? out : null;
}

export async function extractGstr9SystemFile(
  buffer: Buffer,
  fileName: string,
  mimeType?: string,
): Promise<Gstr9SystemSummary> {
  const format = detectFileFormat(fileName, mimeType);
  if (format === 'spreadsheet') {
    const isCsv = fileName.toLowerCase().endsWith('.csv');
    const wb = XLSX.read(buffer, isCsv ? { type: 'buffer', raw: true } : { type: 'buffer', cellDates: false });
    const lines: string[] = [];
    for (const sName of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[sName], { header: 1, raw: true, defval: '' });
      for (const r of rows) {
        const joined = r.map((c) => String(c ?? '').trim()).filter(Boolean).join(' ');
        if (joined) lines.push(joined);
      }
    }
    const deterministic = tryDeterministicGstr9SystemLines(lines, fileName);
    if (deterministic) return deterministic;

    const preview = workbookToTextPreview(wb);
    const parsed = await callGeminiStructuredJson(
      `Extract Indian GST GSTR-9 System Generated Summary figures (Tables 4N, 5M, 6A, 6O, 8A, and Table 9 Payable/Cash/ITC) from "${fileName}".\n\n${preview}`,
      {
        type: 'object',
        properties: {
          financialYear: { type: 'string' },
          table4Outward: { type: 'object', properties: { taxableValue: { type: 'number' }, igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['taxableValue', 'igst', 'cgst', 'sgst'] },
          table5Exempt: { type: 'object', properties: { taxableValue: { type: 'number' } }, required: ['taxableValue'] },
          table6aItc3b: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
          table6bInputsItc: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
          table8aAutoItc: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
          table9TaxPayable: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
          table9TaxPaidCash: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
          table9TaxPaidItc: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
        },
        required: ['financialYear', 'table4Outward', 'table6aItc3b', 'table8aAutoItc'],
      },
      `GSTR-9 System "${fileName}"`,
      'spreadsheet missing standard Table 4N / 6A / 8A labels',
    );
    return {
      financialYear: String(parsed.financialYear || '2025-26'),
      table4Outward: {
        taxableValue: round2(parsed.table4Outward?.taxableValue),
        igst: round2(parsed.table4Outward?.igst),
        cgst: round2(parsed.table4Outward?.cgst),
        sgst: round2(parsed.table4Outward?.sgst),
      },
      table5Exempt: { taxableValue: round2(parsed.table5Exempt?.taxableValue), igst: 0, cgst: 0, sgst: 0 },
      table6aItc3b: { taxableValue: 0, igst: round2(parsed.table6aItc3b?.igst), cgst: round2(parsed.table6aItc3b?.cgst), sgst: round2(parsed.table6aItc3b?.sgst) },
      table6bInputsItc: { taxableValue: 0, igst: round2(parsed.table6bInputsItc?.igst), cgst: round2(parsed.table6bInputsItc?.cgst), sgst: round2(parsed.table6bInputsItc?.sgst) },
      table8aAutoItc: { taxableValue: 0, igst: round2(parsed.table8aAutoItc?.igst), cgst: round2(parsed.table8aAutoItc?.cgst), sgst: round2(parsed.table8aAutoItc?.sgst) },
      table9TaxPayable: { taxableValue: 0, igst: round2(parsed.table9TaxPayable?.igst), cgst: round2(parsed.table9TaxPayable?.cgst), sgst: round2(parsed.table9TaxPayable?.sgst) },
      table9TaxPaidCash: { taxableValue: 0, igst: round2(parsed.table9TaxPaidCash?.igst), cgst: round2(parsed.table9TaxPaidCash?.cgst), sgst: round2(parsed.table9TaxPaidCash?.sgst) },
      table9TaxPaidItc: { taxableValue: 0, igst: round2(parsed.table9TaxPaidItc?.igst), cgst: round2(parsed.table9TaxPaidItc?.cgst), sgst: round2(parsed.table9TaxPaidItc?.sgst) },
    };
  }

  const pdfLines = await extractPdfTextLines(buffer);
  const deterministicPdf = tryDeterministicGstr9SystemLines(pdfLines, fileName);
  if (deterministicPdf) return deterministicPdf;

  const parsed = await callGeminiStructuredJson(
    [
      { type: 'document', mime_type: 'application/pdf', data: buffer.toString('base64') },
      {
        type: 'text',
        text: `Extract Indian GST GSTR-9 System Generated Summary figures (Tables 4N, 5M, 6A, 6O, 8A, and Table 9 Payable/Cash/ITC) from "${fileName}".`,
      },
    ],
    {
      type: 'object',
      properties: {
        financialYear: { type: 'string' },
        table4Outward: { type: 'object', properties: { taxableValue: { type: 'number' }, igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['taxableValue', 'igst', 'cgst', 'sgst'] },
        table5Exempt: { type: 'object', properties: { taxableValue: { type: 'number' } }, required: ['taxableValue'] },
        table6aItc3b: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
        table6bInputsItc: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
        table8aAutoItc: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
        table9TaxPayable: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
        table9TaxPaidCash: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
        table9TaxPaidItc: { type: 'object', properties: { igst: { type: 'number' }, cgst: { type: 'number' }, sgst: { type: 'number' } }, required: ['igst', 'cgst', 'sgst'] },
      },
      required: ['financialYear', 'table4Outward', 'table6aItc3b', 'table8aAutoItc'],
    },
    `GSTR-9 System PDF "${fileName}"`,
    pdfDiagnosticHint(pdfLines),
  );

  return {
    financialYear: String(parsed.financialYear || '2025-26'),
    table4Outward: {
      taxableValue: round2(parsed.table4Outward?.taxableValue),
      igst: round2(parsed.table4Outward?.igst),
      cgst: round2(parsed.table4Outward?.cgst),
      sgst: round2(parsed.table4Outward?.sgst),
    },
    table5Exempt: { taxableValue: round2(parsed.table5Exempt?.taxableValue), igst: 0, cgst: 0, sgst: 0 },
    table6aItc3b: { taxableValue: 0, igst: round2(parsed.table6aItc3b?.igst), cgst: round2(parsed.table6aItc3b?.cgst), sgst: round2(parsed.table6aItc3b?.sgst) },
    table6bInputsItc: { taxableValue: 0, igst: round2(parsed.table6bInputsItc?.igst), cgst: round2(parsed.table6bInputsItc?.cgst), sgst: round2(parsed.table6bInputsItc?.sgst) },
    table8aAutoItc: { taxableValue: 0, igst: round2(parsed.table8aAutoItc?.igst), cgst: round2(parsed.table8aAutoItc?.cgst), sgst: round2(parsed.table8aAutoItc?.sgst) },
    table9TaxPayable: { taxableValue: 0, igst: round2(parsed.table9TaxPayable?.igst), cgst: round2(parsed.table9TaxPayable?.cgst), sgst: round2(parsed.table9TaxPayable?.sgst) },
    table9TaxPaidCash: { taxableValue: 0, igst: round2(parsed.table9TaxPaidCash?.igst), cgst: round2(parsed.table9TaxPaidCash?.cgst), sgst: round2(parsed.table9TaxPaidCash?.sgst) },
    table9TaxPaidItc: { taxableValue: 0, igst: round2(parsed.table9TaxPaidItc?.igst), cgst: round2(parsed.table9TaxPaidItc?.cgst), sgst: round2(parsed.table9TaxPaidItc?.sgst) },
  };
}

function createEmptyTaxCompMonth(monthKey: string): TaxLiabilityComparisonMonth {
  const meta = getMonthMeta(monthKey);
  return {
    monthKey,
    monthLabel: meta.monthLabel,
    fyIndex: meta.fyIndex,
    summaryLiability1: emptyBreakdown(),
    summaryPaid3b: emptyBreakdown(),
    drc03Paid: emptyBreakdown(),
    outward3b: emptyBreakdown(),
    outward1: emptyBreakdown(),
    rcm3b: emptyBreakdown(),
    rcm2b: emptyBreakdown(),
    exportSez3b: emptyBreakdown(),
    exportSez1: emptyBreakdown(),
    itc3bExclReversal: emptyBreakdown(),
    itc2bNonRcm: emptyBreakdown(),
    itc3bConsideringReversal: emptyBreakdown(),
    itcReversed4bDerived: emptyBreakdown(),
    importGoods3b: emptyBreakdown(),
    importGoods2b: emptyBreakdown(),
    rcmItcClaimed3b: emptyBreakdown(),
  };
}

export async function extractTaxLiabilityComparisonFile(
  buffer: Buffer,
  fileName: string,
  mimeType?: string,
): Promise<TaxLiabilityComparisonSummary> {
  const format = detectFileFormat(fileName, mimeType);
  if (format !== 'spreadsheet') {
    throw new Error(
      `Tax Liability & ITC Comparison ("${fileName}") must be an Excel (.xlsx / .xls) or CSV (.csv) file downloaded from the GST Portal.`,
    );
  }

  const isCsv = fileName.toLowerCase().endsWith('.csv');
  const wb = XLSX.read(buffer, isCsv ? { type: 'buffer', raw: true } : { type: 'buffer', cellDates: false });

  let gstin = '';
  let legalName = '';
  let tradeName = '';
  let financialYear = '2025-26';
  let fyRange: FinancialYearRange = DEFAULT_FY_2025_26;

  type TaxCompSection =
    | 'summary_liability'
    | 'summary_net'
    | 'sec1_outward'
    | 'sec2_rcm'
    | 'sec3_export'
    | 'sec4_itc'
    | 'sec5_import'
    | 'sec6_rcm_itc'
    | null;

  const byMonth = new Map<string, TaxLiabilityComparisonMonth>();
  const getOrInitMonth = (mk: string): TaxLiabilityComparisonMonth => {
    let m = byMonth.get(mk);
    if (!m) {
      m = createEmptyTaxCompMonth(mk);
      byMonth.set(mk, m);
    }
    return m;
  };

  for (const sheetName of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[sheetName], {
      header: 1,
      raw: true,
      defval: '',
    });
    if (rows.length === 0) continue;

    // Infer section from sheet name if multi-tab workbook
    const sLow = sheetName.toLowerCase();
    let currentSection: TaxCompSection = sLow.includes('1.') || sLow.includes('other than export')
      ? 'sec1_outward'
      : sLow.includes('2.') || sLow.includes('reverse charge')
        ? sLow.includes('claimed')
          ? 'sec6_rcm_itc'
          : 'sec2_rcm'
        : sLow.includes('3.') || sLow.includes('export')
          ? 'sec3_export'
          : sLow.includes('4.') || sLow.includes('other than import')
            ? 'sec4_itc'
            : sLow.includes('5.') || sLow.includes('import of goods')
              ? 'sec5_import'
              : sLow.includes('6.')
                ? 'sec6_rcm_itc'
                : sLow.includes('summary')
                  ? 'summary_liability'
                  : null;

    let sec4ConsideringCol = 21;

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r] || [];
      const rowText = row.map((v) => String(v ?? '').trim()).filter(Boolean).join(' ');
      if (!rowText) continue;
      const lowerRow = rowText.toLowerCase();

      // Metadata capture
      const gstMatch = rowText.match(/gstin\s*[:\-\s]\s*([0-9A-Z]{15})/i);
      if (gstMatch && !gstin) gstin = gstMatch[1].toUpperCase();
      const legMatch = rowText.match(/legal name\s*[:\-]\s*([^,]+?)(?=\s+report generated|\s+trade name|$)/i);
      if (legMatch && !legalName) legalName = legMatch[1].trim();
      const trdMatch = rowText.match(/trade name\s*[:\-]\s*([^,]+?)(?=\s+financial year|$)/i);
      if (trdMatch && !tradeName) tradeName = trdMatch[1].trim();
      const fyParsed = parseFinancialYear(rowText);
      if (fyParsed) {
        fyRange = fyParsed;
        financialYear = `${fyParsed.startYear}-${String(fyParsed.endYear).slice(-2)}`;
      }

      // Section headers
      if (lowerRow.includes('tax liability summary')) {
        currentSection = 'summary_liability';
        continue;
      }
      if (lowerRow.includes('tax liability and itc summary')) {
        currentSection = 'summary_net';
        continue;
      }
      if (/^1\.\s*tax liability other than/i.test(lowerRow)) {
        currentSection = 'sec1_outward';
        continue;
      }
      if (/^2\.\s*tax liability due to reverse charge/i.test(lowerRow)) {
        currentSection = 'sec2_rcm';
        continue;
      }
      if (/^3\.\s*tax liability due to export/i.test(lowerRow)) {
        currentSection = 'sec3_export';
        continue;
      }
      if (/^4\.\s*input tax credit claimed and due/i.test(lowerRow)) {
        currentSection = 'sec4_itc';
        sec4ConsideringCol = 21;
        continue;
      }
      if (/^5\.\s*input tax credit claimed and due/i.test(lowerRow)) {
        currentSection = 'sec5_import';
        continue;
      }
      if (/^6\.\s*reverse charge liability declared/i.test(lowerRow)) {
        currentSection = 'sec6_rcm_itc';
        continue;
      }

      // Locate "ITC claimed in GSTR-3B considering ITC Reversal" column dynamically inside Section 4 header
      if (currentSection === 'sec4_itc' && lowerRow.includes('considering itc reversal')) {
        row.forEach((cell, idx) => {
          const c = normalizeHeaderCell(cell);
          if (c.includes('itc claimed in gstr-3b considering itc reversal')) {
            sec4ConsideringCol = idx;
          }
        });
        continue;
      }

      if (!currentSection || currentSection === 'summary_net') continue;

      const firstCell = String(row[0] ?? '').trim();
      const firstLow = firstCell.toLowerCase();
      if (!firstCell || firstLow === 'tax period' || firstLow === 'total' || firstLow.startsWith('goods and services tax')) {
        continue;
      }

      const mkRaw = normalizeMonthKey(firstCell, fyRange);
      if (!mkRaw) continue;
      const mk = adjustIndianFyMonthKey(mkRaw, { financialYear, fileName });
      const entry = getOrInitMonth(mk);

      const read4 = (startIdx: number): TaxBreakdown => ({
        taxableValue: 0,
        igst: round2(parseNumeric(row[startIdx])),
        cgst: round2(parseNumeric(row[startIdx + 1])),
        sgst: round2(parseNumeric(row[startIdx + 2])),
      });

      if (currentSection === 'summary_liability') {
        entry.summaryLiability1 = read4(1);
        entry.summaryPaid3b = read4(6);
        if (row.length >= 19) {
          entry.drc03Paid = read4(16);
        }
      } else if (currentSection === 'sec1_outward') {
        entry.outward3b = read4(1);
        entry.outward1 = read4(5);
      } else if (currentSection === 'sec2_rcm') {
        entry.rcm3b = read4(1);
        entry.rcm2b = read4(5);
      } else if (currentSection === 'sec3_export') {
        entry.exportSez3b = { taxableValue: 0, igst: round2(parseNumeric(row[1])), cgst: 0, sgst: 0 };
        entry.exportSez1 = { taxableValue: 0, igst: round2(parseNumeric(row[3])), cgst: 0, sgst: 0 };
      } else if (currentSection === 'sec4_itc') {
        entry.itc3bExclReversal = read4(1);
        entry.itc2bNonRcm = read4(5);
        if (row.length > sec4ConsideringCol + 2) {
          entry.itc3bConsideringReversal = read4(sec4ConsideringCol);
          const diff = subtractBreakdowns(entry.itc3bExclReversal, entry.itc3bConsideringReversal);
          entry.itcReversed4bDerived = {
            taxableValue: 0,
            igst: Math.max(0, diff.igst),
            cgst: Math.max(0, diff.cgst),
            sgst: Math.max(0, diff.sgst),
          };
        } else {
          entry.itc3bConsideringReversal = entry.itc3bExclReversal;
        }
      } else if (currentSection === 'sec5_import') {
        entry.importGoods3b = { taxableValue: 0, igst: round2(parseNumeric(row[1])), cgst: 0, sgst: 0 };
        entry.importGoods2b = { taxableValue: 0, igst: round2(parseNumeric(row[3])), cgst: 0, sgst: 0 };
      } else if (currentSection === 'sec6_rcm_itc') {
        entry.rcmItcClaimed3b = read4(1);
        if (
          entry.rcm3b.igst === 0 &&
          entry.rcm3b.cgst === 0 &&
          entry.rcm3b.sgst === 0
        ) {
          entry.rcm3b = read4(5);
        }
      }
    }
  }

  const months = Array.from(byMonth.values()).sort((a, b) => a.monthKey.localeCompare(b.monthKey));
  if (months.length === 0) {
    throw new Error(
      `Could not find monthly Tax Period rows in "${fileName}". Please upload the GST Portal "Tax liabilities and ITC Comparison" Excel/CSV export.`,
    );
  }

  const totals = createEmptyTaxCompMonth('TOTAL');
  totals.monthLabel = 'TOTAL (FY)';
  totals.fyIndex = 99;
  for (const m of months) {
    totals.summaryLiability1 = addBreakdowns(totals.summaryLiability1, m.summaryLiability1);
    totals.summaryPaid3b = addBreakdowns(totals.summaryPaid3b, m.summaryPaid3b);
    totals.drc03Paid = addBreakdowns(totals.drc03Paid, m.drc03Paid);
    totals.outward3b = addBreakdowns(totals.outward3b, m.outward3b);
    totals.outward1 = addBreakdowns(totals.outward1, m.outward1);
    totals.rcm3b = addBreakdowns(totals.rcm3b, m.rcm3b);
    totals.rcm2b = addBreakdowns(totals.rcm2b, m.rcm2b);
    totals.exportSez3b = addBreakdowns(totals.exportSez3b, m.exportSez3b);
    totals.exportSez1 = addBreakdowns(totals.exportSez1, m.exportSez1);
    totals.itc3bExclReversal = addBreakdowns(totals.itc3bExclReversal, m.itc3bExclReversal);
    totals.itc2bNonRcm = addBreakdowns(totals.itc2bNonRcm, m.itc2bNonRcm);
    totals.itc3bConsideringReversal = addBreakdowns(totals.itc3bConsideringReversal, m.itc3bConsideringReversal);
    totals.itcReversed4bDerived = addBreakdowns(totals.itcReversed4bDerived, m.itcReversed4bDerived);
    totals.importGoods3b = addBreakdowns(totals.importGoods3b, m.importGoods3b);
    totals.importGoods2b = addBreakdowns(totals.importGoods2b, m.importGoods2b);
    totals.rcmItcClaimed3b = addBreakdowns(totals.rcmItcClaimed3b, m.rcmItcClaimed3b);
  }

  return {
    gstin: gstin || undefined,
    legalName: legalName || undefined,
    tradeName: tradeName || undefined,
    financialYear,
    months,
    totals,
  };
}

function sumAnnualField(
  months: MonthlyGstRecord[],
  picker: (m: MonthlyGstRecord) => TaxBreakdown | null,
): { sum: TaxBreakdown; hasData: boolean } {
  let sum = emptyBreakdown();
  let hasData = false;
  for (const m of months) {
    const val = picker(m);
    if (val) {
      hasData = true;
      sum = addBreakdowns(sum, val);
    }
  }
  return { sum, hasData };
}

function buildGstr9RecoLine(
  id: string,
  tableRef: string,
  title: string,
  sourceALabel: string,
  sourceA: TaxBreakdown,
  sourceBLabel: string,
  sourceB: TaxBreakdown,
  compareTaxable: boolean,
  actionIfMatch: string,
  actionIfDiff: string,
): Gstr9RecoLine {
  const taxableDiff = compareTaxable ? round2(sourceA.taxableValue - sourceB.taxableValue) : 0;
  const igstDiff = round2(sourceA.igst - sourceB.igst);
  const cgstDiff = round2(sourceA.cgst - sourceB.cgst);
  const sgstDiff = round2(sourceA.sgst - sourceB.sgst);
  const totalTaxDiff = round2(igstDiff + cgstDiff + sgstDiff);

  const absMax = Math.max(
    Math.abs(taxableDiff),
    Math.abs(igstDiff),
    Math.abs(cgstDiff),
    Math.abs(sgstDiff),
    Math.abs(totalTaxDiff),
  );
  const severity: VarianceSeverity = absMax > 10 ? 'critical' : absMax > 0.5 ? 'minor' : 'match';

  let note = 'Matched within ₹0.50 rounding';
  if (severity === 'minor') {
    note = 'Minor rounding difference (≤ ₹10.00)';
  } else if (severity === 'critical') {
    const parts: string[] = [];
    if (Math.abs(taxableDiff) > 1) parts.push(`Taxable Δ ₹${taxableDiff.toLocaleString('en-IN')}`);
    if (Math.abs(totalTaxDiff) > 1) parts.push(`Tax Δ ₹${totalTaxDiff.toLocaleString('en-IN')}`);
    note = parts.join(' · ') || 'Annual variance detected';
  }

  return {
    id,
    tableRef,
    title,
    sourceALabel,
    sourceA,
    sourceBLabel,
    sourceB,
    taxableDiff,
    igstDiff,
    cgstDiff,
    sgstDiff,
    totalTaxDiff,
    severity,
    note,
    suggestedFilingAction: severity === 'match' ? actionIfMatch : actionIfDiff,
  };
}

export function buildGstr9RecoLines(
  months: MonthlyGstRecord[],
  gstr9System: Gstr9SystemSummary | null,
  table8aRegister: Table8aRegisterSummary | null,
): Gstr9RecoLine[] {
  const lines: Gstr9RecoLine[] = [];

  const annSales3b = sumAnnualField(months, (m) => m.salesGstr3b);
  const annSales1 = sumAnnualField(months, (m) => m.salesGstr1);
  const annSalesTally = sumAnnualField(months, (m) => m.salesTally);
  const annItc3bOther = sumAnnualField(months, (m) => m.inwardGstr3bItc);
  const annItcRev4b1 = sumAnnualField(months, (m) => m.itcReversed4b1 ?? null);
  const annItcRev4b2 = sumAnnualField(months, (m) => m.itcReversed4b2 ?? null);
  const annItcRevTotal: TaxBreakdown = addBreakdowns(annItcRev4b1.sum, annItcRev4b2.sum);
  const annItc3bNet: TaxBreakdown = subtractBreakdowns(annItc3bOther.sum, annItcRevTotal);
  const hasReversals =
    annItcRevTotal.igst !== 0 || annItcRevTotal.cgst !== 0 || annItcRevTotal.sgst !== 0;
  const annItc3bRcm = sumAnnualField(months, (m) => m.rcmClaimed3b);
  const ann3bTotalItc: TaxBreakdown = addBreakdowns(annItc3bOther.sum, annItc3bRcm.sum);
  const ann2bB2b = sumAnnualField(months, (m) => m.inwardGstr2b);
  const ann2bCdnr = sumAnnualField(months, (m) => m.creditNote2b);
  const ann2bNet: TaxBreakdown = {
    taxableValue: round2(ann2bB2b.sum.taxableValue - ann2bCdnr.sum.taxableValue),
    igst: round2(ann2bB2b.sum.igst - ann2bCdnr.sum.igst),
    cgst: round2(ann2bB2b.sum.cgst - ann2bCdnr.sum.cgst),
    sgst: round2(ann2bB2b.sum.sgst - ann2bCdnr.sum.sgst),
  };
  const annTallyPurchGross = sumAnnualField(months, (m) => m.purchaseTally);
  const annTallyPurchDn = sumAnnualField(months, (m) => m.creditNoteTally);
  const annTallyPurch = {
    hasData: annTallyPurchGross.hasData || annTallyPurchDn.hasData,
    sum: subtractBreakdowns(annTallyPurchGross.sum, annTallyPurchDn.sum),
  };
  const annRcmDecl = sumAnnualField(months, (m) => m.rcmDeclared3b);

  if (gstr9System && annSales1.hasData) {
    lines.push(
      buildGstr9RecoLine(
        'gstr9-t4-gstr1',
        'Table 4',
        'Outward Taxable Supplies (GSTR-9 System 4N vs GSTR-1)',
        'GSTR-9 System (Table 4N)',
        gstr9System.table4Outward,
        'Annual GSTR-1 Outward',
        annSales1.sum,
        true,
        'Confirm Table 4N matches GSTR-1.',
        'Check GSTR-1 vs GSTR-9 Table 4A–4L (or Table 10/11 next-FY amendments).',
      ),
    );
  }

  if (gstr9System && annSalesTally.hasData) {
    lines.push(
      buildGstr9RecoLine(
        'gstr9-t4-tally',
        'Table 4',
        'Outward Turnover Audit (GSTR-9 System 4N vs Tally Sales)',
        'GSTR-9 System (Table 4N)',
        gstr9System.table4Outward,
        'Annual Tally Sales',
        annSalesTally.sum,
        true,
        'Books turnover matches GSTR-9 Table 4N.',
        'Reconcile unbilled/credit notes or report differential turnover in Table 4 / Table 10–11 & DRC-03.',
      ),
    );
  } else if (annSales1.hasData && annSalesTally.hasData) {
    lines.push(
      buildGstr9RecoLine(
        'gstr9-t4-1vsTally',
        'Table 4',
        'Outward Turnover Readiness (Annual GSTR-1 vs Tally Sales)',
        'Annual GSTR-1 Outward',
        annSales1.sum,
        'Annual Tally Sales',
        annSalesTally.sum,
        true,
        'GSTR-1 & Tally Sales aligned for Table 4 filing.',
        'Adjust Table 4B/4E or Table 10/11 before filing GSTR-9.',
      ),
    );
  }

  if (gstr9System && annSales3b.hasData) {
    const outPlusRcm3b = addBreakdowns(annSales3b.sum, annRcmDecl.sum);
    lines.push(
      buildGstr9RecoLine(
        'gstr9-t9-3b',
        'Table 9',
        'Tax Payable Check (GSTR-9 Table 9 vs GSTR-3B Liability)',
        'GSTR-9 Table 9 Payable',
        gstr9System.table9TaxPayable,
        'GSTR-3B (3.1a + 3.1d)',
        outPlusRcm3b,
        false,
        'Table 9 liability matches GSTR-3B declared tax.',
        'Review Table 9 tax payable vs GSTR-3B 3.1(a) + 3.1(d) for short/excess payment.',
      ),
    );
  }

  if (gstr9System) {
    const totalPaid = addBreakdowns(gstr9System.table9TaxPaidCash, gstr9System.table9TaxPaidItc);
    const hasPaid =
      totalPaid.igst !== 0 || totalPaid.cgst !== 0 || totalPaid.sgst !== 0 ||
      gstr9System.table9TaxPayable.igst !== 0 || gstr9System.table9TaxPayable.cgst !== 0 || gstr9System.table9TaxPayable.sgst !== 0;
    if (hasPaid) {
      lines.push(
        buildGstr9RecoLine(
          'gstr9-t9-paid',
          'Table 9',
          'Tax Payable vs Paid (Cash + ITC)',
          'Table 9 Tax Payable',
          gstr9System.table9TaxPayable,
          'Table 9 Paid (ITC + Cash)',
          totalPaid,
          false,
          'Zero unpaid tax in Table 9.',
          'Pay differential tax via DRC-03 before submitting GSTR-9.',
        ),
      );
    }
  }

  if (gstr9System && (annItc3bOther.hasData || annItc3bRcm.hasData)) {
    lines.push(
      buildGstr9RecoLine(
        'gstr9-t6a-3b',
        'Table 6A',
        'ITC Availed Check (GSTR-9 Table 6A vs GSTR-3B 4A)',
        'GSTR-9 System (Table 6A)',
        gstr9System.table6aItc3b,
        'Annual GSTR-3B ITC (4A5+4A3)',
        ann3bTotalItc,
        false,
        'Table 6A matches GSTR-3B ITC; split across 6B–6H.',
        'Verify GSTR-3B Table 4(A) figures for any amendment or reversal.',
      ),
    );
  }

  if (gstr9System && hasUsableTable8a(table8aRegister)) {
    lines.push(
      buildGstr9RecoLine(
        'gstr9-t8a-reg',
        'Table 8A',
        'Table 8A Verification (System 8A vs 8A Register Net)',
        'GSTR-9 System (Table 8A)',
        gstr9System.table8aAutoItc,
        '8A Register (Net Eligible)',
        table8aRegister.netAvailable8a,
        false,
        'Table 8A matches downloaded 8A Register.',
        'Inspect 8A Register B2B/CDNR/Ineligible rows for cutoff-date or amendment differences.',
      ),
    );
  }

  // Table 8D Comparison: Table 8A vs ITC Claimed (Table 6A/6B or 3B 4A5)
  const usable8a = hasUsableTable8a(table8aRegister) ? table8aRegister : null;
  const sys8aNonZero =
    gstr9System &&
    (gstr9System.table8aAutoItc.igst !== 0 ||
      gstr9System.table8aAutoItc.cgst !== 0 ||
      gstr9System.table8aAutoItc.sgst !== 0);
  const eightASource = usable8a
    ? { label: '8A Register (Net Eligible)', val: usable8a.netAvailable8a }
    : sys8aNonZero && gstr9System
      ? { label: 'GSTR-9 System (Table 8A)', val: gstr9System.table8aAutoItc }
      : ann2bB2b.hasData
        ? { label: 'Annual GSTR-2B (Net)', val: ann2bNet }
        : null;

  const sixBSource = gstr9System && (gstr9System.table6bInputsItc.igst !== 0 || gstr9System.table6bInputsItc.cgst !== 0 || gstr9System.table6bInputsItc.sgst !== 0)
    ? { label: 'GSTR-9 Table 6O/6B', val: gstr9System.table6bInputsItc }
    : gstr9System && (gstr9System.table6aItc3b.igst !== 0 || gstr9System.table6aItc3b.cgst !== 0 || gstr9System.table6aItc3b.sgst !== 0)
      ? { label: 'GSTR-9 Table 6A (3B)', val: gstr9System.table6aItc3b }
      : annItc3bOther.hasData
        ? {
            label: hasReversals ? 'Annual GSTR-3B Net ITC (4A5 - 4B)' : 'Annual GSTR-3B 4(A)(5)',
            val: hasReversals ? annItc3bNet : annItc3bOther.sum,
          }
        : null;

  if (eightASource && sixBSource) {
    lines.push(
      buildGstr9RecoLine(
        'gstr9-t8d-gap',
        'Table 8D',
        'Table 8D ITC Gap (8A Available vs Claimed ITC)',
        eightASource.label,
        eightASource.val,
        sixBSource.label,
        sixBSource.val,
        false,
        'Table 8D difference is ₹0.00 (8A = ITC Claimed).',
        'If 8A > Claimed: report Table 8C (next-FY claim) or 8E/8F lapsed. If Claimed > 8A: verify ineligible/excess ITC & reverse via DRC-03.',
      ),
    );
  }

  if (hasReversals) {
    lines.push(
      buildGstr9RecoLine(
        'gstr9-t7-4b-rev',
        'Table 7 (4B)',
        'ITC Reversed in GSTR-3B Table 4(B) (Rules 38,42,43 & Sec 17(5))',
        'GSTR-3B 4(B)(1) + 4(B)(2)',
        annItcRevTotal,
        'Table 8A Ineligible (Books/Portal)',
        table8aRegister ? table8aRegister.ineligible : emptyBreakdown(),
        false,
        'GSTR-3B reversals match Table 8A ineligible rows.',
        'Disclose 4(B)(1) [Rules 38/42/43 -> Table 7A-7D; Sec 17(5) -> Table 7E] & 4(B)(2) [Others -> Table 7H] in GSTR-9 Part III Table 7.',
      ),
    );
  }

  if (table8aRegister && annTallyPurch.hasData) {
    lines.push(
      buildGstr9RecoLine(
        'gstr9-t8a-tally',
        'Table 8A / Books',
        '8A Register Net vs Tally Purchase Register',
        '8A Register (Net Eligible)',
        table8aRegister.netAvailable8a,
        'Annual Tally Purchase',
        annTallyPurch.sum,
        true,
        '8A Register matches Tally Purchase Register.',
        'Identify missing supplier invoices in 8A or unregistered/RCM purchases in Tally.',
      ),
    );
  }

  return lines;
}

async function mapWithConcurrency<T, R>(
  items: T[],
  concurrency: number,
  fn: (item: T) => Promise<R>,
): Promise<R[]> {
  const results: R[] = new Array(items.length);
  let nextIdx = 0;
  async function worker() {
    while (nextIdx < items.length) {
      const idx = nextIdx++;
      results[idx] = await fn(items[idx]);
    }
  }
  const workerCount = Math.min(concurrency, items.length);
  await Promise.all(Array.from({ length: workerCount }, () => worker()));
  return results;
}

function normDocToken(s: string): string {
  return s.toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function partyWords(s: string): string[] {
  const stop = new Set(['pvt', 'ltd', 'private', 'limited', 'llp', 'co', 'inc', 'and', 'the', 'works', 'india', 'enterprises', 'traders', 'associates']);
  return s
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, ' ')
    .split(/\s+/)
    .filter((w) => w.length >= 2 && !stop.has(w));
}

function partiesMatch(a: string, b: string): boolean {
  const wa = partyWords(a);
  const wb = partyWords(b);
  if (wa.length === 0 || wb.length === 0) return false;
  if (wa[0] === wb[0]) return true;
  const setB = new Set(wb);
  const overlap = wa.filter((w) => setB.has(w)).length;
  return overlap / Math.min(wa.length, wb.length) >= 0.5;
}

function toSignedBreakdown(row: ExtractedInvoiceRow): TaxBreakdown {
  const sign = row.isCreditNote && row.taxableValue >= 0 && row.igst >= 0 && row.cgst >= 0 && row.sgst >= 0 ? -1 : 1;
  return {
    taxableValue: round2(sign * row.taxableValue),
    igst: round2(sign * row.igst),
    cgst: round2(sign * row.cgst),
    sgst: round2(sign * row.sgst),
  };
}

function breakdownDiffMax(a: TaxBreakdown, b: TaxBreakdown): number {
  return Math.max(
    Math.abs(round2(a.taxableValue - b.taxableValue)),
    Math.abs(round2(a.igst - b.igst)),
    Math.abs(round2(a.cgst - b.cgst)),
    Math.abs(round2(a.sgst - b.sgst)),
  );
}

export function buildTransactionMismatches(
  tallyPurchaseItems: ExtractedInvoiceRow[],
  portal2bItems: ExtractedInvoiceRow[],
  table8aItems: ExtractedInvoiceRow[],
  targetMonthSet: Set<string>,
): TransactionMismatchItem[] {
  const inScope = (row: ExtractedInvoiceRow) => targetMonthSet.size === 0 || targetMonthSet.has(row.monthKey);

  const tallyList = tallyPurchaseItems.filter(inScope);
  const p2bList = portal2bItems.filter(inScope);
  const t8aAll = table8aItems.filter(inScope);

  if (tallyList.length === 0 && p2bList.length === 0 && t8aAll.length === 0) {
    return [];
  }

  const t8aEligible = t8aAll.filter((r) => !r.isIneligible);
  const t8aIneligible = t8aAll.filter((r) => Boolean(r.isIneligible));

  interface PortalPair {
    monthKey: string;
    p2b: ExtractedInvoiceRow | null;
    t8a: ExtractedInvoiceRow | null;
    docNo: string;
    partyName: string;
    gstin: string;
    isCreditNote: boolean;
    taxableValue: number;
    igst: number;
    cgst: number;
    sgst: number;
  }

  const used8a = new Set<number>();
  const portalPairs: PortalPair[] = [];

  // Pair GSTR-2B rows with eligible Table 8A rows
  for (const p of p2bList) {
    const pSigned = toSignedBreakdown(p);
    const pDoc = normDocToken(p.docNo);
    let matchIdx = -1;

    if (pDoc) {
      matchIdx = t8aEligible.findIndex(
        (e, idx) =>
          !used8a.has(idx) &&
          normDocToken(e.docNo) === pDoc &&
          e.isCreditNote === p.isCreditNote &&
          (!p.gstin || !e.gstin || p.gstin === e.gstin),
      );
    }
    if (matchIdx === -1) {
      matchIdx = t8aEligible.findIndex(
        (e, idx) =>
          !used8a.has(idx) &&
          e.monthKey === p.monthKey &&
          e.isCreditNote === p.isCreditNote &&
          ((p.gstin && e.gstin && p.gstin === e.gstin) || partiesMatch(p.partyName, e.partyName)) &&
          breakdownDiffMax(pSigned, toSignedBreakdown(e)) <= 5,
      );
    }

    let matched8a: ExtractedInvoiceRow | null = null;
    if (matchIdx >= 0) {
      used8a.add(matchIdx);
      matched8a = t8aEligible[matchIdx];
    }

    portalPairs.push({
      monthKey: p.monthKey,
      p2b: p,
      t8a: matched8a,
      docNo: p.docNo || matched8a?.docNo || '',
      partyName: p.partyName || matched8a?.partyName || '',
      gstin: p.gstin || matched8a?.gstin || '',
      isCreditNote: p.isCreditNote,
      taxableValue: pSigned.taxableValue,
      igst: pSigned.igst,
      cgst: pSigned.cgst,
      sgst: pSigned.sgst,
    });
  }

  // Remaining eligible Table 8A rows not in GSTR-2B
  t8aEligible.forEach((e, idx) => {
    if (used8a.has(idx)) return;
    const eSigned = toSignedBreakdown(e);
    portalPairs.push({
      monthKey: e.monthKey,
      p2b: null,
      t8a: e,
      docNo: e.docNo,
      partyName: e.partyName,
      gstin: e.gstin,
      isCreditNote: e.isCreditNote,
      taxableValue: eSigned.taxableValue,
      igst: eSigned.igst,
      cgst: eSigned.cgst,
      sgst: eSigned.sgst,
    });
  });

  const usedPortal = new Set<number>();
  const results: TransactionMismatchItem[] = [];
  let seq = 1;

  const makeRow = (
    status: TransactionMismatchItem['status'],
    monthKey: string,
    partyName: string,
    gstin: string,
    tallyDocNo: string,
    portal2bDocNo: string,
    table8aDocNo: string,
    tallyVal: TaxBreakdown | null,
    p2bVal: TaxBreakdown | null,
    t8aVal: TaxBreakdown | null,
    note: string,
  ): TransactionMismatchItem => {
    const comparePortal = p2bVal ?? t8aVal;
    const taxableDiff = round2((tallyVal?.taxableValue ?? 0) - (comparePortal?.taxableValue ?? 0));
    const igstDiff = round2((tallyVal?.igst ?? 0) - (comparePortal?.igst ?? 0));
    const cgstDiff = round2((tallyVal?.cgst ?? 0) - (comparePortal?.cgst ?? 0));
    const sgstDiff = round2((tallyVal?.sgst ?? 0) - (comparePortal?.sgst ?? 0));
    const totalTaxDiff = round2(igstDiff + cgstDiff + sgstDiff);
    return {
      id: `tx-${seq++}`,
      domain: 'purchase_itc',
      monthKey,
      monthLabel: getMonthMeta(monthKey).monthLabel,
      status,
      partyName: partyName || '—',
      gstin: gstin || '—',
      tallyDocNo: tallyDocNo || '—',
      portal2bDocNo: portal2bDocNo || '—',
      table8aDocNo: table8aDocNo || '—',
      tally: tallyVal,
      portal2b: p2bVal,
      table8a: t8aVal,
      taxableDiff,
      igstDiff,
      cgstDiff,
      sgstDiff,
      totalTaxDiff,
      note,
    };
  };

  for (const t of tallyList) {
    const tSigned: TaxBreakdown = toSignedBreakdown(t);
    const tDoc = normDocToken(t.docNo);

    // Pass 1: exact normalized invoice/voucher number
    let pIdx = -1;
    if (tDoc) {
      pIdx = portalPairs.findIndex(
        (p, idx) =>
          !usedPortal.has(idx) &&
          normDocToken(p.docNo) === tDoc &&
          p.isCreditNote === t.isCreditNote &&
          (!t.gstin || !p.gstin || t.gstin === p.gstin),
      );
    }

    // Pass 2: same month + (GSTIN or party similarity) + close taxable & tax (within ₹5)
    if (pIdx === -1) {
      pIdx = portalPairs.findIndex(
        (p, idx) =>
          !usedPortal.has(idx) &&
          p.monthKey === t.monthKey &&
          p.isCreditNote === t.isCreditNote &&
          ((t.gstin && p.gstin && t.gstin === p.gstin) || partiesMatch(t.partyName, p.partyName)) &&
          breakdownDiffMax(tSigned, {
            taxableValue: p.taxableValue,
            igst: p.igst,
            cgst: p.cgst,
            sgst: p.sgst,
          }) <= 5,
      );
    }

    // Pass 3: same month + (GSTIN or party similarity) even if amounts differ -> value mismatch
    if (pIdx === -1) {
      pIdx = portalPairs.findIndex(
        (p, idx) =>
          !usedPortal.has(idx) &&
          p.monthKey === t.monthKey &&
          p.isCreditNote === t.isCreditNote &&
          ((t.gstin && p.gstin && t.gstin === p.gstin) || partiesMatch(t.partyName, p.partyName)),
      );
    }

    if (pIdx >= 0) {
      usedPortal.add(pIdx);
      const p = portalPairs[pIdx];
      const p2bVal = p.p2b ? toSignedBreakdown(p.p2b) : null;
      const t8aVal = p.t8a ? toSignedBreakdown(p.t8a) : null;
      const compareVal = p2bVal ?? t8aVal!;
      const maxDiff = breakdownDiffMax(tSigned, compareVal);
      const isMatch = maxDiff <= 1;
      const p2bDocLabel = p.p2b ? `${p.p2b.docNo || 'Invoice'}${p.p2b.isCreditNote ? ' (CDNR)' : ''}` : '';
      const t8aDocLabel = p.t8a ? `${p.t8a.docNo || 'Invoice'}${p.t8a.isCreditNote ? ' (CDNR)' : ''}` : '';

      let note = 'Matched across Tally & Portal';
      if (!isMatch) {
        const taxDelta = round2(
          tSigned.igst + tSigned.cgst + tSigned.sgst - (compareVal.igst + compareVal.cgst + compareVal.sgst),
        );
        const taxbDelta = round2(tSigned.taxableValue - compareVal.taxableValue);
        const parts: string[] = [];
        if (Math.abs(taxbDelta) > 1) parts.push(`Taxable Δ ₹${taxbDelta.toLocaleString('en-IN')}`);
        if (Math.abs(taxDelta) > 1) parts.push(`Tax Δ ₹${taxDelta.toLocaleString('en-IN')}`);
        note = parts.join(' · ') || 'Amount mismatch between Tally and Portal';
      }

      results.push(
        makeRow(
          isMatch ? 'matched' : 'value_mismatch',
          t.monthKey,
          t.partyName || p.partyName,
          t.gstin || p.gstin,
          t.docNo,
          p2bDocLabel,
          t8aDocLabel,
          tSigned,
          p2bVal,
          t8aVal,
          note,
        ),
      );
    } else {
      results.push(
        makeRow(
          'only_in_tally',
          t.monthKey,
          t.partyName,
          t.gstin,
          t.docNo,
          '',
          '',
          tSigned,
          null,
          null,
          'Present in Tally Purchase; missing in GSTR-2B / Table 8A',
        ),
      );
    }
  }

  // Remaining unmatched portal entries (only in GSTR-2B or Table 8A)
  portalPairs.forEach((p, idx) => {
    if (usedPortal.has(idx)) return;
    const p2bVal = p.p2b ? toSignedBreakdown(p.p2b) : null;
    const t8aVal = p.t8a ? toSignedBreakdown(p.t8a) : null;
    const p2bDocLabel = p.p2b ? `${p.p2b.docNo || 'Invoice'}${p.p2b.isCreditNote ? ' (CDNR)' : ''}` : '';
    const t8aDocLabel = p.t8a ? `${p.t8a.docNo || 'Invoice'}${p.t8a.isCreditNote ? ' (CDNR)' : ''}` : '';

    const status: TransactionMismatchItem['status'] = p2bVal ? 'only_in_portal_2b' : 'only_in_table_8a';
    const note = p2bVal
      ? p.isCreditNote
        ? 'Credit Note (CDNR) in Portal; missing in Tally Purchase'
        : 'Present in GSTR-2B / Portal; missing in Tally Purchase'
      : 'Present in Table 8A Register only; missing in Tally & GSTR-2B';

    results.push(
      makeRow(status, p.monthKey, p.partyName, p.gstin, '', p2bDocLabel, t8aDocLabel, null, p2bVal, t8aVal, note),
    );
  });

  // Ineligible Table 8A rows
  for (const r of t8aIneligible) {
    const val: TaxBreakdown = {
      taxableValue: round2(r.taxableValue),
      igst: round2(r.igst),
      cgst: round2(r.cgst),
      sgst: round2(r.sgst),
    };
    const item = makeRow(
      'ineligible_8a',
      r.monthKey,
      r.partyName,
      r.gstin,
      '',
      '',
      `${r.docNo || 'Invoice'} (Ineligible)`,
      null,
      null,
      val,
      'Marked Ineligible / Blocked in Table 8A Register (excluded from eligible ITC)',
    );
    item.taxableDiff = 0;
    item.igstDiff = 0;
    item.cgstDiff = 0;
    item.sgstDiff = 0;
    item.totalTaxDiff = 0;
    results.push(item);
  }

  const order: Record<TransactionMismatchItem['status'], number> = {
    value_mismatch: 0,
    only_in_tally: 1,
    only_in_portal_2b: 2,
    only_in_table_8a: 3,
    ineligible_8a: 4,
    matched: 5,
  };

  return results.sort((a, b) => {
    const od = order[a.status] - order[b.status];
    if (od !== 0) return od;
    return a.monthKey.localeCompare(b.monthKey);
  });
}

export function buildVendorRecoSummary(items: TransactionMismatchItem[]): VendorRecoSummaryItem[] {
  if (items.length === 0) return [];
  const taxSum = (b: TaxBreakdown | null | undefined) => (b ? round2(b.igst + b.cgst + b.sgst) : 0);

  interface Bucket {
    partyName: string;
    gstin: string;
    txCount: number;
    matchedCount: number;
    mismatchCount: number;
    tallyTaxable: number;
    tallyTax: number;
    portal2bTaxable: number;
    portal2bTax: number;
    table8aEligibleTaxable: number;
    table8aEligibleTax: number;
    table8aIneligibleTax: number;
  }

  const map = new Map<string, Bucket>();
  for (const item of items) {
    const cleanGstin = item.gstin && item.gstin !== '—' ? item.gstin.toUpperCase() : '';
    const cleanParty = item.partyName && item.partyName !== '—' ? item.partyName : 'Unidentified Supplier';
    const key = cleanGstin || `NAME:${cleanParty.toLowerCase().replace(/[^a-z0-9]/g, '')}`;

    let b = map.get(key);
    if (!b) {
      b = {
        partyName: cleanParty,
        gstin: cleanGstin || 'Unregistered / Missing',
        txCount: 0,
        matchedCount: 0,
        mismatchCount: 0,
        tallyTaxable: 0,
        tallyTax: 0,
        portal2bTaxable: 0,
        portal2bTax: 0,
        table8aEligibleTaxable: 0,
        table8aEligibleTax: 0,
        table8aIneligibleTax: 0,
      };
      map.set(key, b);
    }

    if (b.partyName === 'Unidentified Supplier' && cleanParty !== 'Unidentified Supplier') {
      b.partyName = cleanParty;
    }

    b.txCount++;
    if (item.status === 'matched') b.matchedCount++;
    else b.mismatchCount++;

    if (item.tally) {
      b.tallyTaxable = round2(b.tallyTaxable + item.tally.taxableValue);
      b.tallyTax = round2(b.tallyTax + taxSum(item.tally));
    }
    if (item.portal2b) {
      b.portal2bTaxable = round2(b.portal2bTaxable + item.portal2b.taxableValue);
      b.portal2bTax = round2(b.portal2bTax + taxSum(item.portal2b));
    }
    if (item.table8a) {
      if (item.status === 'ineligible_8a') {
        b.table8aIneligibleTax = round2(b.table8aIneligibleTax + taxSum(item.table8a));
      } else {
        b.table8aEligibleTaxable = round2(b.table8aEligibleTaxable + item.table8a.taxableValue);
        b.table8aEligibleTax = round2(b.table8aEligibleTax + taxSum(item.table8a));
      }
    }
  }

  const rows: VendorRecoSummaryItem[] = [];
  let idx = 1;
  for (const b of map.values()) {
    const portalRefTaxable = b.portal2bTaxable !== 0 || b.portal2bTax !== 0 ? b.portal2bTaxable : b.table8aEligibleTaxable;
    const portalRefTax = b.portal2bTaxable !== 0 || b.portal2bTax !== 0 ? b.portal2bTax : b.table8aEligibleTax;
    const taxableDiff = round2(b.tallyTaxable - portalRefTaxable);
    const taxDiff = round2(b.tallyTax - portalRefTax);

    let status: VendorRecoSummaryItem['status'] = 'matched';
    let actionNote = 'Supplier reconciled — ready for Table 8A/6B';

    if (b.tallyTaxable === 0 && b.tallyTax === 0 && portalRefTaxable === 0 && b.table8aIneligibleTax > 0) {
      status = 'ineligible_only';
      actionNote = 'Ineligible / Sec 17(5) blocked in Table 8A; exclude from GSTR-9 Table 6B';
    } else if (b.mismatchCount === 0 && Math.abs(taxableDiff) <= 1 && Math.abs(taxDiff) <= 1) {
      status = 'matched';
    } else if (taxDiff > 1 || (Math.abs(taxDiff) <= 1 && taxableDiff > 1)) {
      status = 'excess_in_books';
      actionNote =
        b.gstin === 'Unregistered / Missing'
          ? 'Unregistered / RCM or missing GSTIN — verify Table 4G / 6C–6D'
          : 'Tally > Portal — follow up with supplier to file GSTR-1 or defer ITC';
    } else if (taxDiff < -1 || (Math.abs(taxDiff) <= 1 && taxableDiff < -1)) {
      status = 'missing_in_books';
      actionNote = 'Portal > Tally — verify missing supplier invoice or unbooked Credit Note (CDNR)';
    } else {
      status = 'mismatch';
      actionNote = 'Invoice-level discrepancy — review Transaction Mismatch Report';
    }

    rows.push({
      id: `vendor-${idx++}`,
      partyName: b.partyName,
      gstin: b.gstin,
      txCount: b.txCount,
      matchedCount: b.matchedCount,
      mismatchCount: b.mismatchCount,
      tallyTaxable: b.tallyTaxable,
      tallyTax: b.tallyTax,
      portal2bTaxable: b.portal2bTaxable,
      portal2bTax: b.portal2bTax,
      table8aEligibleTaxable: b.table8aEligibleTaxable,
      table8aEligibleTax: b.table8aEligibleTax,
      table8aIneligibleTax: b.table8aIneligibleTax,
      taxableDiff,
      taxDiff,
      status,
      actionNote,
    });
  }

  const order: Record<VendorRecoSummaryItem['status'], number> = {
    excess_in_books: 0,
    missing_in_books: 1,
    mismatch: 2,
    ineligible_only: 3,
    matched: 4,
  };

  return rows.sort((a, b) => {
    const o = order[a.status] - order[b.status];
    if (o !== 0) return o;
    return Math.abs(b.taxDiff) - Math.abs(a.taxDiff);
  });
}

export function aggregateHsnSummary(items: HsnSummaryItem[]): HsnSummaryItem[] {
  const map = new Map<string, HsnSummaryItem>();
  for (const item of items) {
    const code = item.hsnCode.trim();
    if (!code) continue;
    const uqc = (item.uqc || 'NOS').trim().toUpperCase();
    const key = `${code}|${item.taxRate}|${uqc}`;
    const existing = map.get(key);
    if (!existing) {
      map.set(key, {
        ...item,
        hsnCode: code,
        uqc,
        totalTax: round2(item.igst + item.cgst + item.sgst),
      });
    } else {
      existing.totalQuantity = round2(existing.totalQuantity + item.totalQuantity);
      existing.taxableValue = round2(existing.taxableValue + item.taxableValue);
      existing.igst = round2(existing.igst + item.igst);
      existing.cgst = round2(existing.cgst + item.cgst);
      existing.sgst = round2(existing.sgst + item.sgst);
      existing.totalTax = round2(existing.igst + existing.cgst + existing.sgst);
      if (!existing.description && item.description) existing.description = item.description;
    }
  }
  return Array.from(map.values()).sort((a, b) => a.hsnCode.localeCompare(b.hsnCode) || a.taxRate - b.taxRate);
}

export function buildGstr9Table9Rows(
  months: MonthlyGstRecord[],
  gstr9System: Gstr9SystemSummary | null,
): Gstr9Table9Row[] {
  const annSales3b = sumAnnualField(months, (m) => m.salesGstr3b);
  const annRcmDecl = sumAnnualField(months, (m) => m.rcmDeclared3b);
  const fallbackPayable = addBreakdowns(annSales3b.sum, annRcmDecl.sum);

  let paySum = emptyTaxPaymentSummary();
  let has3bPay = false;
  for (const m of months) {
    if (m.taxPayment3b) {
      paySum = mergeTaxPaymentSummary(paySum, m.taxPayment3b);
      has3bPay = true;
    }
  }

  const makeRow = (
    description: string,
    line: Gstr3bPaymentLine | null,
    sysPay: number,
    sysCash: number,
    sysItc: number,
    fallbackPay: number,
  ): Gstr9Table9Row => {
    const taxPayable = line && line.payable > 0 ? line.payable : sysPay > 0 ? sysPay : fallbackPay;
    const paidCash = line && (line.paidCash > 0 || line.totalPaid > 0) ? line.paidCash : sysCash > 0 ? sysCash : 0;
    const itcIgst = line ? line.itcIgst : 0;
    const itcCgst = line ? line.itcCgst : 0;
    const itcSgst = line ? line.itcSgst : 0;
    const hasItcHead = itcIgst + itcCgst + itcSgst > 0;
    const totalItc = hasItcHead ? round2(itcIgst + itcCgst + itcSgst) : sysItc;
    const totalPaid =
      paidCash + totalItc > 0
        ? round2(paidCash + totalItc)
        : line && line.totalPaid > 0
          ? line.totalPaid
          : taxPayable;
    return {
      description,
      taxPayable: round2(taxPayable),
      paidCash: round2(paidCash),
      itcIgst: round2(itcIgst),
      itcCgst: round2(itcCgst),
      itcSgst: round2(itcSgst),
      itcCess: 0,
      totalPaid: round2(totalPaid),
      difference: round2(taxPayable - totalPaid),
    };
  };

  const rows: Gstr9Table9Row[] = [
    makeRow(
      'Integrated Tax',
      has3bPay ? paySum.igst : null,
      gstr9System?.table9TaxPayable.igst ?? 0,
      gstr9System?.table9TaxPaidCash.igst ?? 0,
      gstr9System?.table9TaxPaidItc.igst ?? 0,
      fallbackPayable.igst,
    ),
    makeRow(
      'Central Tax',
      has3bPay ? paySum.cgst : null,
      gstr9System?.table9TaxPayable.cgst ?? 0,
      gstr9System?.table9TaxPaidCash.cgst ?? 0,
      gstr9System?.table9TaxPaidItc.cgst ?? 0,
      fallbackPayable.cgst,
    ),
    makeRow(
      'State/UT Tax',
      has3bPay ? paySum.sgst : null,
      gstr9System?.table9TaxPayable.sgst ?? 0,
      gstr9System?.table9TaxPaidCash.sgst ?? 0,
      gstr9System?.table9TaxPaidItc.sgst ?? 0,
      fallbackPayable.sgst,
    ),
    makeRow('Cess', has3bPay ? paySum.cess : null, 0, 0, 0, 0),
    {
      description: 'Interest',
      taxPayable: round2(paySum.interestPaidCash),
      paidCash: round2(paySum.interestPaidCash),
      itcIgst: 0,
      itcCgst: 0,
      itcSgst: 0,
      itcCess: 0,
      totalPaid: round2(paySum.interestPaidCash),
      difference: 0,
    },
    {
      description: 'Late Fees',
      taxPayable: round2(paySum.lateFeePaidCash),
      paidCash: round2(paySum.lateFeePaidCash),
      itcIgst: 0,
      itcCgst: 0,
      itcSgst: 0,
      itcCess: 0,
      totalPaid: round2(paySum.lateFeePaidCash),
      difference: 0,
    },
    {
      description: 'Penalty',
      taxPayable: 0,
      paidCash: 0,
      itcIgst: 0,
      itcCgst: 0,
      itcSgst: 0,
      itcCess: 0,
      totalPaid: 0,
      difference: 0,
    },
    {
      description: 'Others',
      taxPayable: 0,
      paidCash: 0,
      itcIgst: 0,
      itcCgst: 0,
      itcSgst: 0,
      itcCess: 0,
      totalPaid: 0,
      difference: 0,
    },
  ];
  return rows;
}

export function buildGstr9WorkingRows(
  months: MonthlyGstRecord[],
  gstr9System: Gstr9SystemSummary | null,
  table8aRegister: Table8aRegisterSummary | null,
  hsnOutward: HsnSummaryItem[] = [],
  table9Rows: Gstr9Table9Row[] = [],
  taxLiabilitySummary: TaxLiabilityComparisonSummary | null = null,
): Gstr9WorkingRow[] {
  const taxTotal = (b: TaxBreakdown) => round2(b.igst + b.cgst + b.sgst);
  const annSales3b = sumAnnualField(months, (m) => m.salesGstr3b);
  const annSales1 = sumAnnualField(months, (m) => m.salesGstr1);
  const annSalesTally = sumAnnualField(months, (m) => m.salesTally);
  const annTallySalesCn = sumAnnualField(months, (m) => m.salesCreditNoteTally ?? null);
  const annRcmDecl = sumAnnualField(months, (m) => m.rcmDeclared3b);
  const annRcmClaim = sumAnnualField(months, (m) => m.rcmClaimed3b);
  const ann3bOtherItc = sumAnnualField(months, (m) => m.inwardGstr3bItc);
  const ann3bRev4b1 = sumAnnualField(months, (m) => m.itcReversed4b1 ?? null);
  const ann3bRev4b2 = sumAnnualField(months, (m) => m.itcReversed4b2 ?? null);
  const ann3bReclaimed4d1 = sumAnnualField(months, (m) => m.itcReclaimed4d1 ?? null);
  const total3bReversed = addBreakdowns(ann3bRev4b1.sum, ann3bRev4b2.sum);
  const has3bReversals = taxTotal(total3bReversed) !== 0;
  const ann2bB2b = sumAnnualField(months, (m) => m.inwardGstr2b);
  const ann2bCdnr = sumAnnualField(months, (m) => m.creditNote2b);

  const ann2bNet: TaxBreakdown = {
    taxableValue: round2(ann2bB2b.sum.taxableValue - ann2bCdnr.sum.taxableValue),
    igst: round2(ann2bB2b.sum.igst - ann2bCdnr.sum.igst),
    cgst: round2(ann2bB2b.sum.cgst - ann2bCdnr.sum.cgst),
    sgst: round2(ann2bB2b.sum.sgst - ann2bCdnr.sum.sgst),
  };

  // Aggregate GSTR-1 portal breakup (4A B2C, 4B B2B, 4C Exp, 4I CN, etc.) when present
  let g1Breakup = emptyGstr1Breakup();
  let hasG1Breakup = false;
  for (const m of months) {
    if (m.gstr1Breakup) {
      g1Breakup = mergeGstr1Breakup(g1Breakup, m.gstr1Breakup);
      hasG1Breakup = true;
    }
  }

  const outwardSuggested = annSales1.hasData
    ? annSales1.sum
    : annSalesTally.hasData
      ? annSalesTally.sum
      : annSales3b.sum;

  // Table 4 detailed rows (auto-filled from GSTR-1 section breakup or reconciled outward + Tally CN + 3B RCM)
  const cn4iVal =
    taxTotal(g1Breakup.creditNotes) > 0 || g1Breakup.creditNotes.taxableValue > 0
      ? g1Breakup.creditNotes
      : annTallySalesCn.sum;
  const dn4jVal = g1Breakup.debitNotes;
  const amd4kVal = g1Breakup.amendmentsPlus;
  const amd4lVal = g1Breakup.amendmentsMinus;

  const hasSectionSplits =
    hasG1Breakup &&
    (g1Breakup.b2c.taxableValue > 0 ||
      g1Breakup.b2b.taxableValue > 0 ||
      g1Breakup.exports.taxableValue > 0);

  const row4aVal = hasSectionSplits ? g1Breakup.b2c : emptyBreakdown();
  const row4bVal = hasSectionSplits
    ? g1Breakup.b2b
    : subtractBreakdowns(addBreakdowns(outwardSuggested, cn4iVal), dn4jVal);
  const row4cVal =
    taxTotal(g1Breakup.exports) > 0 || g1Breakup.exports.taxableValue > 0
      ? g1Breakup.exports
      : taxLiabilitySummary
        ? taxLiabilitySummary.totals.exportSez1
        : emptyBreakdown();
  const row4dVal = g1Breakup.sez;
  const row4eVal = g1Breakup.deemedExports;
  const row4fVal = g1Breakup.advances;
  const row4gVal = annRcmDecl.sum;
  const row4g1Val = emptyBreakdown();
  const row4hSub = [row4aVal, row4bVal, row4cVal, row4dVal, row4eVal, row4fVal, row4gVal, row4g1Val].reduce(
    addBreakdowns,
    emptyBreakdown(),
  );
  const row4mSub: TaxBreakdown = {
    taxableValue: round2(dn4jVal.taxableValue + amd4kVal.taxableValue - cn4iVal.taxableValue - amd4lVal.taxableValue),
    igst: round2(dn4jVal.igst + amd4kVal.igst - cn4iVal.igst - amd4lVal.igst),
    cgst: round2(dn4jVal.cgst + amd4kVal.cgst - cn4iVal.cgst - amd4lVal.cgst),
    sgst: round2(dn4jVal.sgst + amd4kVal.sgst - cn4iVal.sgst - amd4lVal.sgst),
  };
  const outwardWithRcm = addBreakdowns(row4hSub, row4mSub);

  // Table 5 (Exempt / Nil + Total Turnover = 4N + 5M - 4G)
  const row5mVal =
    g1Breakup.exemptNil.taxableValue > 0
      ? g1Breakup.exemptNil
      : gstr9System
        ? gstr9System.table5Exempt
        : emptyBreakdown();
  const row5nTurnover: TaxBreakdown = {
    taxableValue: round2(outwardWithRcm.taxableValue + row5mVal.taxableValue - row4gVal.taxableValue),
    igst: 0,
    cgst: 0,
    sgst: 0,
  };

  // Table 6 (ITC Availed)
  const impg3b = taxLiabilitySummary ? taxLiabilitySummary.totals.importGoods3b : emptyBreakdown();
  const total3bItc = addBreakdowns(
    addBreakdowns(addBreakdowns(ann3bOtherItc.sum, annRcmClaim.sum), ann3bReclaimed4d1.sum),
    impg3b,
  );
  const table6aVal =
    gstr9System && taxTotal(gstr9System.table6aItc3b) > 0 ? gstr9System.table6aItc3b : total3bItc;
  const table6a1Val = emptyBreakdown();
  const table6a2Val = subtractBreakdowns(table6aVal, table6a1Val);
  const table6bVal = ann3bOtherItc.sum;
  const table6cVal = emptyBreakdown();
  const table6dVal = annRcmClaim.sum;
  const table6eVal = impg3b;
  const table6fVal = emptyBreakdown();
  const table6gVal = emptyBreakdown();
  const table6hVal = ann3bReclaimed4d1.sum;
  const table6iVal = [table6bVal, table6cVal, table6dVal, table6eVal, table6fVal, table6gVal, table6hVal].reduce(
    addBreakdowns,
    emptyBreakdown(),
  );
  const table6jDiff = subtractBreakdowns(table6iVal, table6a2Val);
  const table6nVal = emptyBreakdown();
  const table6oVal = addBreakdowns(table6iVal, table6nVal);

  // Table 7 (ITC Reversed: 7H1 Other 4(B)(1) + 7H 4(B)(2) + 7E 8A Ineligible if 4B absent)
  const usable8aReg = hasUsableTable8a(table8aRegister) ? table8aRegister : null;
  const rev7h1Val = ann3bRev4b1.sum;
  const rev7hVal = ann3bRev4b2.sum;
  const rev7eVal = !has3bReversals && usable8aReg ? usable8aReg.ineligible : emptyBreakdown();
  const rev7iVal = addBreakdowns(addBreakdowns(rev7h1Val, rev7hVal), rev7eVal);
  const net7jVal = subtractBreakdowns(table6oVal, rev7iVal);

  // Table 8 (Other ITC: 8A, 8B, 8C, 8D, 8E, 8F, 8K)
  const table8aVal = usable8aReg
    ? usable8aReg.netAvailable8a
    : gstr9System && taxTotal(gstr9System.table8aAutoItc) > 0
      ? gstr9System.table8aAutoItc
      : ann2bNet;
  const table8bVal = addBreakdowns(table6bVal, table6hVal);
  const raw8aMinus8b = subtractBreakdowns(table8aVal, table8bVal);
  const table8cVal = usable8aReg?.nextFySpillover8c ?? emptyBreakdown();
  const table8dDiff: TaxBreakdown = {
    taxableValue: 0,
    igst: round2(table8aVal.igst - (table8bVal.igst + table8cVal.igst)),
    cgst: round2(table8aVal.cgst - (table8bVal.cgst + table8cVal.cgst)),
    sgst: round2(table8aVal.sgst - (table8bVal.sgst + table8cVal.sgst)),
  };
  const table8eVal: TaxBreakdown = {
    taxableValue: 0,
    igst: table8dDiff.igst > 0 ? table8dDiff.igst : 0,
    cgst: table8dDiff.cgst > 0 ? table8dDiff.cgst : 0,
    sgst: table8dDiff.sgst > 0 ? table8dDiff.sgst : 0,
  };
  const table8fVal = usable8aReg ? usable8aReg.ineligible : emptyBreakdown();
  const table8kVal = addBreakdowns(table8eVal, table8fVal);

  // Table 9 summary for comparison row
  const t9TaxRows = table9Rows.filter((r) =>
    ['Integrated Tax', 'Central Tax', 'State/UT Tax'].includes(r.description),
  );
  const t9PayableVal: TaxBreakdown =
    t9TaxRows.length === 3
      ? {
          taxableValue: 0,
          igst: t9TaxRows[0].taxPayable,
          cgst: t9TaxRows[1].taxPayable,
          sgst: t9TaxRows[2].taxPayable,
        }
      : addBreakdowns(annSales3b.sum, annRcmDecl.sum);
  const t9PaidVal: TaxBreakdown =
    t9TaxRows.length === 3
      ? {
          taxableValue: 0,
          igst: t9TaxRows[0].totalPaid,
          cgst: t9TaxRows[1].totalPaid,
          sgst: t9TaxRows[2].totalPaid,
        }
      : gstr9System
        ? addBreakdowns(gstr9System.table9TaxPaidCash, gstr9System.table9TaxPaidItc)
        : t9PayableVal;

  // Tables 10 & 11 (Next-FY Adjustments derived from Reconciled Outward minus 3B 3.1(a))
  const outDiff = subtractBreakdowns(
    annSalesTally.hasData ? annSalesTally.sum : outwardSuggested,
    annSales3b.sum,
  );
  const t10Val: TaxBreakdown = {
    taxableValue: outDiff.taxableValue > 1 ? outDiff.taxableValue : 0,
    igst: outDiff.igst > 1 ? outDiff.igst : 0,
    cgst: outDiff.cgst > 1 ? outDiff.cgst : 0,
    sgst: outDiff.sgst > 1 ? outDiff.sgst : 0,
  };
  const t11Val: TaxBreakdown = {
    taxableValue: outDiff.taxableValue < -1 ? Math.abs(outDiff.taxableValue) : 0,
    igst: outDiff.igst < -1 ? Math.abs(outDiff.igst) : 0,
    cgst: outDiff.cgst < -1 ? Math.abs(outDiff.cgst) : 0,
    sgst: outDiff.sgst < -1 ? Math.abs(outDiff.sgst) : 0,
  };
  const totalTurnover10_11: TaxBreakdown = {
    taxableValue: round2(row5nTurnover.taxableValue + t10Val.taxableValue - t11Val.taxableValue),
    igst: round2(outwardWithRcm.igst - row4gVal.igst + t10Val.igst - t11Val.igst),
    cgst: round2(outwardWithRcm.cgst - row4gVal.cgst + t10Val.cgst - t11Val.cgst),
    sgst: round2(outwardWithRcm.sgst - row4gVal.sgst + t10Val.sgst - t11Val.sgst),
  };

  // Table 17 HSN Outward Total
  const hsnOutSum = hsnOutward.reduce(
    (acc, h) =>
      addBreakdowns(acc, { taxableValue: h.taxableValue, igst: h.igst, cgst: h.cgst, sgst: h.sgst }),
    emptyBreakdown(),
  );

  // Table 19 Late Fee
  const totalLateFee = round2(
    months.reduce((a, m) => a + (m.taxPayment3b?.lateFeePaidCash ?? 0), 0),
  );

  const sys4 = gstr9System ? taxTotal(gstr9System.table4Outward) : 0;
  const sys5 = gstr9System ? round2(gstr9System.table5Exempt.taxableValue) : 0;
  const sys6a = gstr9System ? taxTotal(gstr9System.table6aItc3b) : 0;
  const sys6o = gstr9System ? taxTotal(gstr9System.table6bInputsItc) : 0;
  const sys8a = gstr9System ? taxTotal(gstr9System.table8aAutoItc) : 0;
  const sys9Pay = gstr9System ? taxTotal(gstr9System.table9TaxPayable) : 0;
  const sys9Paid = gstr9System
    ? round2(taxTotal(gstr9System.table9TaxPaidCash) + taxTotal(gstr9System.table9TaxPaidItc))
    : 0;

  const makeWorking = (
    tableNo: string,
    part: string,
    description: string,
    sourceRef: string,
    val: TaxBreakdown,
    systemValueTax: number,
    filingGuidance: string,
  ): Gstr9WorkingRow => {
    const tTax = taxTotal(val);
    return {
      tableNo,
      part,
      description,
      sourceRef,
      taxableValue: round2(val.taxableValue),
      igst: round2(val.igst),
      cgst: round2(val.cgst),
      sgst: round2(val.sgst),
      totalTax: tTax,
      systemValueTax: round2(systemValueTax),
      varianceTax: systemValueTax > 0 ? round2(tTax - systemValueTax) : 0,
      filingGuidance,
    };
  };

  return [
    // Part II: Table 4
    makeWorking('4A', 'Part II', 'Supplies made to un-registered persons (B2C)', hasSectionSplits ? 'GSTR-1 (B2CS / B2CL)' : 'Need GSTR-1 section breakup', row4aVal, 0, 'Auto-filled from GSTR-1 B2CS/B2CL sections when GSTR-1 multi-tab Excel or section PDF is uploaded.'),
    makeWorking('4B', 'Part II', 'Supplies made to registered persons (B2B)', hasSectionSplits ? 'GSTR-1 (B2B)' : annSales1.hasData ? 'GSTR-1 Total (net of CN/DN)' : 'Tally Sales / GSTR-3B 3.1a', row4bVal, 0, 'Taxable B2B outward supplies; when GSTR-1 section splits are absent, consolidated outward sits here.'),
    makeWorking('4C', 'Part II', 'Zero rated supply (Export) on payment of tax', 'GSTR-1 Table 6A / EXP', row4cVal, 0, 'Exports with payment of IGST.'),
    makeWorking('4D', 'Part II', 'Supplies to SEZs on payment of tax', 'GSTR-1 Table 6B', row4dVal, 0, 'Supplies to SEZ units/developers on payment of tax.'),
    makeWorking('4E', 'Part II', 'Deemed Exports', 'GSTR-1 Table 6C', row4eVal, 0, 'Deemed exports notified under Sec 147.'),
    makeWorking('4F', 'Part II', 'Advances on which tax paid (no invoice issued)', 'GSTR-1 Table 11A (AT)', row4fVal, 0, 'Unadjusted advances at FY end.'),
    makeWorking('4G', 'Part II', 'Inward supplies liable to Reverse Charge (RCM Tax Payable)', 'GSTR-3B Table 3.1(d)', row4gVal, 0, 'Auto-filled from GSTR-3B 3.1(d); excluded from Total Turnover in 5N & claimed in 6C/6D.'),
    makeWorking('4G1', 'Part II', 'Supplies on which e-commerce operator pays u/s 9(5)', 'Portal 9(5) Auto-Draft', row4g1Val, 0, '0.00 unless e-commerce Sec 9(5) supplies reported.'),
    makeWorking('4H', 'Part II', 'Sub-total (4A to 4G1 above)', 'Sum(4A : 4G1)', row4hSub, 0, 'Gross supplies on which tax is payable before Credit/Debit Notes.'),
    makeWorking('4I (-)', 'Part II', 'Credit notes issued in respect of transactions in (B) to (E) above (-)', taxTotal(g1Breakup.creditNotes) > 0 ? 'GSTR-1 Table 9B (CDNR)' : 'Tally Credit Note Register', cn4iVal, 0, 'Deducted from 4H to arrive at net taxable outward supplies in 4N.'),
    makeWorking('4J (+)', 'Part II', 'Debit notes issued in respect of transactions in (B) to (E) above (+)', 'GSTR-1 Table 9B (DN)', dn4jVal, 0, 'Added to 4M net adjustment.'),
    makeWorking('4K (+)', 'Part II', 'Supplies / tax declared through Amendments (+)', 'GSTR-1 Amended Tabs (+)', amd4kVal, 0, 'Positive amendments within the same FY.'),
    makeWorking('4L (-)', 'Part II', 'Supplies / tax reduced through Amendments (-)', 'GSTR-1 Adjustment (-)', amd4lVal, 0, 'Negative amendments / advance adjustments within the same FY.'),
    makeWorking('4M', 'Part II', 'Sub-total (4I to 4L above)', '4J + 4K - 4I - 4L', row4mSub, 0, 'Net Credit/Debit Note & amendment adjustment.'),
    makeWorking('4N', 'Part II', 'Supplies and advances on which tax is to be paid (4H + 4M)', 'Auto: 4H + 4M (Outward + RCM)', outwardWithRcm, sys4, sys4 > 0 && Math.abs(taxTotal(outwardWithRcm) - sys4) > 10 ? 'Variance vs GSTR-9 System 4N — review GSTR-1 / 3B / Tally Credit Note differences.' : 'Aligned for GSTR-9 Table 4N filing.'),

    // Part II: Table 5
    makeWorking('5M', 'Part II', 'Sub-total Non-Taxable Supplies (Exempt, Nil-Rated, Non-GST, LUT Exp)', row5mVal.taxableValue > 0 ? 'GSTR-1 Exemp / System 5M' : '0.00 (Upload Exempt/LUT if any)', row5mVal, sys5, 'Non-GST, Exempt, Nil-rated & LUT zero-rated outward turnover (5A–5F / 5H–5K).'),
    makeWorking('5N', 'Part II', 'Total Turnover including advances (4N + 5M - 4G)', 'Formula: 4N + 5M - 4G (excl. RCM)', row5nTurnover, 0, 'Excludes RCM inward turnover (4G) and includes Exempt/Nil supplies (5M).'),

    // Part III: Table 6
    makeWorking('6A', 'Part III', 'Total ITC availed through FORM GSTR-3B (sum of Table 4A)', 'GSTR-3B Table 4(A)(3)+4(A)(5)+4(D)(1)', table6aVal, sys6a, 'Auto-populated from GSTR-3B Table 4A.'),
    makeWorking('6A1', 'Part III', 'ITC of preceding FY availed in current FY (excl. Rule 37/37A)', 'Manual / Preceding FY Carryover', table6a1Val, 0, 'Specify only if preceding-FY ITC was availed in current FY GSTR-3B.'),
    makeWorking('6A2', 'Part III', 'Net ITC of the Financial Year (6A - 6A1)', 'Formula: 6A - 6A1', table6a2Val, 0, 'Must match 6I (Sub-total 6B to 6H) so Table 6J = ₹0.00.'),
    makeWorking('6B', 'Part III', 'Inward supplies (Inputs / Capital Goods / Input Services, excl. RCM)', 'GSTR-3B Table 4(A)(5)', table6bVal, 0, 'Auto-filled from GSTR-3B 4(A)(5); classify on portal across Inputs / Capital Goods / Input Services.'),
    makeWorking('6C', 'Part III', 'Inward supplies from Unregistered persons liable to RCM (ITC availed)', 'Books RCM Unregistered Split', table6cVal, 0, 'Split RCM ITC paid in Cash under Unregistered (6C) vs Registered (6D).'),
    makeWorking('6D', 'Part III', 'Inward supplies from Registered persons liable to RCM (ITC availed)', 'GSTR-3B Table 4(A)(3)', table6dVal, 0, 'Auto-filled from GSTR-3B 4(A)(3); adjust between 6C and 6D as per supplier registration.'),
    makeWorking('6E', 'Part III', 'Import of goods (including supplies from SEZ)', 'GSTR-3B 4(A)(1)', table6eVal, 0, 'IGST paid on Bill of Entry / Import of Goods.'),
    makeWorking('6F', 'Part III', 'Import of services (excluding SEZ inward)', 'GSTR-3B 4(A)(2)', table6fVal, 0, 'Import of Services RCM ITC.'),
    makeWorking('6G', 'Part III', 'Input Tax Credit received from ISD', 'GSTR-3B 4(A)(4)', table6gVal, 0, 'ISD credit distributed via Form GSTR-6.'),
    makeWorking('6H', 'Part III', 'Amount of ITC reclaimed under provisions of the Act (Rule 37/37A / 4D1)', 'GSTR-3B Table 4(D)(1)', table6hVal, 0, 'Auto-filled from GSTR-3B Table 4(D)(1) reclaimed ITC.'),
    makeWorking('6I', 'Part III', 'Sub-total (6B to 6H above)', 'Sum(6B : 6H)', table6iVal, 0, 'Total classified ITC for the FY.'),
    makeWorking('6J', 'Part III', 'Difference (6I - 6A2 above)', 'Formula: 6I - 6A2', table6jDiff, 0, Math.abs(taxTotal(table6jDiff)) <= 1 ? 'Table 6J = ₹0.00 (Balanced — ready for portal).' : 'Ensure 6I equals 6A2 so Table 6J becomes ₹0.00.'),
    makeWorking('6O', 'Part III', 'Total ITC availed (6I + 6N above)', 'Formula: 6I + 6K–6M', table6oVal, sys6o, 'Net classified ITC before Table 7 reversals.'),

    // Part III: Table 7
    makeWorking('7A–7D', 'Part III', 'Reversals under Rules 37, 37A, 38, 39, 42 & 43 (if split manually)', 'Manual Split (if not under 7H1)', emptyBreakdown(), 0, 'FY 2025-26 Portal auto-populates GSTR-3B 4(B)(1) directly into Table 7(H1) below.'),
    makeWorking('7E', 'Part III', 'Ineligible ITC as per Section 17(5)', !has3bReversals && usable8aReg ? 'Table 8A Ineligible Rows' : '0.00 (Shown in 7H1)', rev7eVal, 0, 'Use Table 7E if blocked credit was availed in 4(A) and reversed via Sec 17(5).'),
    makeWorking('7H1', 'Part III', 'OTHER 4(B)(1) — ITC Reversed as per Rules 38, 42, 43 & Sec 17(5)', 'GSTR-3B Table 4(B)(1)', rev7h1Val, 0, 'Auto-filled from GSTR-3B 4(B)(1) matching FY 2025-26 GST Portal Table 7(H1).'),
    makeWorking('7H', 'Part III', 'Other Reversals under Table 4(B)(2) (Rule 37 / Others)', 'GSTR-3B Table 4(B)(2)', rev7hVal, 0, 'Auto-filled from GSTR-3B 4(B)(2) Others.'),
    makeWorking('7I', 'Part III', 'Total ITC Reversed (Sum of 7A to 7H1 above)', 'Sum(7A : 7H1)', rev7iVal, 0, 'Total ITC reversed during the FY; deducted from 6O.'),
    makeWorking('7J', 'Part III', 'Net ITC Available for Utilization (6O - 7I)', 'Formula: 6O - 7I', net7jVal, 0, 'Net Eligible ITC after Rules 38, 42, 43 & Sec 17(5) reversals.'),

    // Part III: Table 8
    makeWorking('8A', 'Part III', 'ITC as per GSTR-2B [Table 3(I) thereof] / Table 8A Register', usable8aReg ? 'Table 8A Register Net' : gstr9System && sys8a > 0 ? 'GSTR-9 System 8A' : 'GSTR-2B Net (B2B - CDNR)', table8aVal, sys8a, 'Non-editable on portal; benchmarked against 8B in Table 8D.'),
    makeWorking('8B', 'Part III', 'ITC as per sum total of 6(B) and 6(H) above', 'Table 6B + 6H (GSTR-3B 4A5 + 4D1)', table8bVal, 0, 'Auto-linked to Table 6B + 6H (excludes RCM, Imports, ISD, and prior-FY ITC in 6A1).'),
    makeWorking('8C', 'Part III', 'ITC on inward supplies received in FY availed in next FY', 'Next-FY Claimed ITC (Manual / 8A Buffer)', table8cVal, 0, taxTotal(raw8aMinus8b) > 1 ? `Positive 8A-8B buffer of ₹${taxTotal(raw8aMinus8b).toLocaleString('en-IN')} detected — enter here if availed in Apr–Nov next FY.` : '0.00 unless FY invoices were claimed in next FY GSTR-3B.'),
    makeWorking('8D', 'Part III', 'Difference [8A - (8B + 8C)]', 'Formula: 8A - (8B + 8C)', table8dDiff, 0, taxTotal(table8dDiff) >= 0 ? 'Positive 8D: allocate to 8C (next-FY claim) or 8E (not availed).' : 'Negative 8D (Claimed > 8A): review missing 2B invoices / reverse via DRC-03.'),
    makeWorking('8E', 'Part III', 'ITC available but not availed (lapsed if not in 8C/8F)', 'Auto from positive 8D', table8eVal, 0, 'Reduce by amount declared in 8C once verified against next FY GSTR-3B.'),
    makeWorking('8F', 'Part III', 'ITC available but ineligible (Sec 17(5) / PoS / Blocked)', usable8aReg ? 'Table 8A Ineligible Rows' : '0.00', table8fVal, 0, 'Auto-filled from Table 8A Register Ineligible rows.'),
    makeWorking('8K', 'Part III', 'Total ITC to be lapsed in current FY (8E + 8F + 8J)', 'Formula: 8E + 8F + 8J', table8kVal, 0, 'Auto-computed lapsed ITC for GSTR-9 Part III closure.'),

    // Part IV: Table 9
    makeWorking('9 (Payable)', 'Part IV', 'Tax Payable as declared in returns (Output + RCM)', 'GSTR-3B Table 6.1 / 3.1(a)+3.1(d)', t9PayableVal, sys9Pay, 'Cross-check head-wise matrix in Table 9 Tax Paid section below.'),
    makeWorking('9 (Paid)', 'Part IV', 'Total Tax Paid (Through Cash + Through ITC)', table9Rows.length > 0 ? 'GSTR-3B Table 6.1 Paid' : gstr9System ? 'GSTR-9 System 9' : '3B Liability', t9PaidVal, sys9Paid, 'Must equal Table 9 Payable (Difference Col 9 = ₹0.00).'),

    // Part V: Tables 10-13
    makeWorking('10 (+)', 'Part V', 'Supplies / tax declared through Invoices/DN/Amendments in next FY (+)', 'Positive Outward Diff (Books/1 vs 3B)', t10Val, 0, taxTotal(t10Val) > 10 ? 'Unfiled outward tax from Books/GSTR-1 suggested for Table 10 (if paid in Apr–Nov next FY).' : '₹0.00 (No positive outward differential).'),
    makeWorking('11 (-)', 'Part V', 'Supplies / tax reduced through Amendments/Credit Notes in next FY (-)', 'Negative Outward Diff (Books/1 vs 3B)', t11Val, 0, taxTotal(t11Val) > 10 ? 'Excess 3B outward reduction suggested for Table 11 (if adjusted in Apr–Nov next FY).' : '₹0.00 (No negative outward differential).'),
    makeWorking('12', 'Part V', 'ITC of the financial year reversed in the next financial year', 'Manual / Next-FY Reversal', emptyBreakdown(), 0, 'Enter only if ITC of current FY was reversed in Apr–Nov next FY GSTR-3B.'),
    makeWorking('13', 'Part V', 'ITC of the financial year availed in the next financial year', 'Next-FY ITC (cf. Table 8C)', table8cVal, 0, taxTotal(raw8aMinus8b) > 1 ? `Check ₹${taxTotal(raw8aMinus8b).toLocaleString('en-IN')} positive 8A-8B buffer if availed in Apr–Nov next FY.` : 'Must reconcile with Table 8C.'),
    makeWorking('Turnover (5N+10-11)', 'Part V', 'Total Turnover (5N + Table 10 - Table 11)', 'Formula: 5N + 10 - 11', totalTurnover10_11, 0, 'Final Annual Return Turnover shown at bottom of Portal Tables 10–13.'),

    // Part VI: Tables 14-19
    makeWorking('14', 'Part VI', 'Differential tax payable/paid on account of Table 10 & 11', 'Net (Table 10 - Table 11)', subtractBreakdowns(t10Val, t11Val), 0, 'Enter tax payable & paid in Apr–Nov next FY against Table 10/11 adjustments.'),
    makeWorking('15 / 16', 'Part VI', 'Demands & Refunds (15A–G) & Composition / Sec 143 / Approval (16A–C)', 'Portal 15 & 16 Optional / Nil', emptyBreakdown(), 0, 'Leave ₹0.00 if no pending GST demands, refunds, Sec 143 job-work, or composition purchases.'),
    makeWorking('17 (HSN Out)', 'Part VI', `HSN-wise Summary of Outward Supplies (${hsnOutward.length} HSN line(s))`, hsnOutward.length > 0 ? 'GSTR-1 HSN Summary' : 'Upload GSTR-1 HSN Tab/Section', hsnOutSum, 0, hsnOutward.length > 0 ? `Auto-filled ${hsnOutward.length} Outward HSN rows from GSTR-1 (see Table 17 schedule).` : 'Optional/Upload GSTR-1 with HSN tab to auto-fill Table 17.'),
    makeWorking('18 (HSN In)', 'Part VI', 'HSN-wise Summary of Inward Supplies', 'Optional (Portal FY 25-26)', emptyBreakdown(), 0, 'Optional on GST Portal for FY 2025-26 (usually "No Records" unless elected).'),
    makeWorking('19 (Late Fee)', 'Part VI', 'Late fee payable and paid (CGST + SGST)', 'GSTR-3B Table 5.1 Late Fee', { taxableValue: 0, igst: 0, cgst: round2(totalLateFee / 2), sgst: round2(totalLateFee / 2) }, 0, totalLateFee > 0 ? `₹${totalLateFee.toLocaleString('en-IN')} late fee captured from GSTR-3B.` : '₹0.00 late fee for delayed GSTR-9 if filed by due date.'),
  ];
}

export function buildDrc03Checklist(
  months: MonthlyGstRecord[],
  gstr9System: Gstr9SystemSummary | null,
  table8aRegister: Table8aRegisterSummary | null,
  transactionMismatches: TransactionMismatchItem[],
  taxLiabilitySummary: TaxLiabilityComparisonSummary | null = null,
): Drc03ActionItem[] {
  const taxTotal = (b: TaxBreakdown) => round2(b.igst + b.cgst + b.sgst);
  const annSales3b = sumAnnualField(months, (m) => m.salesGstr3b);
  const annSales1 = sumAnnualField(months, (m) => m.salesGstr1);
  const annSalesTally = sumAnnualField(months, (m) => m.salesTally);
  const ann3bItc = sumAnnualField(months, (m) => m.inwardGstr3bItc);
  const ann3bRev4b1 = sumAnnualField(months, (m) => m.itcReversed4b1 ?? null);
  const ann3bRev4b2 = sumAnnualField(months, (m) => m.itcReversed4b2 ?? null);
  const reversed4bTax = round2(taxTotal(ann3bRev4b1.sum) + taxTotal(ann3bRev4b2.sum));
  const annRcmDecl = sumAnnualField(months, (m) => m.rcmDeclared3b);
  const annRcmClaim = sumAnnualField(months, (m) => m.rcmClaimed3b);
  const ann2bB2b = sumAnnualField(months, (m) => m.inwardGstr2b);
  const ann2bCdnr = sumAnnualField(months, (m) => m.creditNote2b);
  const ann2bNetTax = round2(taxTotal(ann2bB2b.sum) - taxTotal(ann2bCdnr.sum));

  const checks: Drc03ActionItem[] = [];

  // 1. Output Tax Shortfall (GSTR-1 / Tally vs GSTR-3B)
  const expectedOutTax = Math.max(
    annSales1.hasData ? taxTotal(annSales1.sum) : 0,
    annSalesTally.hasData ? taxTotal(annSalesTally.sum) : 0,
  );
  const filed3bOutTax = annSales3b.hasData ? taxTotal(annSales3b.sum) : 0;
  if ((annSales1.hasData || annSalesTally.hasData) && annSales3b.hasData) {
    const outShortfall = round2(expectedOutTax - filed3bOutTax);
    checks.push({
      id: 'drc03-outward',
      category: 'Output Liability (Table 4 / 9)',
      checkTitle: 'Outward Tax Shortfall (GSTR-1 / Books vs GSTR-3B 3.1a)',
      severity: outShortfall > 10 ? 'critical' : Math.abs(outShortfall) > 10 ? 'minor' : 'match',
      amountImpact: outShortfall,
      statusLabel: outShortfall > 10 ? 'Potential DRC-03 Liability' : Math.abs(outShortfall) <= 10 ? 'Clear' : 'Excess in 3B',
      recommendedAction:
        outShortfall > 10
          ? `₹${outShortfall.toLocaleString('en-IN')} outward tax unfiled in GSTR-3B: report in Table 10 (if paid next FY) or pay via DRC-03 with interest.`
          : 'Outward tax declared in GSTR-3B covers GSTR-1 / Tally Sales.',
    });
  }

  // 2. Excess ITC Availed (GSTR-3B Net 4A5-4B vs Table 8A / GSTR-2B Net)
  const usable8aDrc = hasUsableTable8a(table8aRegister) ? table8aRegister : null;
  const portalEligibleTax = usable8aDrc
    ? taxTotal(usable8aDrc.netAvailable8a)
    : gstr9System && taxTotal(gstr9System.table8aAutoItc) > 0
      ? taxTotal(gstr9System.table8aAutoItc)
      : ann2bNetTax;
  const claimed4a5Tax = ann3bItc.hasData ? taxTotal(ann3bItc.sum) : 0;
  const claimedNet3bTax = round2(claimed4a5Tax - reversed4bTax);
  if (claimed4a5Tax > 0 && portalEligibleTax > 0) {
    const excessItc = round2(claimedNet3bTax - portalEligibleTax);
    checks.push({
      id: 'drc03-excess-itc',
      category: 'ITC / Table 8D Check',
      checkTitle:
        reversed4bTax > 0
          ? 'Excess ITC Claimed Check (GSTR-3B Net 4A5-4B vs Net Eligible 8A/2B)'
          : 'Excess ITC Claimed Check (GSTR-3B 4A5 vs Net Eligible 8A/2B)',
      severity: excessItc > 10 ? 'critical' : 'match',
      amountImpact: excessItc,
      statusLabel: excessItc > 10 ? 'Reversal / DRC-03 Check' : 'Within Eligible 8A/2B',
      recommendedAction:
        excessItc > 10
          ? `Net claimed ITC (₹${claimedNet3bTax.toLocaleString('en-IN')}) exceeds Eligible 8A/2B by ₹${excessItc.toLocaleString('en-IN')}. Verify supplier filings or reverse excess via DRC-03.`
          : `Eligible 8A/2B covers Net GSTR-3B ITC ₹${claimedNet3bTax.toLocaleString('en-IN')} (buffer: ₹${Math.abs(excessItc).toLocaleString('en-IN')}).`,
    });
  }

  // 2b. GSTR-3B Table 4(B) ITC Reversals (Rules 38,42,43 & Sec 17(5))
  if (reversed4bTax !== 0) {
    const r4b1 = taxTotal(ann3bRev4b1.sum);
    const r4b2 = taxTotal(ann3bRev4b2.sum);
    checks.push({
      id: 'drc03-4b-reversal',
      category: 'ITC Reversals (Table 7A–7I)',
      checkTitle: 'GSTR-3B Table 4(B)(1) Rules 38,42,43 & Sec 17(5) + 4(B)(2) Others',
      severity: 'match',
      amountImpact: reversed4bTax,
      statusLabel: `Net 3B ITC: ₹${claimedNet3bTax.toLocaleString('en-IN')}`,
      recommendedAction: `₹${r4b1.toLocaleString('en-IN')} reversed under 4(B)(1) (Rules 38/42/43 & Sec 17(5)) and ₹${r4b2.toLocaleString('en-IN')} under 4(B)(2). Report in GSTR-9 Table 7A–7H (7I).`,
    });
  }

  // 3. RCM Liability & Claim Alignment
  if (annRcmDecl.hasData || annRcmClaim.hasData) {
    const rcmGap = round2(taxTotal(annRcmDecl.sum) - taxTotal(annRcmClaim.sum));
    checks.push({
      id: 'drc03-rcm',
      category: 'Reverse Charge (Table 4G / 6C–6D)',
      checkTitle: 'RCM Declared (3.1d) vs RCM ITC Claimed (4A3)',
      severity: Math.abs(rcmGap) > 10 ? 'critical' : 'match',
      amountImpact: rcmGap,
      statusLabel: Math.abs(rcmGap) <= 10 ? 'Balanced' : rcmGap > 0 ? 'Unclaimed RCM' : 'Excess RCM ITC',
      recommendedAction:
        Math.abs(rcmGap) <= 10
          ? 'RCM declared & paid in Cash matches RCM ITC claimed.'
          : 'Reconcile RCM liability paid in Cash (Table 9) with eligible RCM ITC in Table 6C/6D.',
    });
  }

  // 4. Table 9 Unpaid Liability
  if (gstr9System) {
    const t9Pay = taxTotal(gstr9System.table9TaxPayable);
    const t9Paid = round2(taxTotal(gstr9System.table9TaxPaidCash) + taxTotal(gstr9System.table9TaxPaidItc));
    const unpaid = round2(t9Pay - t9Paid);
    checks.push({
      id: 'drc03-t9',
      category: 'Tax Payment (Table 9)',
      checkTitle: 'GSTR-9 Table 9 Tax Payable vs Paid (Cash + ITC)',
      severity: unpaid > 1 ? 'critical' : 'match',
      amountImpact: unpaid,
      statusLabel: unpaid > 1 ? 'Unpaid Tax' : 'Fully Paid',
      recommendedAction:
        unpaid > 1
          ? `Shortfall of ₹${unpaid.toLocaleString('en-IN')} in Table 9; discharge via DRC-03 before filing.`
          : 'Zero unpaid tax shortfall in GSTR-9 Table 9.',
    });
  }

  // 5. Sec 17(5) / Ineligible ITC in Table 8A
  if (table8aRegister && taxTotal(table8aRegister.ineligible) > 0) {
    const inelTax = taxTotal(table8aRegister.ineligible);
    checks.push({
      id: 'drc03-17-5',
      category: 'Blocked Credits (Table 7E / 8F)',
      checkTitle: 'Ineligible / Sec 17(5) Rows Found in Table 8A Register',
      severity: 'minor',
      amountImpact: inelTax,
      statusLabel: `${table8aRegister.ineligibleRows} Ineligible Row(s)`,
      recommendedAction: `₹${inelTax.toLocaleString('en-IN')} marked Ineligible in 8A Register — confirm excluded from Table 6B (or reversed in Table 7E).`,
    });
  }

  // 6. Invoice-Level Mismatch Follow-ups
  const unlinkedTally = transactionMismatches.filter((t) => t.status === 'only_in_tally');
  const unlinkedPortal = transactionMismatches.filter((t) => t.status === 'only_in_portal_2b');
  if (unlinkedTally.length > 0 || unlinkedPortal.length > 0) {
    const impact = round2(
      unlinkedTally.reduce((a, t) => a + t.totalTaxDiff, 0) +
        unlinkedPortal.reduce((a, t) => a + t.totalTaxDiff, 0),
    );
    checks.push({
      id: 'drc03-tx',
      category: 'Vendor / Invoice Audit',
      checkTitle: 'Unreconciled Purchase Invoices & Credit Notes',
      severity: 'minor',
      amountImpact: impact,
      statusLabel: `${unlinkedTally.length} Only Tally · ${unlinkedPortal.length} Only Portal`,
      recommendedAction:
        'Review Transaction Mismatch Report and Vendor-Wise 8A Reco for unregistered freight/expenses or unbooked CDNR credit notes.',
    });
  }

  // 7. GST Portal Tax Liability & ITC Comparison Summary Check
  if (taxLiabilitySummary) {
    const liab1 = taxTotal(taxLiabilitySummary.totals.summaryLiability1);
    const paid3b = taxTotal(taxLiabilitySummary.totals.summaryPaid3b);
    const drc03 = taxTotal(taxLiabilitySummary.totals.drc03Paid);
    const rcm3b = taxTotal(taxLiabilitySummary.totals.rcm3b);
    const netDiff = round2(paid3b + drc03 - liab1);
    const isOnlyRcmExcess = netDiff > 10 && Math.abs(netDiff - rcm3b) <= 500;
    checks.push({
      id: 'drc03-portal-comp',
      category: 'GST Portal Tax Comparison',
      checkTitle: 'Portal Liability Paid (3B + DRC-03) vs GSTR-1/2B Liability',
      severity: netDiff < -10 ? 'critical' : netDiff > 10 && !isOnlyRcmExcess ? 'minor' : 'match',
      amountImpact: netDiff,
      statusLabel:
        netDiff < -10
          ? 'Shortfall in 3B'
          : isOnlyRcmExcess
            ? 'RCM Difference (Balanced)'
            : netDiff > 10
              ? 'Excess Paid in 3B'
              : 'Matched 100%',
      recommendedAction:
        netDiff < -10
          ? `Portal Comparison shows shortfall of ₹${Math.abs(netDiff).toLocaleString('en-IN')} between GSTR-1/2B and GSTR-3B — verify or pay via DRC-03.`
          : isOnlyRcmExcess
            ? `Difference of ₹${netDiff.toLocaleString('en-IN')} matches RCM declared in 3B Table 3.1(d) (₹${rcm3b.toLocaleString('en-IN')}) not auto-drafted in 2B.`
            : `GST Portal Liability Summary balanced (DRC-03 paid: ₹${drc03.toLocaleString('en-IN')}).`,
    });
  }

  return checks;
}

function toHeadAmounts(b: TaxBreakdown | null | undefined, cess = 0): Table8HeadAmounts {
  const igst = round2(b?.igst ?? 0);
  const cgst = round2(b?.cgst ?? 0);
  const sgst = round2(b?.sgst ?? 0);
  const cessVal = round2(cess);
  return {
    igst,
    cgst,
    sgst,
    cess: cessVal,
    total: round2(igst + cgst + sgst + cessVal),
  };
}

function subtractHeads(a: Table8HeadAmounts, b: Table8HeadAmounts): Table8HeadAmounts {
  const igst = round2(a.igst - b.igst);
  const cgst = round2(a.cgst - b.cgst);
  const sgst = round2(a.sgst - b.sgst);
  const cess = round2(a.cess - b.cess);
  return { igst, cgst, sgst, cess, total: round2(igst + cgst + sgst + cess) };
}

function addHeads(...items: Table8HeadAmounts[]): Table8HeadAmounts {
  return items.reduce(
    (acc, cur) => {
      const igst = round2(acc.igst + cur.igst);
      const cgst = round2(acc.cgst + cur.cgst);
      const sgst = round2(acc.sgst + cur.sgst);
      const cess = round2(acc.cess + cur.cess);
      return { igst, cgst, sgst, cess, total: round2(igst + cgst + sgst + cess) };
    },
    { igst: 0, cgst: 0, sgst: 0, cess: 0, total: 0 },
  );
}

function parseDocYearMonth(dateStr: string | undefined): string | null {
  if (!dateStr) return null;
  const s = dateStr.trim();
  if (!s) return null;
  const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) {
    return `${iso[1]}-${iso[2].padStart(2, '0')}`;
  }
  const dmyNum = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (dmyNum) {
    const yr = dmyNum[3].length === 2 ? `20${dmyNum[3]}` : dmyNum[3];
    return `${yr}-${dmyNum[2].padStart(2, '0')}`;
  }
  const monthNames: Record<string, string> = {
    jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06',
    jul: '07', aug: '08', sep: '09', oct: '10', nov: '11', dec: '12',
  };
  const dmyMon = s.match(/^(\d{1,2})[-\s/]([a-z]{3})[a-z]*[-\s/](\d{2,4})/i);
  if (dmyMon) {
    const m = monthNames[dmyMon[2].toLowerCase()];
    if (m) {
      const yr = dmyMon[3].length === 2 ? `20${dmyMon[3]}` : dmyMon[3];
      return `${yr}-${m}`;
    }
  }
  return null;
}

export function buildTable8ReconciliationReport(
  months: MonthlyGstRecord[],
  gstr9System: Gstr9SystemSummary | null,
  table8aRegister: Table8aRegisterSummary | null,
  taxLiabilitySummary: TaxLiabilityComparisonSummary | null,
  transactionMismatches: TransactionMismatchItem[],
  portal2bItems: ExtractedInvoiceRow[] = [],
  table8aItems: ExtractedInvoiceRow[] = [],
): Table8ReconciliationReport {
  const financialYear =
    taxLiabilitySummary?.financialYear || gstr9System?.financialYear || '2025-26';
  const fyMatch = financialYear.match(/(\d{4})/);
  const fyStartYear = fyMatch ? Number(fyMatch[1]) : 2025;
  const fyStartMonthKey = `${fyStartYear}-04`;
  const fyEndMonthKey = `${fyStartYear + 1}-03`;

  const ann2bB2b = sumAnnualField(months, (m) => m.inwardGstr2b);
  const ann2bCdnr = sumAnnualField(months, (m) => m.creditNote2b);
  const ann2bNet: TaxBreakdown = {
    taxableValue: round2(ann2bB2b.sum.taxableValue - ann2bCdnr.sum.taxableValue),
    igst: round2(ann2bB2b.sum.igst - ann2bCdnr.sum.igst),
    cgst: round2(ann2bB2b.sum.cgst - ann2bCdnr.sum.cgst),
    sgst: round2(ann2bB2b.sum.sgst - ann2bCdnr.sum.sgst),
  };

  const ann6B = sumAnnualField(months, (m) => m.inwardGstr3bItc).sum;
  const ann6H = sumAnnualField(months, (m) => m.itcReclaimed4d1 ?? null).sum;
  const ann6D = sumAnnualField(months, (m) => m.rcmClaimed3b).sum;
  const ann4B1 = sumAnnualField(months, (m) => m.itcReversed4b1 ?? null).sum;
  const ann4B2 = sumAnnualField(months, (m) => m.itcReversed4b2 ?? null).sum;

  // Step 2 & Step 3 invoice-level composite & spillover diagnostics
  let matchedInvoices = 0;
  let matchedTax = 0;
  let onlyInPortalCount = 0;
  let onlyInPortalTax = 0;
  let onlyInTallyCount = 0;
  let onlyInTallyTax = 0;
  for (const t of transactionMismatches) {
    if (t.status === 'matched' || t.status === 'value_mismatch') {
      matchedInvoices++;
      const pTax = t.portal2b
        ? t.portal2b.igst + t.portal2b.cgst + t.portal2b.sgst
        : t.table8a
          ? t.table8a.igst + t.table8a.cgst + t.table8a.sgst
          : 0;
      matchedTax = round2(matchedTax + pTax);
    } else if (t.status === 'only_in_portal_2b' || t.status === 'only_in_table_8a') {
      onlyInPortalCount++;
      const pTax = t.portal2b
        ? t.portal2b.igst + t.portal2b.cgst + t.portal2b.sgst
        : t.table8a
          ? t.table8a.igst + t.table8a.cgst + t.table8a.sgst
          : 0;
      onlyInPortalTax = round2(onlyInPortalTax + pTax);
    } else if (t.status === 'only_in_tally') {
      onlyInTallyCount++;
      const tTax = t.tally ? t.tally.igst + t.tally.cgst + t.tally.sgst : 0;
      onlyInTallyTax = round2(onlyInTallyTax + tTax);
    }
  }

  let priorFyIn2bCount = 0;
  let priorFyIn2bTax = 0;
  let priorFyIn2bBd = emptyBreakdown();
  let nextFySpilloverCount = 0;
  let nextFySpilloverTax = 0;
  let nextFySpilloverBd = emptyBreakdown();
  const nextFySpilloverItems: NonNullable<Table8ReconciliationReport['nextFySpilloverItems']> = [];

  for (const row of portal2bItems) {
    const sign = row.isCreditNote ? -1 : 1;
    const tax = sign * (row.igst + row.cgst + row.sgst);
    const docYm = parseDocYearMonth(row.date);
    if (docYm && docYm < fyStartMonthKey && row.monthKey >= fyStartMonthKey && row.monthKey <= fyEndMonthKey) {
      priorFyIn2bCount++;
      priorFyIn2bTax = round2(priorFyIn2bTax + tax);
      priorFyIn2bBd = {
        taxableValue: round2(priorFyIn2bBd.taxableValue + sign * row.taxableValue),
        igst: round2(priorFyIn2bBd.igst + sign * row.igst),
        cgst: round2(priorFyIn2bBd.cgst + sign * row.cgst),
        sgst: round2(priorFyIn2bBd.sgst + sign * row.sgst),
      };
    } else if (row.monthKey > fyEndMonthKey && (!docYm || (docYm >= fyStartMonthKey && docYm <= fyEndMonthKey))) {
      nextFySpilloverCount++;
      nextFySpilloverTax = round2(nextFySpilloverTax + tax);
      nextFySpilloverBd = {
        taxableValue: round2(nextFySpilloverBd.taxableValue + sign * row.taxableValue),
        igst: round2(nextFySpilloverBd.igst + sign * row.igst),
        cgst: round2(nextFySpilloverBd.cgst + sign * row.cgst),
        sgst: round2(nextFySpilloverBd.sgst + sign * row.sgst),
      };
    }
  }
  const t8aSpillRows = table8aItems.filter((row) => row.monthKey > fyEndMonthKey && !row.isIneligible);
  if (t8aSpillRows.length > 0) {
    // Table 8A explicitly tags next-FY GSTR-2B period rows (e.g. MAY-26 -> Table 8C)
    nextFySpilloverCount = 0;
    nextFySpilloverTax = 0;
    nextFySpilloverBd = emptyBreakdown();
    for (const row of t8aSpillRows) {
      const sign = row.isCreditNote ? -1 : 1;
      const rowTax = round2(sign * (row.igst + row.cgst + row.sgst));
      nextFySpilloverCount++;
      nextFySpilloverTax = round2(nextFySpilloverTax + rowTax);
      nextFySpilloverBd = {
        taxableValue: round2(nextFySpilloverBd.taxableValue + sign * row.taxableValue),
        igst: round2(nextFySpilloverBd.igst + sign * row.igst),
        cgst: round2(nextFySpilloverBd.cgst + sign * row.cgst),
        sgst: round2(nextFySpilloverBd.sgst + sign * row.sgst),
      };
      nextFySpilloverItems.push({
        docNo: row.docNo,
        docDate: row.date,
        partyName: row.partyName,
        gstin: row.gstin,
        gstr2bPeriod: row.monthKey,
        taxableValue: round2(sign * row.taxableValue),
        igst: round2(sign * row.igst),
        cgst: round2(sign * row.cgst),
        sgst: round2(sign * row.sgst),
        totalTax: rowTax,
      });
    }
  }

  // Core Table 8 Calculations
  const usable8a = hasUsableTable8a(table8aRegister) ? table8aRegister : null;
  if (
    nextFySpilloverCount === 0 &&
    usable8a?.nextFySpillover8c &&
    (usable8a.nextFySpillover8c.igst !== 0 || usable8a.nextFySpillover8c.cgst !== 0 || usable8a.nextFySpillover8c.sgst !== 0)
  ) {
    nextFySpilloverBd = usable8a.nextFySpillover8c;
    nextFySpilloverTax = round2(
      nextFySpilloverBd.igst + nextFySpilloverBd.cgst + nextFySpilloverBd.sgst,
    );
    nextFySpilloverCount = 1;
  }
  const t8aSystemSum = gstr9System
    ? gstr9System.table8aAutoItc.igst + gstr9System.table8aAutoItc.cgst + gstr9System.table8aAutoItc.sgst
    : 0;
  const head8A = toHeadAmounts(
    usable8a
      ? usable8a.netAvailable8a
      : gstr9System && t8aSystemSum > 0
        ? gstr9System.table8aAutoItc
        : ann2bNet,
  );
  const head8B = addHeads(toHeadAmounts(ann6B), toHeadAmounts(ann6H));
  const head8C = toHeadAmounts(nextFySpilloverBd);
  const head8D = subtractHeads(head8A, addHeads(head8B, head8C));

  const rawIneligHead = toHeadAmounts(usable8a?.ineligible ?? null);
  const rawWrongPosHead = toHeadAmounts(usable8a?.wrongPosIneligible ?? null);
  const rawSec175Head: Table8HeadAmounts = {
    igst: round2(Math.max(0, rawIneligHead.igst - rawWrongPosHead.igst)),
    cgst: round2(Math.max(0, rawIneligHead.cgst - rawWrongPosHead.cgst)),
    sgst: round2(Math.max(0, rawIneligHead.sgst - rawWrongPosHead.sgst)),
    cess: 0,
    total: 0,
  };
  rawSec175Head.total = round2(rawSec175Head.igst + rawSec175Head.cgst + rawSec175Head.sgst);

  // Allocate variance into Working Paper Bridge (Audit & Notice Defense) per head
  const reclaim6HHead = toHeadAmounts(ann6H);
  const bridgeItem1: Table8HeadAmounts = { igst: 0, cgst: 0, sgst: 0, cess: 0, total: 0 };
  const bridgeItem2: Table8HeadAmounts = { igst: 0, cgst: 0, sgst: 0, cess: 0, total: 0 };
  const bridgeItem3: Table8HeadAmounts = { igst: 0, cgst: 0, sgst: 0, cess: 0, total: 0 };
  const bridgeItem4: Table8HeadAmounts = { igst: 0, cgst: 0, sgst: 0, cess: 0, total: 0 };
  const bridgeItem5: Table8HeadAmounts = { igst: 0, cgst: 0, sgst: 0, cess: 0, total: 0 };

  for (const h of ['igst', 'cgst', 'sgst', 'cess'] as const) {
    const diff = head8D[h];
    if (diff > 0) {
      let rem = diff;
      const wp = Math.min(rem, rawWrongPosHead[h]);
      bridgeItem2[h] = round2(wp);
      rem = round2(rem - wp);

      const s17 = Math.min(rem, rawSec175Head[h]);
      bridgeItem1[h] = round2(s17);
      rem = round2(rem - s17);

      bridgeItem3[h] = round2(rem);
    } else if (diff < 0) {
      // Negative variance in 8D explained by prior-year reversed ITC reclaimed via 6H (4D1)
      const absDiff = Math.abs(diff);
      const revAvail = Math.min(absDiff, reclaim6HHead[h]);
      if (revAvail > 0) {
        bridgeItem4[h] = round2(-revAvail);
      }
    }
  }
  for (const item of [bridgeItem1, bridgeItem2, bridgeItem3, bridgeItem4, bridgeItem5]) {
    item.total = round2(item.igst + item.cgst + item.sgst + item.cess);
  }

  const head8F = addHeads(bridgeItem1, bridgeItem2);
  const head8E = { ...bridgeItem3 };
  const head8G = toHeadAmounts({
    taxableValue: 0,
    igst: taxLiabilitySummary?.totals.importGoods2b.igst ?? 0,
    cgst: 0,
    sgst: 0,
  });
  const head8H = toHeadAmounts(taxLiabilitySummary?.totals.importGoods3b ?? null);
  const head8H1: Table8HeadAmounts = { igst: 0, cgst: 0, sgst: 0, cess: 0, total: 0 };
  const head8I = subtractHeads(head8G, addHeads(head8H, head8H1));
  const head8J: Table8HeadAmounts = {
    igst: head8I.igst > 0 ? head8I.igst : 0,
    cgst: 0,
    sgst: 0,
    cess: head8I.cess > 0 ? head8I.cess : 0,
    total: round2((head8I.igst > 0 ? head8I.igst : 0) + (head8I.cess > 0 ? head8I.cess : 0)),
  };
  const head8K = addHeads(head8E, head8F, head8J);

  const explainedSum = addHeads(bridgeItem1, bridgeItem2, bridgeItem3, bridgeItem4, bridgeItem5);
  const unreconciled = subtractHeads(head8D, explainedSum);
  const isReconciledZero = Math.abs(unreconciled.total) <= 1;

  const coreFormulaRows: Table8CoreRow[] = [
    {
      tableRow: '8A',
      description: 'ITC as per GSTR-2B (Table 3 & 5 thereof)',
      sourceCalculation: usable8a
        ? 'Table 8A Document Details Excel (excludes RCM & Imports)'
        : gstr9System && t8aSystemSum > 0
          ? 'GSTR-9 System Auto-Drafted 8A (excludes RCM & Imports)'
          : 'GSTR-2B Net Non-RCM Fallback (B2B - CDNR)',
      amounts: head8A,
    },
    {
      tableRow: '8B',
      description: 'ITC as per sum total of 6(B) and 6(H)',
      sourceCalculation: 'ITC availed in current FY GSTR-3B [4A(5) + 4D(1)], excl. RCM, Imports, ISD & 6A1',
      amounts: head8B,
    },
    {
      tableRow: '8C',
      description: 'ITC on inward supplies received during FY but availed in next FY',
      sourceCalculation:
        head8C.total > 0
          ? 'Detected Apr–Oct next-FY GSTR-2B spillover eligible u/s 16(4)'
          : 'Apr–Oct of subsequent FY GSTR-3B claims (upload/enter if availed next FY)',
      amounts: head8C,
    },
    {
      tableRow: '8D',
      description: 'Difference [= 8A - (8B + 8C)]',
      sourceCalculation: 'Formula: 8A - (8B + 8C)',
      amounts: head8D,
      highlight: head8D.total < -1 ? 'alert' : 'subtotal',
    },
    {
      tableRow: '8E',
      description: 'ITC available but not availed (out of 8D)',
      sourceCalculation: 'Eligible FY ITC reflected in 8A missed/unclaimed (time-barred u/s 16(4))',
      amounts: head8E,
    },
    {
      tableRow: '8F',
      description: 'ITC available but ineligible (out of 8D)',
      sourceCalculation:
        rawIneligHead.total > 0
          ? 'Blocked credit u/s 17(5), non-business use, or wrong POS in Table 8A'
          : 'Sec 17(5) / Wrong POS not availed in 3B',
      amounts: head8F,
    },
    {
      tableRow: '8G',
      description: 'IGST paid on Import of Goods (including supplies from SEZ)',
      sourceCalculation: taxLiabilitySummary
        ? 'Portal Sec 5 / ICEGATE Bill of Entry IGST paid'
        : 'ICEGATE / Bill of Entry IGST paid',
      amounts: head8G,
    },
    {
      tableRow: '8H',
      description: 'IGST credit availed on Import of Goods in current FY [Table 6(E)]',
      sourceCalculation: 'GSTR-3B Table 4(A)(1) mapped to Table 6(E)',
      amounts: head8H,
    },
    {
      tableRow: '8H1',
      description: 'IGST credit on Import of Goods availed in Apr–Oct of next FY',
      sourceCalculation: 'Next-FY import IGST claims (u/s 16(4))',
      amounts: head8H1,
    },
    {
      tableRow: '8I',
      description: 'Difference on Import of Goods [= 8G - (8H + 8H1)]',
      sourceCalculation: 'Formula: 8G - (8H + 8H1)',
      amounts: head8I,
      highlight: 'subtotal',
    },
    {
      tableRow: '8J',
      description: 'ITC available but not availed on Import of Goods (out of 8I)',
      sourceCalculation: 'Unclaimed ICEGATE IGST balance (> 0 from 8I)',
      amounts: head8J,
    },
    {
      tableRow: '8K',
      description: 'Total ITC to be lapsed in current FY [= 8E + 8F + 8J]',
      sourceCalculation: 'Formula: 8E + 8F + 8J',
      amounts: head8K,
      highlight: 'total',
    },
  ];

  // Step 1-3 Workflow Checks
  const step2Diff8aVs2b = subtractHeads(head8A, toHeadAmounts(ann2bNet));
  const total2bTax = round2(ann2bNet.igst + ann2bNet.cgst + ann2bNet.sgst);
  const netReversalTax = round2(
    ann4B1.igst + ann4B1.cgst + ann4B1.sgst + ann4B2.igst + ann4B2.cgst + ann4B2.sgst,
  );
  const net2bCdnrHead = toHeadAmounts(ann2bCdnr.sum);
  const reg8aCdnrHead = toHeadAmounts(usable8a?.creditNotes ?? null);
  const cn3bHead = toHeadAmounts(sumAnnualField(months, (m) => m.creditNote3bItc).sum);

  const workflowChecks: Table8WorkflowCheckItem[] = [
    {
      stepGroup: 'step1_extract',
      category: 'Step 1: Datasets Aligned',
      particulars: 'Table 8A Portal Net vs Monthly GSTR-2B Non-RCM vs Books (Tally ITC)',
      status: usable8a || total2bTax > 0 ? 'ok' : 'info',
      igst: head8A.igst,
      cgst: head8A.cgst,
      sgst: head8A.sgst,
      total: head8A.total,
      auditGuidance: `${months.length} FY month(s) aligned; Tally Purchase Net ITC ₹${round2(
        sumAnnualField(months, (m) => m.purchaseTally).sum.igst +
          sumAnnualField(months, (m) => m.purchaseTally).sum.cgst +
          sumAnnualField(months, (m) => m.purchaseTally).sum.sgst -
          (sumAnnualField(months, (m) => m.creditNoteTally).sum.igst +
            sumAnnualField(months, (m) => m.creditNoteTally).sum.cgst +
            sumAnnualField(months, (m) => m.creditNoteTally).sum.sgst),
      ).toLocaleString('en-IN')}.`,
    },
    {
      stepGroup: 'step2_8a_vs_2b',
      category: 'Step 2: 8A vs GSTR-2B Net Gap',
      particulars: 'Portal Table 8A minus Raw Monthly GSTR-2B Non-RCM Net',
      status: Math.abs(step2Diff8aVs2b.total) <= 10 ? 'ok' : 'attention',
      igst: step2Diff8aVs2b.igst,
      cgst: step2Diff8aVs2b.cgst,
      sgst: step2Diff8aVs2b.sgst,
      total: step2Diff8aVs2b.total,
      auditGuidance:
        Math.abs(step2Diff8aVs2b.total) <= 10
          ? 'Table 8A matches GSTR-2B Non-RCM net ITC cleanly.'
          : 'Review Prior-Year Spillover Exclusions, Current-Year Next-FY Spillover Inclusions, and IMS Pending/Rejected invoices.',
    },
    {
      stepGroup: 'step2_8a_vs_2b',
      category: 'Step 2: Prior-Year Spillover Exclusion',
      particulars: 'Prev-FY invoices appearing in Apr–Oct GSTR-2B of current FY (excluded from 8A)',
      status: priorFyIn2bCount > 0 ? 'attention' : 'ok',
      igst: round2(priorFyIn2bBd.igst),
      cgst: round2(priorFyIn2bBd.cgst),
      sgst: round2(priorFyIn2bBd.sgst),
      total: priorFyIn2bTax,
      auditGuidance:
        priorFyIn2bCount > 0
          ? `${priorFyIn2bCount} prior-FY invoice(s) detected in current-FY GSTR-2B (if claimed in current FY 3B, separate into Table 6A1).`
          : 'No prior-FY invoice spillover detected in uploaded GSTR-2B line items.',
    },
    {
      stepGroup: 'step2_8a_vs_2b',
      category: 'Step 2: Current-Year Spillover Inclusion',
      particulars: 'Current-FY invoices reported late in Apr–Oct GSTR-2B of next FY (included in 8A)',
      status: nextFySpilloverCount > 0 ? 'attention' : 'info',
      igst: round2(nextFySpilloverBd.igst),
      cgst: round2(nextFySpilloverBd.cgst),
      sgst: round2(nextFySpilloverBd.sgst),
      total: nextFySpilloverTax,
      auditGuidance:
        nextFySpilloverCount > 0
          ? `${nextFySpilloverCount} next-FY GSTR-2B row(s) detected — verify claim under Table 8C (within Sec 16(4)).`
          : 'Upload Apr–Oct next-FY GSTR-2B exports if suppliers reported FY invoices after March.',
    },
    {
      stepGroup: 'step2_8a_vs_2b',
      category: 'Step 2: Excluded Categories & IMS',
      particulars: 'RCM (6D), Import of Goods (6E/8G), ISD (6G) & IMS Pending/Rejected excluded from 8A',
      status: 'info',
      igst: round2(ann6D.igst + head8G.igst),
      cgst: round2(ann6D.cgst),
      sgst: round2(ann6D.sgst),
      total: round2(ann6D.igst + ann6D.cgst + ann6D.sgst + head8G.total),
      auditGuidance:
        'RCM ITC (Table 6D), Imports (6E/8G), ISD (6G) and Pending/Rejected IMS invoices are excluded from Table 8A by GSTN design.',
    },
    {
      stepGroup: 'step3_8a_vs_3b',
      category: 'Step 3: Composite Key Invoice Matching',
      particulars: 'GSTIN + Normalized Invoice No. + FY Matching (Portal 2B / 8A vs Tally)',
      status: onlyInPortalCount + onlyInTallyCount > 0 ? 'attention' : 'ok',
      igst: 0,
      cgst: 0,
      sgst: 0,
      total: matchedTax,
      auditGuidance: `Matched: ${matchedInvoices} (₹${matchedTax.toLocaleString('en-IN')}) · Only Portal 8A/2B: ${onlyInPortalCount} (₹${onlyInPortalTax.toLocaleString('en-IN')}) · Only Tally: ${onlyInTallyCount} (₹${onlyInTallyTax.toLocaleString('en-IN')}).`,
    },
    {
      stepGroup: 'step3_8a_vs_3b',
      category: 'Step 3: Reclaim & Prior-Year 6A1',
      particulars: 'Rule 37/37A Reclaim in 6H (4D1) & Prior-FY ITC separation in Table 6A1',
      status: reclaim6HHead.total > 0 ? 'attention' : 'ok',
      igst: reclaim6HHead.igst,
      cgst: reclaim6HHead.cgst,
      sgst: reclaim6HHead.sgst,
      total: reclaim6HHead.total,
      auditGuidance:
        reclaim6HHead.total > 0
          ? `₹${reclaim6HHead.total.toLocaleString('en-IN')} reclaimed in 4D(1)/Table 6H (feeds 8B; if original invoice was prior FY, explains negative 8D in Working Paper Item 4).`
          : 'Confirm any prior-FY ITC availed in current FY is isolated in Table 6A1 so Table 8B stays accurate.',
    },
    {
      stepGroup: 'step3_8a_vs_3b',
      category: 'Step 3: Credit Notes (CDNR) & Sec 17(5)',
      particulars: 'Supplier CDNR Netting in 6B/7 & Blocked Credit 4B(1) vs 8F Alignment',
      status: 'info',
      igst: round2(reg8aCdnrHead.total > 0 ? reg8aCdnrHead.igst : net2bCdnrHead.igst),
      cgst: round2(reg8aCdnrHead.total > 0 ? reg8aCdnrHead.cgst : net2bCdnrHead.cgst),
      sgst: round2(reg8aCdnrHead.total > 0 ? reg8aCdnrHead.sgst : net2bCdnrHead.sgst),
      total: round2(reg8aCdnrHead.total > 0 ? reg8aCdnrHead.total : net2bCdnrHead.total),
      auditGuidance: `2B CDNR: ₹${net2bCdnrHead.total.toLocaleString('en-IN')} · 3B CN Adj: ₹${cn3bHead.total.toLocaleString('en-IN')} · 3B 4(B) Reversal (Rules 38/42/43 & 17(5)): ₹${netReversalTax.toLocaleString('en-IN')}.`,
    },
  ];

  const workingPaperBridge: Table8BridgeRow[] = [
    {
      key: 'bridge-8a',
      particulars: 'A. ITC as per Table 8A (Portal Excel)',
      amounts: head8A,
      rowRole: 'base',
      note: 'Table 8A Document Details / System 8A Net',
    },
    {
      key: 'bridge-8b',
      particulars: 'Less: ITC availed in current FY (Table 8B = 6B + 6H)',
      amounts: head8B,
      rowRole: 'less',
      note: 'GSTR-3B 4A(5) + 4D(1) Reclaimed',
    },
    {
      key: 'bridge-8c',
      particulars: 'Less: ITC availed in Apr–Oct of next FY (Table 8C)',
      amounts: head8C,
      rowRole: 'less',
      note: 'Sec 16(4) Next-FY Spillover Claim',
    },
    {
      key: 'bridge-8d',
      particulars: 'B. Net Difference (Table 8D) [= A - (8B + 8C)]',
      amounts: head8D,
      rowRole: 'net_diff',
      note: isReconciledZero ? 'Explained in Breakup below' : 'Review Breakup & Excess/Unmatched ITC',
    },
    {
      key: 'bridge-hdr',
      particulars: 'Breakup of Variance (8D):',
      amounts: { igst: 0, cgst: 0, sgst: 0, cess: 0, total: 0 },
      rowRole: 'section_header',
    },
    {
      key: 'bridge-1',
      particulars: '1. Ineligible ITC u/s 17(5) / Rule 42-43 not availed (Table 8F)',
      amounts: bridgeItem1,
      rowRole: 'breakup_add',
      note: 'Auto from 8A Ineligible rows (excl. POS)',
    },
    {
      key: 'bridge-2',
      particulars: '2. Wrong POS / B2B reflected in 8A but ineligible (Table 8F)',
      amounts: bridgeItem2,
      rowRole: 'breakup_add',
      note: 'Auto from 8A POS-tagged Ineligible rows',
    },
    {
      key: 'bridge-3',
      particulars: '3. Eligible ITC missed / lapsed (Table 8E)',
      amounts: bridgeItem3,
      rowRole: 'breakup_add',
      note: 'Positive residual unclaimed FY ITC',
    },
    {
      key: 'bridge-4',
      particulars: "4. Reclaim of earlier year's reversed ITC included in 6H (Negative variance)",
      amounts: bridgeItem4,
      rowRole: 'breakup_less',
      note: 'Rule 37/37A Reclaim offset against negative 8D',
    },
    {
      key: 'bridge-5',
      particulars: '5. Invoices in transit (Goods received in next FY - Sec 16(2)(b))',
      amounts: bridgeItem5,
      rowRole: 'breakup_add',
      note: 'Manual adjustment if goods received after March 31',
    },
    {
      key: 'bridge-unrec',
      particulars: 'Unreconciled Difference (Must be Zero)',
      amounts: unreconciled,
      rowRole: 'unreconciled',
      note: isReconciledZero
        ? 'BALANCED (₹0.00) — Audit & Notice Defense ready'
        : 'UNRECONCILED VARIANCE — Check Excess 3B Claim vs 8A or Missing Invoices',
    },
  ];

  // CA 8A-to-3B Net ITC Reconciliation Summary (matches Screenshot 1 R9_8A Summary Format)
  const makeCaRow = (
    key: string,
    particulars: string,
    bd: TaxBreakdown,
    rowRole: NonNullable<Table8ReconciliationReport['caSummaryRows']>[number]['rowRole'],
    note?: string,
  ): NonNullable<Table8ReconciliationReport['caSummaryRows']>[number] => {
    const igst = round2(bd.igst);
    const cgst = round2(bd.cgst);
    const sgst = round2(bd.sgst);
    return {
      key,
      particulars,
      taxableValue: round2(bd.taxableValue),
      igst,
      cgst,
      sgst,
      cess: 0,
      total: round2(igst + cgst + sgst),
      rowRole,
      note,
    };
  };

  const gross8aSum = usable8a?.grossB2b ?? (ann2bB2b.hasData ? ann2bB2b.sum : { taxableValue: 0, igst: head8A.igst, cgst: head8A.cgst, sgst: head8A.sgst });
  const rcm8aSum = usable8a?.rcmExcluded ?? emptyBreakdown();
  const afterRcm8a = subtractBreakdowns(gross8aSum, rcm8aSum);
  const amend8aSum = usable8a?.amendedAdjustment ?? emptyBreakdown();
  const afterAmend8a = subtractBreakdowns(afterRcm8a, amend8aSum);
  const cdnr8aSum = usable8a?.creditNotes ?? ann2bCdnr.sum;
  const net8aBd: TaxBreakdown = usable8a
    ? usable8a.netAvailable8a
    : { taxableValue: round2(afterAmend8a.taxableValue - cdnr8aSum.taxableValue), igst: head8A.igst, cgst: head8A.cgst, sgst: head8A.sgst };
  const afterNextFy8c = subtractBreakdowns(net8aBd, nextFySpilloverBd);
  const rev4bBd = addBreakdowns(ann4B1, ann4B2);
  const net3bClaimedBd: TaxBreakdown = {
    taxableValue: round2(afterNextFy8c.taxableValue - rev4bBd.taxableValue),
    igst: round2(ann6B.igst - rev4bBd.igst),
    cgst: round2(ann6B.cgst - rev4bBd.cgst),
    sgst: round2(ann6B.sgst - rev4bBd.sgst),
  };
  const consolidated2bDisplay: TaxBreakdown = {
    taxableValue: afterNextFy8c.taxableValue,
    igst: ann6B.igst > 0 ? ann6B.igst : afterNextFy8c.igst,
    cgst: ann6B.cgst > 0 ? ann6B.cgst : afterNextFy8c.cgst,
    sgst: ann6B.sgst > 0 ? ann6B.sgst : afterNextFy8c.sgst,
  };

  const caSummaryRows: NonNullable<Table8ReconciliationReport['caSummaryRows']> = [
    makeCaRow('ca-gross', 'Total Purchase As per 8A Register (Gross B2B)', gross8aSum, 'gross', usable8a ? '8A B2B Gross Tax Amount columns' : 'GSTR-2B B2B Gross'),
    makeCaRow('ca-less-rcm', 'Less: RCM As per 8A (Supply Attract Reverse Charge = Y)', rcm8aSum, 'less', 'Reported separately in GSTR-9 Table 4G / 6C–6D'),
    makeCaRow('ca-after-rcm', 'Sub-total (Purchase excl. RCM)', afterRcm8a, 'subtotal'),
    makeCaRow('ca-less-amend', 'Less: Amended / Ineligible ITC Adjustment (B2B vs B2BA / 8A Summary)', addBreakdowns(amend8aSum, usable8a?.ineligible ?? emptyBreakdown()), 'less', 'Net effect of superseded B2B rows & B2BA / disallowed rows'),
    makeCaRow('ca-after-amend', 'Sub-total (Adjusted Eligible B2B + B2BA)', afterAmend8a, 'subtotal'),
    makeCaRow('ca-less-cn', 'Less: Credit Note (B2B-CDNR)', cdnr8aSum, 'less', 'Supplier Credit Notes reducing eligible 8A ITC'),
    makeCaRow('ca-net-8a', `Net ITC As per 8A Register FY ${financialYear} (= Portal Table 8A)`, net8aBd, 'net8a', 'Matches GSTR-9 Portal Table 8(A)'),
    makeCaRow('ca-less-8c', 'Less: ITC Claimed in Next FY (Apr–Oct Next FY Spillover = Table 8C)', nextFySpilloverBd, 'less', nextFySpilloverItems.length > 0 ? `${nextFySpilloverItems.length} next-FY GSTR-2B spillover row(s)` : 'FY invoices appearing in Apr–Oct next-FY GSTR-2B'),
    makeCaRow('ca-2b-consol', `Total ITC of GSTR-2B Consolidated / 3B Table 4(A)(5) (= Table 8B)`, consolidated2bDisplay, 'net2b', 'Matches GSTR-9 Portal Table 8(B) when 6B covers current FY'),
    makeCaRow('ca-less-4b', 'Less: ITC Reversed / Unclaimed During Year [GSTR-3B Table 4(B)]', rev4bBd, 'less', 'Rules 38, 42, 43 & Sec 17(5) reversals mapped to Table 7(H1)/(H)'),
    makeCaRow('ca-net-3b', `Net ITC Claimed in GSTR-3B FY ${financialYear} [4(A)(5) - 4(B)]`, net3bClaimedBd, 'net3b', 'Matches Portal Tax Liability & ITC Comparison (3B Considering Reversal)'),
  ];

  return {
    financialYear,
    gstin: taxLiabilitySummary?.gstin,
    coreFormulaRows,
    caSummaryRows,
    nextFySpilloverItems,
    workflowChecks,
    workingPaperBridge,
    isReconciledZero,
    compositeMatchStats: {
      matchedInvoices,
      matchedTax,
      onlyInPortalCount,
      onlyInPortalTax,
      onlyInTallyCount,
      onlyInTallyTax,
      priorFyIn2bCount,
      priorFyIn2bTax,
      nextFySpilloverCount,
      nextFySpilloverTax,
    },
  };
}

export async function runGstExtractionPipeline(inputs: ExtractionInputs): Promise<{
  months: MonthlyGstRecord[];
  variances: VarianceFlag[];
  sources: ParsedSourceInfo[];
  warnings: string[];
  gstr9System: Gstr9SystemSummary | null;
  table8aRegister: Table8aRegisterSummary | null;
  gstr9RecoLines: Gstr9RecoLine[];
  transactionMismatches: TransactionMismatchItem[];
  vendorRecoSummary: VendorRecoSummaryItem[];
  gstr9WorkingRows: Gstr9WorkingRow[];
  gstr9Table9Rows: Gstr9Table9Row[];
  gstr9HsnOutward: HsnSummaryItem[];
  gstr9HsnInward: HsnSummaryItem[];
  taxLiabilitySummary: TaxLiabilityComparisonSummary | null;
  table8Reconciliation: Table8ReconciliationReport;
  drc03Checklist: Drc03ActionItem[];
}> {
  const sources: ParsedSourceInfo[] = [];
  const warnings: string[] = [];
  const fallbackMonth =
    inputs.targetMonthKey && inputs.targetMonthKey !== 'ALL' ? inputs.targetMonthKey : undefined;

  const gstr3bMap = new Map<string, Gstr3bExtraction>();
  const gstr1Map = new Map<string, Gstr1Extraction>();
  const gstr2bMap = new Map<string, TaxBreakdown>();
  const cdnr2bMap = new Map<string, TaxBreakdown>();
  const tallySalesMap = new Map<string, TaxBreakdown>();
  const tallySalesCnMap = new Map<string, TaxBreakdown>();
  const tallyPurchaseMap = new Map<string, TaxBreakdown>();
  const tallyPurchaseDnMap = new Map<string, TaxBreakdown>();
  const portal2bItems: ExtractedInvoiceRow[] = [];
  const tallyPurchaseItems: ExtractedInvoiceRow[] = [];
  const table8aItems: ExtractedInvoiceRow[] = [];
  let table8aRegister: Table8aRegisterSummary | null = null;
  let gstr9System: Gstr9SystemSummary | null = null;
  let taxLiabilitySummary: TaxLiabilityComparisonSummary | null = null;
  const taxCompMap = new Map<string, TaxLiabilityComparisonMonth>();

  const rawHsnOutward: HsnSummaryItem[] = [];
  await Promise.all([
    mapWithConcurrency(inputs.gstr3bFiles, 3, async (file) => {
      const extracted = await extractGstr3bFile(file.buffer, file.fileName, file.mimeType, fallbackMonth);
      if (gstr3bMap.has(extracted.monthKey)) {
        warnings.push(
          `Multiple GSTR-3B files detected for ${extracted.periodLabel} (${extracted.monthKey}). "${file.fileName}" replaced the earlier GSTR-3B entry.`,
        );
      }
      gstr3bMap.set(extracted.monthKey, extracted);
      const gross4a5Tax = round2(extracted.table4a5.igst + extracted.table4a5.cgst + extracted.table4a5.sgst);
      const rev4b1Tax = round2(extracted.table4b1.igst + extracted.table4b1.cgst + extracted.table4b1.sgst);
      const rev4b2Tax = round2(extracted.table4b2.igst + extracted.table4b2.cgst + extracted.table4b2.sgst);
      const totalRev4bTax = round2(rev4b1Tax + rev4b2Tax);
      const net4cTax = round2(gross4a5Tax - totalRev4bTax);
      sources.push({
        fileType: 'gstr3b_pdf',
        fileName: file.fileName,
        detectedMonths: [extracted.monthKey],
        targetSection: 'Sales (Rows 7–18 C–F), ITC 4(A)(5) (Rows 42–53 C–F), 4(B) Reversal & Net 3B ITC, RCM (Rows 77–88)',
        details: `Table 3.1(a) Taxable ₹${extracted.table31a.taxableValue.toLocaleString('en-IN')} · 4(A)(5) ITC ₹${gross4a5Tax.toLocaleString('en-IN')}${totalRev4bTax !== 0 ? ` · 4(B) Reversal ₹${totalRev4bTax.toLocaleString('en-IN')} · Net ITC ₹${net4cTax.toLocaleString('en-IN')}` : ''}`,
      });
    }),
    mapWithConcurrency(inputs.gstr1Files, 3, async (file) => {
      const entries = await extractGstr1File(file.buffer, file.fileName, file.mimeType, fallbackMonth);
      const detectedMonths: string[] = [];
      let totalTaxableSum = 0;
      for (const extracted of entries) {
        if (extracted.hsnItems && extracted.hsnItems.length > 0) {
          rawHsnOutward.push(...extracted.hsnItems);
        }
        const existing = gstr1Map.get(extracted.monthKey);
        gstr1Map.set(
          extracted.monthKey,
          existing
            ? {
                ...existing,
                totalLiabilityOutward: addBreakdowns(
                  existing.totalLiabilityOutward,
                  extracted.totalLiabilityOutward,
                ),
                outwardBreakup:
                  existing.outwardBreakup || extracted.outwardBreakup
                    ? mergeGstr1Breakup(
                        existing.outwardBreakup ?? emptyGstr1Breakup(),
                        extracted.outwardBreakup ?? emptyGstr1Breakup(),
                      )
                    : undefined,
              }
            : extracted,
        );
        detectedMonths.push(extracted.monthKey);
        totalTaxableSum += extracted.totalLiabilityOutward.taxableValue;
      }
      sources.push({
        fileType: 'gstr1_pdf',
        fileName: file.fileName,
        detectedMonths,
        targetSection: 'Sales As per GSTR-1 (Rows 7–18 Cols J–M)',
        details:
          entries.length > 0
            ? `Total Liability Outward ₹${round2(totalTaxableSum).toLocaleString('en-IN')} (${entries.length} month${entries.length === 1 ? '' : 's'})`
            : 'No outward liability figures detected in file',
      });
      if (entries.length === 0) {
        warnings.push(`GSTR-1 "${file.fileName}" did not yield any outward liability rows.`);
      }
    }),
    mapWithConcurrency(inputs.gstr2bFiles, 3, async (file) => {
      const extracted = await extractGstr2bFile(file.buffer, file.fileName, file.mimeType, fallbackMonth);
      for (const [m, val] of extracted.b2bByMonth.entries()) {
        gstr2bMap.set(m, addBreakdowns(gstr2bMap.get(m) ?? emptyBreakdown(), val));
      }
      for (const [m, val] of extracted.cdnrByMonth.entries()) {
        cdnr2bMap.set(m, addBreakdowns(cdnr2bMap.get(m) ?? emptyBreakdown(), val));
      }
      if (extracted.b2bItems) portal2bItems.push(...extracted.b2bItems);
      if (extracted.cdnrItems) portal2bItems.push(...extracted.cdnrItems);
      sources.push({
        fileType: 'gstr2b_excel',
        fileName: file.fileName,
        detectedMonths: extracted.detectedMonths,
        targetSection: 'GSTR-2B Inward & Credit Note (Rows 25–36 Cols C–F & J–M)',
        details: `B2B: ${extracted.b2bRows} row(s) · B2B-CDNR: ${extracted.cdnrRows} row(s)`,
      });
      if (extracted.b2bRows === 0 && extracted.cdnrRows === 0) {
        warnings.push(`GSTR-2B "${file.fileName}" had 0 B2B/CDNR data rows.`);
      }
    }),
    mapWithConcurrency(inputs.tallySalesFiles, 3, async (file) => {
      const extracted = await extractTallyFile(file.buffer, file.fileName, 'sales', file.mimeType);
      for (const [m, val] of extracted.totalsByMonth.entries()) {
        tallySalesMap.set(m, addBreakdowns(tallySalesMap.get(m) ?? emptyBreakdown(), val));
      }
      if (extracted.noteTotalsByMonth) {
        for (const [m, val] of extracted.noteTotalsByMonth.entries()) {
          tallySalesCnMap.set(m, addBreakdowns(tallySalesCnMap.get(m) ?? emptyBreakdown(), val));
        }
      }
      sources.push({
        fileType: 'tally_sales',
        fileName: file.fileName,
        detectedMonths: extracted.detectedMonths,
        targetSection: 'Sales As per Tally (Rows 7–18 Cols Q–T)',
        details: `${extracted.sheetName} · ${extracted.rowCount} voucher row(s) across ${extracted.detectedMonths.length} month(s)${extracted.noteTotalsByMonth?.size ? ' (incl. embedded Credit Notes deducted)' : ''}`,
      });
    }),
    mapWithConcurrency(inputs.tallyPurchaseFiles, 3, async (file) => {
      const extracted = await extractTallyFile(file.buffer, file.fileName, 'purchase', file.mimeType);
      for (const [m, val] of extracted.totalsByMonth.entries()) {
        tallyPurchaseMap.set(m, addBreakdowns(tallyPurchaseMap.get(m) ?? emptyBreakdown(), val));
      }
      if (extracted.noteTotalsByMonth) {
        for (const [m, val] of extracted.noteTotalsByMonth.entries()) {
          tallyPurchaseDnMap.set(m, addBreakdowns(tallyPurchaseDnMap.get(m) ?? emptyBreakdown(), val));
        }
      }
      if (extracted.items) tallyPurchaseItems.push(...extracted.items);
      if (extracted.noteItems) tallyPurchaseItems.push(...extracted.noteItems);
      sources.push({
        fileType: 'tally_purchase',
        fileName: file.fileName,
        detectedMonths: extracted.detectedMonths,
        targetSection: 'Purchase As per Tally (Rows 60–71 Cols C–F)',
        details: `${extracted.sheetName} · ${extracted.rowCount} voucher row(s) across ${extracted.detectedMonths.length} month(s)${extracted.noteTotalsByMonth?.size ? ' (incl. embedded Debit Notes → J–M)' : ''}`,
      });
    }),
    mapWithConcurrency(inputs.tallyCreditNoteFiles ?? [], 3, async (file) => {
      const extracted = await extractTallyFile(file.buffer, file.fileName, 'credit_note', file.mimeType);
      let cnTotalTax = 0;
      for (const [m, val] of extracted.totalsByMonth.entries()) {
        tallySalesCnMap.set(m, addBreakdowns(tallySalesCnMap.get(m) ?? emptyBreakdown(), val));
        cnTotalTax = round2(cnTotalTax + val.igst + val.cgst + val.sgst);
      }
      sources.push({
        fileType: 'tally_credit_note',
        fileName: file.fileName,
        detectedMonths: extracted.detectedMonths,
        targetSection: 'Less from Sales As per Tally (Rows 7–18 Cols Q–T) & Outward Reco',
        details: `${extracted.sheetName} · ${extracted.rowCount} Credit Note row(s) (Tax -₹${cnTotalTax.toLocaleString('en-IN')})`,
      });
    }),
    mapWithConcurrency(inputs.tallyDebitNoteFiles ?? [], 3, async (file) => {
      const extracted = await extractTallyFile(file.buffer, file.fileName, 'debit_note', file.mimeType);
      let dnTotalTax = 0;
      for (const [m, val] of extracted.totalsByMonth.entries()) {
        tallyPurchaseDnMap.set(m, addBreakdowns(tallyPurchaseDnMap.get(m) ?? emptyBreakdown(), val));
        dnTotalTax = round2(dnTotalTax + val.igst + val.cgst + val.sgst);
      }
      if (extracted.items) tallyPurchaseItems.push(...extracted.items);
      sources.push({
        fileType: 'tally_debit_note',
        fileName: file.fileName,
        detectedMonths: extracted.detectedMonths,
        targetSection: 'Credit/Debit Note As per Tally (Rows 60–71 Cols J–M) & Net ITC',
        details: `${extracted.sheetName} · ${extracted.rowCount} Debit Note row(s) (Tax -₹${dnTotalTax.toLocaleString('en-IN')})`,
      });
    }),
    mapWithConcurrency(inputs.table8aFiles ?? [], 2, async (file) => {
      const extracted = await extractTable8aFile(file.buffer, file.fileName, file.mimeType);
      const { items: rowItems, ...summaryOnly } = extracted;
      if (rowItems) table8aItems.push(...rowItems);
      const usable = hasUsableTable8a(summaryOnly);
      if (usable) {
        table8aRegister = table8aRegister ? mergeTable8aRegisters(table8aRegister, summaryOnly) : summaryOnly;
      }
      const netTax = round2(
        extracted.netAvailable8a.igst + extracted.netAvailable8a.cgst + extracted.netAvailable8a.sgst,
      );
      sources.push({
        fileType: 'table8a_register',
        fileName: file.fileName,
        detectedMonths: ['FY 2025-26'],
        targetSection: 'GSTR-9 Filing & 8A Reco (Table 8A Register & Table 8D)',
        details: usable
          ? `${extracted.rowCount} row(s) (${extracted.eligibleRows} eligible, ${extracted.ineligibleRows} ineligible) · Net 8A ITC ₹${netTax.toLocaleString('en-IN')}`
          : `0 invoice rows parsed — automatically fell back to GSTR-9 System 8A / GSTR-2B Net ITC`,
      });
      if (!usable) {
        warnings.push(
          `Table 8A Register "${file.fileName}" yielded 0 ITC rows; Table 8A fell back cleanly to GSTR-9 System 8A / GSTR-2B Net.`,
        );
      }
    }),
    mapWithConcurrency(inputs.gstr9SystemFiles ?? [], 2, async (file) => {
      const extracted = await extractGstr9SystemFile(file.buffer, file.fileName, file.mimeType);
      gstr9System = gstr9System ? mergeGstr9Systems(gstr9System, extracted) : extracted;
      const t6aTax = round2(
        extracted.table6aItc3b.igst + extracted.table6aItc3b.cgst + extracted.table6aItc3b.sgst,
      );
      const t8aTax = round2(
        extracted.table8aAutoItc.igst + extracted.table8aAutoItc.cgst + extracted.table8aAutoItc.sgst,
      );
      sources.push({
        fileType: 'gstr9_system',
        fileName: file.fileName,
        detectedMonths: [`FY ${extracted.financialYear}`],
        targetSection: 'GSTR-9 Filing & 8A Reco (Tables 4, 5, 6A, 8A, 9)',
        details: `Table 4N Taxable ₹${extracted.table4Outward.taxableValue.toLocaleString('en-IN')} · Table 6A ITC ₹${t6aTax.toLocaleString('en-IN')} · Table 8A ₹${t8aTax.toLocaleString('en-IN')}`,
      });
    }),
    mapWithConcurrency(inputs.taxLiabilityFiles ?? [], 2, async (file) => {
      const extracted = await extractTaxLiabilityComparisonFile(file.buffer, file.fileName, file.mimeType);
      taxLiabilitySummary = extracted;
      for (const m of extracted.months) {
        taxCompMap.set(m.monthKey, m);
      }
      const tot3bNetItc = round2(
        extracted.totals.itc3bConsideringReversal.igst +
          extracted.totals.itc3bConsideringReversal.cgst +
          extracted.totals.itc3bConsideringReversal.sgst,
      );
      const totRev = round2(
        extracted.totals.itcReversed4bDerived.igst +
          extracted.totals.itcReversed4bDerived.cgst +
          extracted.totals.itcReversed4bDerived.sgst,
      );
      sources.push({
        fileType: 'tax_liability_comparison',
        fileName: file.fileName,
        detectedMonths: extracted.months.map((m) => m.monthKey),
        targetSection: '12-Month Portal Comparison, Sheet 1 Fallback, Net 3B ITC & GSTR-9 Auto-Fill',
        details: `${extracted.months.length} month(s) (FY ${extracted.financialYear}) · Net 3B ITC ₹${tot3bNetItc.toLocaleString('en-IN')} · 4(B) Reversal ₹${totRev.toLocaleString('en-IN')}`,
      });
    }),
  ]);

  const allDetectedMonths = new Set<string>([
    ...gstr3bMap.keys(),
    ...gstr1Map.keys(),
    ...gstr2bMap.keys(),
    ...cdnr2bMap.keys(),
    ...tallySalesMap.keys(),
    ...tallySalesCnMap.keys(),
    ...tallyPurchaseMap.keys(),
    ...tallyPurchaseDnMap.keys(),
    ...taxCompMap.keys(),
  ]);

  let targetMonths: string[];
  if (inputs.targetMonthKey && inputs.targetMonthKey !== 'ALL') {
    targetMonths = [inputs.targetMonthKey];
  } else {
    targetMonths = Array.from(allDetectedMonths).sort();
  }

  const table8aSummary = table8aRegister as Table8aRegisterSummary | null;
  const targetMonthSet = new Set(targetMonths);
  for (const src of sources) {
    if (src.fileType === 'table8a_register' || src.fileType === 'gstr9_system') {
      src.mappedMonths = [...src.detectedMonths];
      src.excludedMonths = [];
      src.status =
        src.fileType === 'table8a_register' && table8aSummary && table8aSummary.rowCount === 0
          ? 'empty'
          : 'mapped';
      continue;
    }

    const uniqueDetected = Array.from(new Set(src.detectedMonths));
    const mappedMonths = uniqueDetected.filter((m) => targetMonthSet.has(m));
    const excludedMonths = uniqueDetected.filter((m) => !targetMonthSet.has(m));
    src.detectedMonths = uniqueDetected;
    src.mappedMonths = mappedMonths;
    src.excludedMonths = excludedMonths;

    if (uniqueDetected.length === 0) {
      src.status = 'empty';
    } else if (mappedMonths.length === uniqueDetected.length) {
      src.status = 'mapped';
    } else if (mappedMonths.length > 0) {
      src.status = 'partial';
    } else {
      src.status = 'excluded';
      warnings.push(
        `"${src.fileName}" detected ${excludedMonths.join(', ')}, which did not match Target Period Scope (${inputs.targetMonthKey}) and was excluded from the generated report.`,
      );
    }
  }

  const months: MonthlyGstRecord[] = targetMonths.map((monthKey) => {
    const meta = getMonthMeta(monthKey);
    const g3b = gstr3bMap.get(monthKey);
    const g1 = gstr1Map.get(monthKey);
    const g2b = gstr2bMap.get(monthKey);
    const cdnr2b = cdnr2bMap.get(monthKey);
    const tc = taxCompMap.get(monthKey);
    const tSalesGross = tallySalesMap.get(monthKey);
    const tSalesCn = tallySalesCnMap.get(monthKey);
    const tPurchaseGross = tallyPurchaseMap.get(monthKey);
    const tPurchaseDn = tallyPurchaseDnMap.get(monthKey);

    const netSalesTally =
      tSalesGross || tSalesCn
        ? subtractBreakdowns(tSalesGross ?? emptyBreakdown(), tSalesCn ?? emptyBreakdown())
        : null;

    // Fallback to Portal Tax Liability & ITC Comparison sheet when individual monthly files weren't uploaded
    const salesGstr3b = g3b
      ? g3b.table31a
      : tc
        ? addBreakdowns(tc.outward3b, tc.exportSez3b)
        : null;
    const salesGstr1 = g1
      ? g1.totalLiabilityOutward
      : tc
        ? addBreakdowns(tc.outward1, tc.exportSez1)
        : null;
    const inwardGstr2b = g2b
      ? g2b
      : tc
        ? addBreakdowns(tc.itc2bNonRcm, tc.importGoods2b)
        : null;
    const inwardGstr3bItc = g3b ? g3b.table4a5 : tc ? tc.itc3bExclReversal : null;

    const g3bHasRev = Boolean(
      g3b &&
        (g3b.table4b1.igst !== 0 ||
          g3b.table4b1.cgst !== 0 ||
          g3b.table4b1.sgst !== 0 ||
          g3b.table4b2.igst !== 0 ||
          g3b.table4b2.cgst !== 0 ||
          g3b.table4b2.sgst !== 0),
    );
    const itcReversed4b1 = g3bHasRev
      ? g3b!.table4b1
      : tc && (tc.itcReversed4bDerived.igst !== 0 || tc.itcReversed4bDerived.cgst !== 0 || tc.itcReversed4bDerived.sgst !== 0)
        ? tc.itcReversed4bDerived
        : g3b
          ? g3b.table4b1
          : tc
            ? tc.itcReversed4bDerived
            : null;
    const itcReversed4b2 = g3b ? g3b.table4b2 : tc ? emptyBreakdown() : null;

    const totalRevForNet =
      itcReversed4b1 || itcReversed4b2
        ? addBreakdowns(itcReversed4b1 ?? emptyBreakdown(), itcReversed4b2 ?? emptyBreakdown())
        : null;
    const netItc3b =
      inwardGstr3bItc && totalRevForNet
        ? subtractBreakdowns(inwardGstr3bItc, totalRevForNet)
        : tc
          ? tc.itc3bConsideringReversal
          : null;
    if (netItc3b) netItc3b.taxableValue = 0;

    return {
      monthKey,
      monthLabel: meta.monthLabel,
      fyIndex: meta.fyIndex,
      salesGstr3b,
      salesGstr1,
      gstr1Breakup: g1?.outwardBreakup ?? null,
      salesTally: netSalesTally,
      salesCreditNoteTally: tSalesCn ?? (tSalesGross ? emptyBreakdown() : null),
      inwardGstr2b,
      creditNote2b: g2b || cdnr2b ? cdnr2b ?? emptyBreakdown() : tc ? emptyBreakdown() : null,
      inwardGstr3bItc,
      itcReversed4b1,
      itcReversed4b2,
      netItc3b,
      itcReclaimed4d1: g3b?.table4d1 ?? null,
      creditNote3bItc: g3b ? g3b.creditNoteItc : null,
      purchaseTally: tPurchaseGross ?? (tPurchaseDn ? emptyBreakdown() : null),
      creditNoteTally: tPurchaseDn ?? (tPurchaseGross ? emptyBreakdown() : null),
      rcmDeclared3b: g3b ? g3b.table31d : tc ? tc.rcm3b : null,
      rcmClaimed3b: g3b ? g3b.table4a3 : tc ? tc.rcmItcClaimed3b : null,
      taxPayment3b: g3b?.taxPayment3b ?? null,
    };
  });

  const variances: VarianceFlag[] = [];
  for (const m of months) {
    const net2b =
      m.inwardGstr2b || m.creditNote2b
        ? subtractBreakdowns(m.inwardGstr2b ?? emptyBreakdown(), m.creditNote2b ?? emptyBreakdown())
        : null;
    const netTallyPurchase =
      m.purchaseTally || m.creditNoteTally
        ? subtractBreakdowns(m.purchaseTally ?? emptyBreakdown(), m.creditNoteTally ?? emptyBreakdown())
        : null;
    const hasMonthRev =
      Boolean(m.itcReversed4b1 && (m.itcReversed4b1.igst || m.itcReversed4b1.cgst || m.itcReversed4b1.sgst)) ||
      Boolean(m.itcReversed4b2 && (m.itcReversed4b2.igst || m.itcReversed4b2.cgst || m.itcReversed4b2.sgst));
    const checks = [
      buildVariance(m.monthKey, m.monthLabel, 'Sales (GSTR-1 vs GSTR-3B)', m.salesGstr1, m.salesGstr3b, true),
      buildVariance(m.monthKey, m.monthLabel, 'Sales (GSTR-1 vs Tally)', m.salesGstr1, m.salesTally, true),
      buildVariance(m.monthKey, m.monthLabel, 'Sales (GSTR-3B vs Tally)', m.salesGstr3b, m.salesTally, true),
      buildVariance(m.monthKey, m.monthLabel, 'ITC (GSTR-2B vs GSTR-3B)', net2b, m.inwardGstr3bItc, false),
      ...(hasMonthRev && m.netItc3b
        ? [buildVariance(m.monthKey, m.monthLabel, 'ITC Net (GSTR-2B vs 3B Net after 4B)', net2b, m.netItc3b, false)]
        : []),
      buildVariance(m.monthKey, m.monthLabel, 'Purchase Tax (GSTR-2B vs Tally)', net2b, netTallyPurchase, true),
      buildVariance(m.monthKey, m.monthLabel, 'Purchase Tax (GSTR-3B vs Tally)', m.inwardGstr3bItc, netTallyPurchase, false),
      buildVariance(m.monthKey, m.monthLabel, 'RCM (Declared vs Claimed)', m.rcmDeclared3b, m.rcmClaimed3b, false),
    ];
    for (const c of checks) {
      if (c) variances.push(c);
    }
  }

  const gstr9RecoLines = buildGstr9RecoLines(months, gstr9System, table8aRegister);
  const transactionMismatches = buildTransactionMismatches(
    tallyPurchaseItems,
    portal2bItems,
    table8aItems,
    targetMonthSet,
  );
  const vendorRecoSummary = buildVendorRecoSummary(transactionMismatches);
  const gstr9HsnOutward = aggregateHsnSummary(rawHsnOutward);
  const gstr9HsnInward: HsnSummaryItem[] = [];
  const gstr9Table9Rows = buildGstr9Table9Rows(months, gstr9System);
  const gstr9WorkingRows = buildGstr9WorkingRows(
    months,
    gstr9System,
    table8aRegister,
    gstr9HsnOutward,
    gstr9Table9Rows,
    taxLiabilitySummary,
  );
  const table8Reconciliation = buildTable8ReconciliationReport(
    months,
    gstr9System,
    table8aRegister,
    taxLiabilitySummary,
    transactionMismatches,
    portal2bItems,
    table8aItems,
  );
  const drc03Checklist = buildDrc03Checklist(
    months,
    gstr9System,
    table8aRegister,
    transactionMismatches,
    taxLiabilitySummary,
  );

  return {
    months,
    variances,
    sources,
    warnings,
    gstr9System,
    table8aRegister,
    gstr9RecoLines,
    transactionMismatches,
    vendorRecoSummary,
    gstr9WorkingRows,
    gstr9Table9Rows,
    gstr9HsnOutward,
    gstr9HsnInward,
    taxLiabilitySummary,
    table8Reconciliation,
    drc03Checklist,
  };
}
