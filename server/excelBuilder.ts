import ExcelJS from 'exceljs';
import XLSX from 'xlsx';
import type {
  Drc03ActionItem,
  Gstr9RecoLine,
  Gstr9SystemSummary,
  Gstr9Table9Row,
  Gstr9WorkingRow,
  HsnSummaryItem,
  MonthlyGstRecord,
  Table8aRegisterSummary,
  Table8ReconciliationReport,
  TaxBreakdown,
  TaxLiabilityComparisonSummary,
  TransactionMismatchItem,
  VarianceFlag,
  VendorRecoSummaryItem,
} from '../src/types/gst.ts';
import { FY_2025_26_MONTHS } from '../src/types/gst.ts';
import { normalizeMonthKey } from './gstExtractor.ts';

const TARGET_SHEET_NAME = 'Compairion Sheet -2025-26';

interface SectionBlock {
  startRow: number; // 1-indexed Excel row for April 2025
  endRow: number; // 1-indexed Excel row for March 2026
}

const SECTION_ROWS: Record<string, SectionBlock> = {
  sales: { startRow: 7, endRow: 18 },
  gstr2b: { startRow: 25, endRow: 36 },
  gstr3bItc: { startRow: 42, endRow: 53 },
  tallyPurchase: { startRow: 60, endRow: 71 },
  rcm: { startRow: 77, endRow: 88 },
};

function isFormulaCell(cell: ExcelJS.Cell): boolean {
  return (
    cell.type === ExcelJS.ValueType.Formula ||
    Boolean(cell.formula) ||
    (typeof cell.value === 'object' && cell.value !== null && 'formula' in cell.value)
  );
}

function writeTaxBlockSafe(
  sheet: ExcelJS.Worksheet,
  rowNum: number,
  cols: [string, string, string, string],
  data: TaxBreakdown | null,
  warnings: string[],
): void {
  if (!data) return;
  const values = [data.taxableValue, data.igst, data.cgst, data.sgst];
  cols.forEach((colLetter, idx) => {
    const cell = sheet.getCell(`${colLetter}${rowNum}`);
    if (isFormulaCell(cell)) {
      warnings.push(
        `Preserved existing formula at ${colLetter}${rowNum} (skipped overwrite as required by Rule 1).`,
      );
      return;
    }
    cell.value = Math.round((values[idx] || 0) * 100) / 100;
    if (!cell.numFmt) {
      cell.numFmt = '#,##0.00';
    }
  });
}

function extractCellScalar(raw: ExcelJS.CellValue): unknown {
  if (raw === null || raw === undefined) return '';
  if (raw instanceof Date || typeof raw === 'string' || typeof raw === 'number') return raw;
  if (typeof raw === 'object') {
    if ('result' in raw && raw.result !== undefined) return extractCellScalar(raw.result as ExcelJS.CellValue);
    if ('text' in raw && typeof raw.text === 'string') return raw.text;
    if ('richText' in raw && Array.isArray(raw.richText)) {
      return raw.richText.map((part) => part.text || '').join('');
    }
  }
  return String(raw);
}

function resolveRowInBlock(
  sheet: ExcelJS.Worksheet,
  block: SectionBlock,
  monthKey: string,
  fyIndex: number,
): number | null {
  const fyHint = { startYear: 2025, endYear: 2026 };
  const rowMatchesMonth = (r: number) => {
    for (const col of ['B', 'A', 'I', 'P']) {
      const val = extractCellScalar(sheet.getCell(`${col}${r}`).value);
      if (normalizeMonthKey(val, fyHint) === monthKey) {
        return true;
      }
    }
    return false;
  };

  // First scan inside the exact section block for matching Month YYYY
  for (let r = block.startRow; r <= block.endRow; r++) {
    if (rowMatchesMonth(r)) {
      return r;
    }
  }
  // Secondary scan ±2 rows in case the template has minor header offset
  const minR = Math.max(1, block.startRow - 2);
  const maxR = block.endRow + 2;
  for (let r = minR; r <= maxR; r++) {
    if (rowMatchesMonth(r)) {
      return r;
    }
  }
  // Fallback to exact FY 2025-26 index offset (April 2025 = startRow + 0 .. March 2026 = startRow + 11)
  if (fyIndex >= 0 && fyIndex <= block.endRow - block.startRow) {
    return block.startRow + fyIndex;
  }
  return null;
}

function styleHeaderCell(cell: ExcelJS.Cell, fillHex: string, fontColor = 'FFFFFFFF'): void {
  cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: fontColor } };
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fillHex } };
  cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  cell.border = {
    top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  };
}

function styleDataCell(cell: ExcelJS.Cell, isNum = true, bold = false, bgHex?: string): void {
  cell.font = { name: 'Calibri', size: 10, bold, color: { argb: 'FF0F172A' } };
  if (bgHex) {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgHex } };
  }
  cell.alignment = { vertical: 'middle', horizontal: isNum ? 'right' : 'left' };
  if (isNum) {
    cell.numFmt = '#,##0.00';
  }
  cell.border = {
    top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
  };
}

function buildSectionScaffold(
  sheet: ExcelJS.Worksheet,
  titleRow: number,
  leftTitle: string,
  midTitle: string,
  rightTitle: string | null,
  startRow: number,
  firstColHeader = 'Taxable Value',
): void {
  sheet.mergeCells(`B${titleRow}:G${titleRow}`);
  sheet.getCell(`B${titleRow}`).value = leftTitle;
  styleHeaderCell(sheet.getCell(`B${titleRow}`), 'FF1E293B');

  sheet.mergeCells(`I${titleRow}:N${titleRow}`);
  sheet.getCell(`I${titleRow}`).value = midTitle;
  styleHeaderCell(sheet.getCell(`I${titleRow}`), 'FF1E293B');

  if (rightTitle) {
    sheet.mergeCells(`P${titleRow}:U${titleRow}`);
    sheet.getCell(`P${titleRow}`).value = rightTitle;
    styleHeaderCell(sheet.getCell(`P${titleRow}`), 'FF1E293B');
  }

  const hdrRow = titleRow + 1;
  const setHeaders = (cols: string[], labels: string[]) => {
    cols.forEach((col, i) => {
      const cell = sheet.getCell(`${col}${hdrRow}`);
      cell.value = labels[i];
      styleHeaderCell(cell, 'FF334155');
    });
  };

  setHeaders(['B', 'C', 'D', 'E', 'F', 'G'], ['Month', firstColHeader, 'IGST', 'CGST', 'SGST', 'TOTAL']);
  setHeaders(['I', 'J', 'K', 'L', 'M', 'N'], ['Month', firstColHeader, 'IGST', 'CGST', 'SGST', 'TOTAL']);
  if (rightTitle) {
    setHeaders(['P', 'Q', 'R', 'S', 'T', 'U'], ['Month', firstColHeader, 'IGST', 'CGST', 'SGST', 'TOTAL']);
  }

  FY_2025_26_MONTHS.forEach((m, idx) => {
    const r = startRow + idx;
    sheet.getCell(`B${r}`).value = m.monthLabel;
    styleDataCell(sheet.getCell(`B${r}`), false);
    ['C', 'D', 'E', 'F'].forEach((col) => {
      sheet.getCell(`${col}${r}`).value = 0;
      styleDataCell(sheet.getCell(`${col}${r}`), true);
    });
    sheet.getCell(`G${r}`).value = { formula: `SUM(C${r}:F${r})` };
    styleDataCell(sheet.getCell(`G${r}`), true, true, 'FFF1F5F9');

    sheet.getCell(`I${r}`).value = m.monthLabel;
    styleDataCell(sheet.getCell(`I${r}`), false);
    ['J', 'K', 'L', 'M'].forEach((col) => {
      sheet.getCell(`${col}${r}`).value = 0;
      styleDataCell(sheet.getCell(`${col}${r}`), true);
    });
    sheet.getCell(`N${r}`).value = { formula: `SUM(J${r}:M${r})` };
    styleDataCell(sheet.getCell(`N${r}`), true, true, 'FFF1F5F9');

    if (rightTitle) {
      sheet.getCell(`P${r}`).value = m.monthLabel;
      styleDataCell(sheet.getCell(`P${r}`), false);
      ['Q', 'R', 'S', 'T'].forEach((col) => {
        sheet.getCell(`${col}${r}`).value = 0;
        styleDataCell(sheet.getCell(`${col}${r}`), true);
      });
      sheet.getCell(`U${r}`).value = { formula: `SUM(Q${r}:T${r})` };
      styleDataCell(sheet.getCell(`U${r}`), true, true, 'FFF1F5F9');
    }
  });

  const totRow = startRow + 12;
  const endRow = startRow + 11;
  sheet.getCell(`B${totRow}`).value = 'TOTAL';
  styleDataCell(sheet.getCell(`B${totRow}`), false, true, 'FFE2E8F0');
  ['C', 'D', 'E', 'F', 'G'].forEach((col) => {
    sheet.getCell(`${col}${totRow}`).value = { formula: `SUM(${col}${startRow}:${col}${endRow})` };
    styleDataCell(sheet.getCell(`${col}${totRow}`), true, true, 'FFE2E8F0');
  });

  sheet.getCell(`I${totRow}`).value = 'TOTAL';
  styleDataCell(sheet.getCell(`I${totRow}`), false, true, 'FFE2E8F0');
  ['J', 'K', 'L', 'M', 'N'].forEach((col) => {
    sheet.getCell(`${col}${totRow}`).value = { formula: `SUM(${col}${startRow}:${col}${endRow})` };
    styleDataCell(sheet.getCell(`${col}${totRow}`), true, true, 'FFE2E8F0');
  });

  if (rightTitle) {
    sheet.getCell(`P${totRow}`).value = 'TOTAL';
    styleDataCell(sheet.getCell(`P${totRow}`), false, true, 'FFE2E8F0');
    ['Q', 'R', 'S', 'T', 'U'].forEach((col) => {
      sheet.getCell(`${col}${totRow}`).value = { formula: `SUM(${col}${startRow}:${col}${endRow})` };
      styleDataCell(sheet.getCell(`${col}${totRow}`), true, true, 'FFE2E8F0');
    });
  }
}

export async function createBlankComparisonTemplateBuffer(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet(TARGET_SHEET_NAME);

  sheet.mergeCells('B2:U2');
  sheet.getCell('B2').value = 'GST & TALLY RECONCILIATION COMPARISON SHEET — FY 2025-26';
  styleHeaderCell(sheet.getCell('B2'), 'FF0F172A');
  sheet.getRow(2).height = 28;

  buildSectionScaffold(
    sheet,
    5,
    'Sales As per GSTR-3B (Table 3.1(a))',
    'Sales As per GSTR-1 (Outward Liability)',
    'Sales As per Tally (Sales Register)',
    7,
  );
  buildSectionScaffold(
    sheet,
    23,
    'GSTR-2B Inward Supply (B2B)',
    'Credit Note As per 2B Portal (B2B-CDNR)',
    null,
    25,
  );
  buildSectionScaffold(
    sheet,
    40,
    'GSTR-3B Inward Supply ITC (Table 4(A)(5))',
    'Credit Note As per 3B Portal ITC',
    null,
    42,
    'Turnover',
  );
  buildSectionScaffold(
    sheet,
    58,
    'Purchase As per Tally (Purchase Register)',
    'Credit Note As per Tally',
    null,
    60,
  );
  buildSectionScaffold(
    sheet,
    75,
    'RCM Declared in GSTR-3B (Table 3.1(d))',
    'RCM Claimed in GSTR-3B (Table 4(A)(3))',
    null,
    77,
  );

  const widths: Record<string, number> = {
    A: 4,
    B: 15,
    C: 15,
    D: 13,
    E: 13,
    F: 13,
    G: 15,
    H: 4,
    I: 15,
    J: 15,
    K: 13,
    L: 13,
    M: 13,
    N: 15,
    O: 4,
    P: 15,
    Q: 15,
    R: 13,
    S: 13,
    T: 13,
    U: 15,
  };
  Object.entries(widths).forEach(([col, w]) => {
    sheet.getColumn(col).width = w;
  });

  const arrayBuffer = await wb.xlsx.writeBuffer();
  return Buffer.from(arrayBuffer);
}

export interface Gstr9WorkbookPayload {
  gstr9System?: Gstr9SystemSummary | null;
  table8aRegister?: Table8aRegisterSummary | null;
  gstr9RecoLines?: Gstr9RecoLine[];
  variances?: VarianceFlag[];
  transactionMismatches?: TransactionMismatchItem[];
  vendorRecoSummary?: VendorRecoSummaryItem[];
  gstr9WorkingRows?: Gstr9WorkingRow[];
  gstr9Table9Rows?: Gstr9Table9Row[];
  gstr9HsnOutward?: HsnSummaryItem[];
  taxLiabilitySummary?: TaxLiabilityComparisonSummary | null;
  table8Reconciliation?: Table8ReconciliationReport | null;
  drc03Checklist?: Drc03ActionItem[];
}

const GSTR9_SHEET_NAME = 'GSTR-9 Filing & 8A Reco';
const VARIANCE_SHEET_NAME = 'Variance & Grand Totals';
const TRANSACTION_SHEET_NAME = 'Transaction Mismatch Report';
const WORKING_SHEET_NAME = 'GSTR-9 Working (Tables 4-19)';
const TABLE8_SHEET_NAME = 'Table 8 Reco & Bridge';
const OUTWARD_SHEET_NAME = 'Outward Sales Reco';
const ITC_RCM_SHEET_NAME = 'ITC & RCM Reco';
const REVERSAL_SHEET_NAME = 'ITC Reversal & Net 3B ITC';
const PORTAL_COMP_SHEET_NAME = 'Portal Liability vs 3B-2B';
const VENDOR_SHEET_NAME = 'Vendor-Wise ITC & 8A Reco';
const DRC03_SHEET_NAME = 'DRC-03 & Filing Checklist';

function round2(n: number): number {
  return Math.round((n || 0) * 100) / 100;
}

function readNumericCell(cell: ExcelJS.Cell): number {
  const v = cell.value;
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  if (typeof v === 'object' && v !== null && 'result' in v && typeof v.result === 'number') {
    return Number.isFinite(v.result) ? v.result : 0;
  }
  if (typeof v === 'string') {
    const parsed = Number.parseFloat(v.replace(/,/g, '').trim());
    return Number.isFinite(parsed) ? parsed : 0;
  }
  return 0;
}

function setFormulaWithResult(cell: ExcelJS.Cell, formula: string, result: number): void {
  cell.value = { formula, result: round2(result) };
  if (!cell.numFmt) {
    cell.numFmt = '#,##0.00';
  }
}

function refreshComparisonSheetFormulaCaches(sheet: ExcelJS.Worksheet): void {
  const blocks: Array<{ startRow: number; endRow: number; totRow: number; hasRight: boolean }> = [
    { startRow: 7, endRow: 18, totRow: 19, hasRight: true },
    { startRow: 25, endRow: 36, totRow: 37, hasRight: false },
    { startRow: 42, endRow: 53, totRow: 54, hasRight: false },
    { startRow: 60, endRow: 71, totRow: 72, hasRight: false },
    { startRow: 77, endRow: 88, totRow: 89, hasRight: false },
  ];

  for (const b of blocks) {
    const groups: Array<{ dataCols: string[]; totCol: string }> = [
      { dataCols: ['C', 'D', 'E', 'F'], totCol: 'G' },
      { dataCols: ['J', 'K', 'L', 'M'], totCol: 'N' },
      ...(b.hasRight ? [{ dataCols: ['Q', 'R', 'S', 'T'], totCol: 'U' }] : []),
    ];

    for (let r = b.startRow; r <= b.endRow; r++) {
      for (const g of groups) {
        const totCell = sheet.getCell(`${g.totCol}${r}`);
        if (isFormulaCell(totCell)) {
          const rowSum = round2(
            g.dataCols.reduce((acc, col) => acc + readNumericCell(sheet.getCell(`${col}${r}`)), 0),
          );
          totCell.value = { formula: totCell.formula || `SUM(${g.dataCols[0]}${r}:${g.dataCols[3]}${r})`, result: rowSum };
        }
      }
    }

    for (const g of groups) {
      for (const col of [...g.dataCols, g.totCol]) {
        const sumCell = sheet.getCell(`${col}${b.totRow}`);
        if (isFormulaCell(sumCell)) {
          let colSum = 0;
          for (let r = b.startRow; r <= b.endRow; r++) {
            colSum += readNumericCell(sheet.getCell(`${col}${r}`));
          }
          sumCell.value = {
            formula: sumCell.formula || `SUM(${col}${b.startRow}:${col}${b.endRow})`,
            result: round2(colSum),
          };
        }
      }
    }
  }
}

function isRangeEmptyBelowRow90(sheet: ExcelJS.Worksheet): boolean {
  for (let r = 91; r <= 118; r++) {
    for (const col of ['B', 'C', 'D', 'E', 'F', 'G', 'I', 'J', 'K', 'L', 'M', 'N']) {
      const val = sheet.getCell(`${col}${r}`).value;
      if (val !== null && val !== undefined && String(val).trim() !== '') {
        return false;
      }
    }
  }
  return true;
}

function findFirstEmptyBlockRow(sheet: ExcelJS.Worksheet, minStartRow: number): number {
  let lastNonEmpty = minStartRow - 1;
  const maxCheck = Math.max(sheet.rowCount || 0, minStartRow + 40);
  const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'I', 'J', 'K', 'L', 'M', 'N', 'P', 'Q', 'R', 'S', 'T', 'U'];
  for (let r = minStartRow; r <= maxCheck; r++) {
    for (const col of cols) {
      const val = sheet.getCell(`${col}${r}`).value;
      if (val !== null && val !== undefined && String(val).trim() !== '') {
        lastNonEmpty = r;
        break;
      }
    }
  }
  return lastNonEmpty + 2;
}

function appendItcReversalBlockToComparisonSheet(
  sheet: ExcelJS.Worksheet,
  months: MonthlyGstRecord[],
): void {
  const startBlock = findFirstEmptyBlockRow(sheet, 92);
  const titleRow = startBlock;
  const hdrRow = startBlock + 1;
  const dataStart = startBlock + 2;
  const totRow = dataStart + FY_2025_26_MONTHS.length;

  sheet.mergeCells(`B${titleRow}:G${titleRow}`);
  sheet.getCell(`B${titleRow}`).value = 'ITC Reversed 4(B)(1): Rules 38, 42, 43 & Sec 17(5)';
  styleHeaderCell(sheet.getCell(`B${titleRow}`), 'FF1E293B');

  sheet.mergeCells(`I${titleRow}:N${titleRow}`);
  sheet.getCell(`I${titleRow}`).value = 'ITC Reversed 4(B)(2): Others';
  styleHeaderCell(sheet.getCell(`I${titleRow}`), 'FF1E293B');

  sheet.mergeCells(`P${titleRow}:U${titleRow}`);
  sheet.getCell(`P${titleRow}`).value = 'Net-Off GSTR-3B ITC Available [4(A)(5) minus 4(B)]';
  styleHeaderCell(sheet.getCell(`P${titleRow}`), 'FF065F46');

  const setHdr = (cols: string[], labels: string[], bg = 'FF334155') => {
    cols.forEach((col, i) => {
      sheet.getCell(`${col}${hdrRow}`).value = labels[i];
      styleHeaderCell(sheet.getCell(`${col}${hdrRow}`), bg);
    });
  };
  setHdr(['B', 'C', 'D', 'E', 'F', 'G'], ['Month', 'Turnover', 'IGST', 'CGST', 'SGST', 'TOTAL']);
  setHdr(['I', 'J', 'K', 'L', 'M', 'N'], ['Month', 'Turnover', 'IGST', 'CGST', 'SGST', 'TOTAL']);
  setHdr(['P', 'Q', 'R', 'S', 'T', 'U'], ['Month', 'Turnover', 'IGST', 'CGST', 'SGST', 'NET TOTAL'], 'FF065F46');

  const byMonthKey = new Map<string, MonthlyGstRecord>();
  months.forEach((m) => byMonthKey.set(m.monthKey, m));

  const colSums = { d: 0, e: 0, f: 0, k: 0, l: 0, m: 0, r: 0, s: 0, t: 0 };

  FY_2025_26_MONTHS.forEach((meta, idx) => {
    const r = dataStart + idx;
    const rec = byMonthKey.get(meta.monthKey);
    const gross = rec?.inwardGstr3bItc ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
    const r4b1 = rec?.itcReversed4b1 ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
    const r4b2 = rec?.itcReversed4b2 ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
    const netI = round2(gross.igst - r4b1.igst - r4b2.igst);
    const netC = round2(gross.cgst - r4b1.cgst - r4b2.cgst);
    const netS = round2(gross.sgst - r4b1.sgst - r4b2.sgst);
    const netTot = round2(netI + netC + netS);
    const r4b1Tot = round2(r4b1.igst + r4b1.cgst + r4b1.sgst);
    const r4b2Tot = round2(r4b2.igst + r4b2.cgst + r4b2.sgst);
    const grossRow = resolveRowInBlock(sheet, SECTION_ROWS.gstr3bItc, meta.monthKey, meta.fyIndex) ?? 42 + idx;

    // Left: 4(B)(1)
    sheet.getCell(`B${r}`).value = meta.monthLabel;
    styleDataCell(sheet.getCell(`B${r}`), false);
    sheet.getCell(`C${r}`).value = 0;
    styleDataCell(sheet.getCell(`C${r}`), true);
    sheet.getCell(`D${r}`).value = round2(r4b1.igst);
    styleDataCell(sheet.getCell(`D${r}`), true);
    sheet.getCell(`E${r}`).value = round2(r4b1.cgst);
    styleDataCell(sheet.getCell(`E${r}`), true);
    sheet.getCell(`F${r}`).value = round2(r4b1.sgst);
    styleDataCell(sheet.getCell(`F${r}`), true);
    setFormulaWithResult(sheet.getCell(`G${r}`), `SUM(C${r}:F${r})`, r4b1Tot);
    styleDataCell(sheet.getCell(`G${r}`), true, true, 'FFFFF1F2');

    // Middle: 4(B)(2)
    sheet.getCell(`I${r}`).value = meta.monthLabel;
    styleDataCell(sheet.getCell(`I${r}`), false);
    sheet.getCell(`J${r}`).value = 0;
    styleDataCell(sheet.getCell(`J${r}`), true);
    sheet.getCell(`K${r}`).value = round2(r4b2.igst);
    styleDataCell(sheet.getCell(`K${r}`), true);
    sheet.getCell(`L${r}`).value = round2(r4b2.cgst);
    styleDataCell(sheet.getCell(`L${r}`), true);
    sheet.getCell(`M${r}`).value = round2(r4b2.sgst);
    styleDataCell(sheet.getCell(`M${r}`), true);
    setFormulaWithResult(sheet.getCell(`N${r}`), `SUM(J${r}:M${r})`, r4b2Tot);
    styleDataCell(sheet.getCell(`N${r}`), true, true, 'FFF1F5F9');

    // Right: Net-Off GSTR-3B ITC = 4(A)(5) - (4(B)(1) + 4(B)(2))
    sheet.getCell(`P${r}`).value = meta.monthLabel;
    styleDataCell(sheet.getCell(`P${r}`), false, false, 'FFECFDF5');
    sheet.getCell(`Q${r}`).value = 0;
    styleDataCell(sheet.getCell(`Q${r}`), true, false, 'FFECFDF5');
    setFormulaWithResult(sheet.getCell(`R${r}`), `D${grossRow}-D${r}-K${r}`, netI);
    styleDataCell(sheet.getCell(`R${r}`), true, false, 'FFECFDF5');
    setFormulaWithResult(sheet.getCell(`S${r}`), `E${grossRow}-E${r}-L${r}`, netC);
    styleDataCell(sheet.getCell(`S${r}`), true, false, 'FFECFDF5');
    setFormulaWithResult(sheet.getCell(`T${r}`), `F${grossRow}-F${r}-M${r}`, netS);
    styleDataCell(sheet.getCell(`T${r}`), true, false, 'FFECFDF5');
    setFormulaWithResult(sheet.getCell(`U${r}`), `SUM(Q${r}:T${r})`, netTot);
    styleDataCell(sheet.getCell(`U${r}`), true, true, 'FFD1FAE5');

    colSums.d = round2(colSums.d + r4b1.igst);
    colSums.e = round2(colSums.e + r4b1.cgst);
    colSums.f = round2(colSums.f + r4b1.sgst);
    colSums.k = round2(colSums.k + r4b2.igst);
    colSums.l = round2(colSums.l + r4b2.cgst);
    colSums.m = round2(colSums.m + r4b2.sgst);
    colSums.r = round2(colSums.r + netI);
    colSums.s = round2(colSums.s + netC);
    colSums.t = round2(colSums.t + netS);
  });

  const lastData = totRow - 1;
  const setTotBlock = (
    labelCol: string,
    cols: string[],
    vals: number[],
    bg: string,
  ) => {
    sheet.getCell(`${labelCol}${totRow}`).value = 'TOTAL';
    styleDataCell(sheet.getCell(`${labelCol}${totRow}`), false, true, bg);
    cols.forEach((col, i) => {
      setFormulaWithResult(sheet.getCell(`${col}${totRow}`), `SUM(${col}${dataStart}:${col}${lastData})`, vals[i]);
      styleDataCell(sheet.getCell(`${col}${totRow}`), true, true, bg);
    });
  };

  setTotBlock('B', ['C', 'D', 'E', 'F', 'G'], [0, colSums.d, colSums.e, colSums.f, round2(colSums.d + colSums.e + colSums.f)], 'FFE2E8F0');
  setTotBlock('I', ['J', 'K', 'L', 'M', 'N'], [0, colSums.k, colSums.l, colSums.m, round2(colSums.k + colSums.l + colSums.m)], 'FFE2E8F0');
  setTotBlock('P', ['Q', 'R', 'S', 'T', 'U'], [0, colSums.r, colSums.s, colSums.t, round2(colSums.r + colSums.s + colSums.t)], 'FFD1FAE5');
}

function appendDifferenceAndGrandTotalBlock(sheet: ExcelJS.Worksheet, months: MonthlyGstRecord[]): void {
  if (!isRangeEmptyBelowRow90(sheet)) {
    return;
  }

  sheet.mergeCells('B92:G92');
  sheet.getCell('B92').value = 'GRAND TOTALS & RECONCILIATION DIFFERENCES (FY 2025-26)';
  styleHeaderCell(sheet.getCell('B92'), 'FF0F172A');

  const hdrs = ['Particulars / Reconciliation Comparison', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'TOTAL'];
  ['B', 'C', 'D', 'E', 'F', 'G'].forEach((col, i) => {
    sheet.getCell(`${col}93`).value = hdrs[i];
    styleHeaderCell(sheet.getCell(`${col}93`), 'FF334155');
  });

  const sumVal = (col: string, row: number) => readNumericCell(sheet.getCell(`${col}${row}`));
  const revSum = months.reduce(
    (acc, m) => {
      acc.igst = round2(acc.igst + (m.itcReversed4b1?.igst ?? 0) + (m.itcReversed4b2?.igst ?? 0));
      acc.cgst = round2(acc.cgst + (m.itcReversed4b1?.cgst ?? 0) + (m.itcReversed4b2?.cgst ?? 0));
      acc.sgst = round2(acc.sgst + (m.itcReversed4b1?.sgst ?? 0) + (m.itcReversed4b2?.sgst ?? 0));
      return acc;
    },
    { igst: 0, cgst: 0, sgst: 0 },
  );
  const net3bIgst = round2(sumVal('D', 54) - revSum.igst);
  const net3bCgst = round2(sumVal('E', 54) - revSum.cgst);
  const net3bSgst = round2(sumVal('F', 54) - revSum.sgst);

  const rows: Array<{
    label: string;
    isDiff?: boolean;
    bg?: string;
    cols: Record<'C' | 'D' | 'E' | 'F', { formula: string; result: number; isLiteral?: boolean }>;
  }> = [
    {
      label: 'Grand Total: Sales As per GSTR-3B (3.1a)',
      cols: {
        C: { formula: 'C19', result: sumVal('C', 19) },
        D: { formula: 'D19', result: sumVal('D', 19) },
        E: { formula: 'E19', result: sumVal('E', 19) },
        F: { formula: 'F19', result: sumVal('F', 19) },
      },
    },
    {
      label: 'Grand Total: Sales As per GSTR-1',
      cols: {
        C: { formula: 'J19', result: sumVal('J', 19) },
        D: { formula: 'K19', result: sumVal('K', 19) },
        E: { formula: 'L19', result: sumVal('L', 19) },
        F: { formula: 'M19', result: sumVal('M', 19) },
      },
    },
    {
      label: 'Grand Total: Sales As per Tally',
      cols: {
        C: { formula: 'Q19', result: sumVal('Q', 19) },
        D: { formula: 'R19', result: sumVal('R', 19) },
        E: { formula: 'S19', result: sumVal('S', 19) },
        F: { formula: 'T19', result: sumVal('T', 19) },
      },
    },
    {
      label: 'Difference: Sales (GSTR-1 minus GSTR-3B)',
      isDiff: true,
      cols: {
        C: { formula: 'J19-C19', result: round2(sumVal('J', 19) - sumVal('C', 19)) },
        D: { formula: 'K19-D19', result: round2(sumVal('K', 19) - sumVal('D', 19)) },
        E: { formula: 'L19-E19', result: round2(sumVal('L', 19) - sumVal('E', 19)) },
        F: { formula: 'M19-F19', result: round2(sumVal('M', 19) - sumVal('F', 19)) },
      },
    },
    {
      label: 'Difference: Sales (GSTR-1 minus Tally)',
      isDiff: true,
      cols: {
        C: { formula: 'J19-Q19', result: round2(sumVal('J', 19) - sumVal('Q', 19)) },
        D: { formula: 'K19-R19', result: round2(sumVal('K', 19) - sumVal('R', 19)) },
        E: { formula: 'L19-S19', result: round2(sumVal('L', 19) - sumVal('S', 19)) },
        F: { formula: 'M19-T19', result: round2(sumVal('M', 19) - sumVal('T', 19)) },
      },
    },
    {
      label: 'Difference: Sales (GSTR-3B minus Tally)',
      isDiff: true,
      cols: {
        C: { formula: 'C19-Q19', result: round2(sumVal('C', 19) - sumVal('Q', 19)) },
        D: { formula: 'D19-R19', result: round2(sumVal('D', 19) - sumVal('R', 19)) },
        E: { formula: 'E19-S19', result: round2(sumVal('E', 19) - sumVal('S', 19)) },
        F: { formula: 'F19-T19', result: round2(sumVal('F', 19) - sumVal('T', 19)) },
      },
    },
    {
      label: 'Grand Total: GSTR-2B Inward (B2B)',
      cols: {
        C: { formula: 'C37', result: sumVal('C', 37) },
        D: { formula: 'D37', result: sumVal('D', 37) },
        E: { formula: 'E37', result: sumVal('E', 37) },
        F: { formula: 'F37', result: sumVal('F', 37) },
      },
    },
    {
      label: 'Grand Total: GSTR-2B Credit Note (CDNR)',
      cols: {
        C: { formula: 'J37', result: sumVal('J', 37) },
        D: { formula: 'K37', result: sumVal('K', 37) },
        E: { formula: 'L37', result: sumVal('L', 37) },
        F: { formula: 'M37', result: sumVal('M', 37) },
      },
    },
    {
      label: 'Grand Total: GSTR-3B ITC (Table 4A5)',
      cols: {
        C: { formula: 'C54', result: sumVal('C', 54) },
        D: { formula: 'D54', result: sumVal('D', 54) },
        E: { formula: 'E54', result: sumVal('E', 54) },
        F: { formula: 'F54', result: sumVal('F', 54) },
      },
    },
    {
      label: 'Less: GSTR-3B ITC Reversed 4(B) (Rules 38,42,43 & 17(5) + Others)',
      bg: 'FFFFF1F2',
      cols: {
        C: { formula: '0', result: 0, isLiteral: true },
        D: { formula: '0', result: revSum.igst, isLiteral: true },
        E: { formula: '0', result: revSum.cgst, isLiteral: true },
        F: { formula: '0', result: revSum.sgst, isLiteral: true },
      },
    },
    {
      label: 'Net-Off GSTR-3B ITC Available (4A5 minus 4B)',
      bg: 'FFECFDF5',
      cols: {
        C: { formula: 'C102-C103', result: round2(sumVal('C', 54)) },
        D: { formula: 'D102-D103', result: net3bIgst },
        E: { formula: 'E102-E103', result: net3bCgst },
        F: { formula: 'F102-F103', result: net3bSgst },
      },
    },
    {
      label: 'Difference: ITC (GSTR-2B Net minus GSTR-3B 4A5)',
      isDiff: true,
      cols: {
        C: { formula: '0', result: 0 },
        D: { formula: '(D37-K37)-D54', result: round2(sumVal('D', 37) - sumVal('K', 37) - sumVal('D', 54)) },
        E: { formula: '(E37-L37)-E54', result: round2(sumVal('E', 37) - sumVal('L', 37) - sumVal('E', 54)) },
        F: { formula: '(F37-M37)-F54', result: round2(sumVal('F', 37) - sumVal('M', 37) - sumVal('F', 54)) },
      },
    },
    {
      label: 'Difference: Net ITC (GSTR-2B Net minus Net-Off 3B ITC)',
      isDiff: true,
      cols: {
        C: { formula: '0', result: 0 },
        D: { formula: '(D37-K37)-D104', result: round2(sumVal('D', 37) - sumVal('K', 37) - net3bIgst) },
        E: { formula: '(E37-L37)-E104', result: round2(sumVal('E', 37) - sumVal('L', 37) - net3bCgst) },
        F: { formula: '(F37-M37)-F104', result: round2(sumVal('F', 37) - sumVal('M', 37) - net3bSgst) },
      },
    },
    {
      label: 'Grand Total: Purchase As per Tally (Gross)',
      cols: {
        C: { formula: 'C72', result: sumVal('C', 72) },
        D: { formula: 'D72', result: sumVal('D', 72) },
        E: { formula: 'E72', result: sumVal('E', 72) },
        F: { formula: 'F72', result: sumVal('F', 72) },
      },
    },
    {
      label: 'Grand Total: Debit/Credit Note As per Tally (Less)',
      cols: {
        C: { formula: 'J72', result: sumVal('J', 72) },
        D: { formula: 'K72', result: sumVal('K', 72) },
        E: { formula: 'L72', result: sumVal('L', 72) },
        F: { formula: 'M72', result: sumVal('M', 72) },
      },
    },
    {
      label: 'Difference: Net Purchase (2B Net minus Tally Net)',
      isDiff: true,
      cols: {
        C: { formula: '(C37-J37)-(C72-J72)', result: round2((sumVal('C', 37) - sumVal('J', 37)) - (sumVal('C', 72) - sumVal('J', 72))) },
        D: { formula: '(D37-K37)-(D72-K72)', result: round2((sumVal('D', 37) - sumVal('K', 37)) - (sumVal('D', 72) - sumVal('K', 72))) },
        E: { formula: '(E37-L37)-(E72-L72)', result: round2((sumVal('E', 37) - sumVal('L', 37)) - (sumVal('E', 72) - sumVal('L', 72))) },
        F: { formula: '(F37-M37)-(F72-M72)', result: round2((sumVal('F', 37) - sumVal('M', 37)) - (sumVal('F', 72) - sumVal('M', 72))) },
      },
    },
    {
      label: 'Difference: RCM (Declared 3.1d minus Claimed 4A3)',
      isDiff: true,
      cols: {
        C: { formula: '0', result: 0 },
        D: { formula: 'D89-K89', result: round2(sumVal('D', 89) - sumVal('K', 89)) },
        E: { formula: 'E89-L89', result: round2(sumVal('E', 89) - sumVal('L', 89)) },
        F: { formula: 'F89-M89', result: round2(sumVal('F', 89) - sumVal('M', 89)) },
      },
    },
  ];

  rows.forEach((def, idx) => {
    const r = 94 + idx;
    const bg = def.bg ?? (def.isDiff ? 'FFFEF3C7' : undefined);
    sheet.getCell(`B${r}`).value = def.label;
    styleDataCell(sheet.getCell(`B${r}`), false, Boolean(def.isDiff || def.bg), bg);

    let total = 0;
    (['C', 'D', 'E', 'F'] as const).forEach((col) => {
      const cell = sheet.getCell(`${col}${r}`);
      const item = def.cols[col];
      if (item.isLiteral || item.formula === '0') {
        cell.value = item.result;
      } else {
        setFormulaWithResult(cell, item.formula, item.result);
      }
      total += item.result;
      styleDataCell(cell, true, Boolean(def.isDiff || def.bg), bg);
    });

    const totCell = sheet.getCell(`G${r}`);
    setFormulaWithResult(totCell, `SUM(C${r}:F${r})`, total);
    styleDataCell(totCell, true, true, def.isDiff ? 'FFFDE68A' : def.bg ?? 'FFF1F5F9');
  });
}

function writeVarianceAndGrandTotalsSheet(
  wb: ExcelJS.Workbook,
  months: MonthlyGstRecord[],
  variances: VarianceFlag[],
): string {
  const existing = wb.getWorksheet(VARIANCE_SHEET_NAME);
  if (existing) wb.removeWorksheet(existing.id);

  const s = wb.addWorksheet(VARIANCE_SHEET_NAME);
  s.mergeCells('B2:I2');
  s.getCell('B2').value = 'GRAND TOTALS & CROSS-SOURCE DIFFERENCE SCHEDULE — FY 2025-26';
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  // Section 1: Grand Totals by Source
  s.mergeCells('B4:H4');
  s.getCell('B4').value = '1. Grand Totals by Source (All Included Months)';
  styleHeaderCell(s.getCell('B4'), 'FF1E293B');

  ['Source / Return Table', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Total Tax', 'Grand Total'].forEach((lbl, idx) => {
    const col = ['B', 'C', 'D', 'E', 'F', 'G', 'H'][idx];
    s.getCell(`${col}5`).value = lbl;
    styleHeaderCell(s.getCell(`${col}5`), 'FF334155');
  });

  const sumField = (picker: (m: MonthlyGstRecord) => TaxBreakdown | null): TaxBreakdown => {
    let taxableValue = 0;
    let igst = 0;
    let cgst = 0;
    let sgst = 0;
    for (const m of months) {
      const v = picker(m);
      if (v) {
        taxableValue += v.taxableValue;
        igst += v.igst;
        cgst += v.cgst;
        sgst += v.sgst;
      }
    }
    return { taxableValue: round2(taxableValue), igst: round2(igst), cgst: round2(cgst), sgst: round2(sgst) };
  };

  const tallySalesCnSum = sumField((m) => m.salesCreditNoteTally ?? null);
  const tallyPurchGrossSum = sumField((m) => m.purchaseTally);
  const tallyPurchDnSum = sumField((m) => m.creditNoteTally);
  const netPurchTallySum: TaxBreakdown = {
    taxableValue: round2(tallyPurchGrossSum.taxableValue - tallyPurchDnSum.taxableValue),
    igst: round2(tallyPurchGrossSum.igst - tallyPurchDnSum.igst),
    cgst: round2(tallyPurchGrossSum.cgst - tallyPurchDnSum.cgst),
    sgst: round2(tallyPurchGrossSum.sgst - tallyPurchDnSum.sgst),
  };

  const rev4b1Sum = sumField((m) => m.itcReversed4b1 ?? null);
  const rev4b2Sum = sumField((m) => m.itcReversed4b2 ?? null);
  const revTotalSum: TaxBreakdown = {
    taxableValue: 0,
    igst: round2(rev4b1Sum.igst + rev4b2Sum.igst),
    cgst: round2(rev4b1Sum.cgst + rev4b2Sum.cgst),
    sgst: round2(rev4b1Sum.sgst + rev4b2Sum.sgst),
  };
  const gross3bItcSum = sumField((m) => m.inwardGstr3bItc);
  const net3bItcSum: TaxBreakdown = {
    taxableValue: 0,
    igst: round2(gross3bItcSum.igst - revTotalSum.igst),
    cgst: round2(gross3bItcSum.cgst - revTotalSum.cgst),
    sgst: round2(gross3bItcSum.sgst - revTotalSum.sgst),
  };

  const grandSections: Array<{ label: string; val: TaxBreakdown }> = [
    { label: 'Sales As per GSTR-3B (Table 3.1a)', val: sumField((m) => m.salesGstr3b) },
    { label: 'Sales As per GSTR-1 (Outward Liability)', val: sumField((m) => m.salesGstr1) },
    { label: 'Less: Tally Credit Note Register (Outward CN)', val: tallySalesCnSum },
    { label: 'Net Sales As per Tally (Sales - Credit Notes)', val: sumField((m) => m.salesTally) },
    { label: 'GSTR-2B Inward Supply (B2B)', val: sumField((m) => m.inwardGstr2b) },
    { label: 'Credit Note As per 2B Portal (CDNR)', val: sumField((m) => m.creditNote2b) },
    { label: 'GSTR-3B Inward Supply ITC (Table 4A5 Gross)', val: gross3bItcSum },
    { label: 'Less: GSTR-3B 4(B)(1) Reversal (Rules 38,42,43 & 17(5))', val: rev4b1Sum },
    { label: 'Less: GSTR-3B 4(B)(2) Reversal (Others)', val: rev4b2Sum },
    { label: 'Net-Off GSTR-3B ITC Available (4A5 minus 4B)', val: net3bItcSum },
    { label: 'Purchase As per Tally (Gross Purchase Register)', val: tallyPurchGrossSum },
    { label: 'Less: Tally Debit/Credit Note (Purchase Return)', val: tallyPurchDnSum },
    { label: 'Net Purchase As per Tally (Purchase - DN)', val: netPurchTallySum },
    { label: 'RCM Declared in GSTR-3B (Table 3.1d)', val: sumField((m) => m.rcmDeclared3b) },
    { label: 'RCM Claimed in GSTR-3B (Table 4A3)', val: sumField((m) => m.rcmClaimed3b) },
  ];

  grandSections.forEach((sec, idx) => {
    const r = 6 + idx;
    const totalTax = round2(sec.val.igst + sec.val.cgst + sec.val.sgst);
    const grandTotal = round2(sec.val.taxableValue + totalTax);
    s.getCell(`B${r}`).value = sec.label;
    styleDataCell(s.getCell(`B${r}`), false, true);
    s.getCell(`C${r}`).value = sec.val.taxableValue;
    styleDataCell(s.getCell(`C${r}`), true);
    s.getCell(`D${r}`).value = sec.val.igst;
    styleDataCell(s.getCell(`D${r}`), true);
    s.getCell(`E${r}`).value = sec.val.cgst;
    styleDataCell(s.getCell(`E${r}`), true);
    s.getCell(`F${r}`).value = sec.val.sgst;
    styleDataCell(s.getCell(`F${r}`), true);
    setFormulaWithResult(s.getCell(`G${r}`), `SUM(D${r}:F${r})`, totalTax);
    styleDataCell(s.getCell(`G${r}`), true, true, 'FFF1F5F9');
    setFormulaWithResult(s.getCell(`H${r}`), `C${r}+G${r}`, grandTotal);
    styleDataCell(s.getCell(`H${r}`), true, true, 'FFE2E8F0');
  });

  // Section 2: Monthly Differences & Grand Total Differences
  let rStart = 6 + grandSections.length + 2;
  s.mergeCells(`B${rStart}:J${rStart}`);
  s.getCell(`B${rStart}`).value = '2. Monthly Cross-Source Differences & Grand Total Variance';
  styleHeaderCell(s.getCell(`B${rStart}`), 'FF1E293B');
  rStart++;

  ['Month', 'Comparison', 'Status', 'Taxable Δ', 'IGST Δ', 'CGST Δ', 'SGST Δ', 'Total Tax Δ', 'Audit Note'].forEach(
    (lbl, idx) => {
      const col = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'][idx];
      s.getCell(`${col}${rStart}`).value = lbl;
      styleHeaderCell(s.getCell(`${col}${rStart}`), 'FF334155');
    },
  );
  rStart++;

  if (variances.length === 0) {
    s.mergeCells(`B${rStart}:J${rStart}`);
    s.getCell(`B${rStart}`).value = 'Upload at least two matching sources for a month to view cross-source differences.';
    styleDataCell(s.getCell(`B${rStart}`), false);
  } else {
    const firstVarRow = rStart;
    let sumTaxable = 0;
    let sumIgst = 0;
    let sumCgst = 0;
    let sumSgst = 0;
    let sumTotalTax = 0;

    variances.forEach((v) => {
      const statusTxt = v.severity === 'match' ? 'MATCHED' : v.severity === 'minor' ? 'ROUNDING' : 'MISMATCH';
      const bg = v.severity === 'critical' ? 'FFFFF1F2' : v.severity === 'minor' ? 'FFFFFBEB' : undefined;
      s.getCell(`B${rStart}`).value = v.monthLabel;
      styleDataCell(s.getCell(`B${rStart}`), false, false, bg);
      s.getCell(`C${rStart}`).value = v.comparison;
      styleDataCell(s.getCell(`C${rStart}`), false, false, bg);
      s.getCell(`D${rStart}`).value = statusTxt;
      styleDataCell(s.getCell(`D${rStart}`), false, true, bg);
      s.getCell(`E${rStart}`).value = v.taxableDiff;
      styleDataCell(s.getCell(`E${rStart}`), true, false, bg);
      s.getCell(`F${rStart}`).value = v.igstDiff;
      styleDataCell(s.getCell(`F${rStart}`), true, false, bg);
      s.getCell(`G${rStart}`).value = v.cgstDiff;
      styleDataCell(s.getCell(`G${rStart}`), true, false, bg);
      s.getCell(`H${rStart}`).value = v.sgstDiff;
      styleDataCell(s.getCell(`H${rStart}`), true, false, bg);
      setFormulaWithResult(s.getCell(`I${rStart}`), `SUM(F${rStart}:H${rStart})`, v.totalTaxDiff);
      styleDataCell(s.getCell(`I${rStart}`), true, true, bg);
      s.getCell(`J${rStart}`).value = v.note;
      styleDataCell(s.getCell(`J${rStart}`), false, false, bg);

      sumTaxable += v.taxableDiff;
      sumIgst += v.igstDiff;
      sumCgst += v.cgstDiff;
      sumSgst += v.sgstDiff;
      sumTotalTax += v.totalTaxDiff;
      rStart++;
    });

    const lastVarRow = rStart - 1;
    s.getCell(`B${rStart}`).value = 'GRAND TOTAL (NET)';
    styleDataCell(s.getCell(`B${rStart}`), false, true, 'FFE2E8F0');
    s.getCell(`C${rStart}`).value = `${variances.length} comparison check(s)`;
    styleDataCell(s.getCell(`C${rStart}`), false, true, 'FFE2E8F0');
    s.getCell(`D${rStart}`).value = `${variances.filter((v) => v.severity !== 'match').length} Flagged`;
    styleDataCell(s.getCell(`D${rStart}`), false, true, 'FFE2E8F0');
    setFormulaWithResult(s.getCell(`E${rStart}`), `SUM(E${firstVarRow}:E${lastVarRow})`, sumTaxable);
    styleDataCell(s.getCell(`E${rStart}`), true, true, 'FFE2E8F0');
    setFormulaWithResult(s.getCell(`F${rStart}`), `SUM(F${firstVarRow}:F${lastVarRow})`, sumIgst);
    styleDataCell(s.getCell(`F${rStart}`), true, true, 'FFE2E8F0');
    setFormulaWithResult(s.getCell(`G${rStart}`), `SUM(G${firstVarRow}:G${lastVarRow})`, sumCgst);
    styleDataCell(s.getCell(`G${rStart}`), true, true, 'FFE2E8F0');
    setFormulaWithResult(s.getCell(`H${rStart}`), `SUM(H${firstVarRow}:H${lastVarRow})`, sumSgst);
    styleDataCell(s.getCell(`H${rStart}`), true, true, 'FFE2E8F0');
    setFormulaWithResult(s.getCell(`I${rStart}`), `SUM(I${firstVarRow}:I${lastVarRow})`, sumTotalTax);
    styleDataCell(s.getCell(`I${rStart}`), true, true, 'FFE2E8F0');
    s.getCell(`J${rStart}`).value = 'Sum of listed cross-source differences';
    styleDataCell(s.getCell(`J${rStart}`), false, true, 'FFE2E8F0');
  }

  const widths: Record<string, number> = {
    A: 4,
    B: 38,
    C: 30,
    D: 15,
    E: 15,
    F: 15,
    G: 15,
    H: 15,
    I: 16,
    J: 42,
  };
  Object.entries(widths).forEach(([col, w]) => {
    s.getColumn(col).width = w;
  });

  return VARIANCE_SHEET_NAME;
}

function writeTransactionMismatchSheet(
  wb: ExcelJS.Workbook,
  items: TransactionMismatchItem[],
): string {
  const existing = wb.getWorksheet(TRANSACTION_SHEET_NAME);
  if (existing) wb.removeWorksheet(existing.id);

  const s = wb.addWorksheet(TRANSACTION_SHEET_NAME);
  s.mergeCells('B2:Q2');
  s.getCell('B2').value = 'INDIVIDUAL TRANSACTION MISMATCH REPORT (TALLY PURCHASE vs GSTR-2B vs TABLE 8A)';
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  const headers = [
    'Month',
    'Match Status',
    'Party / Legal Name',
    'Supplier GSTIN',
    'Tally Voucher/Inv No.',
    'GSTR-2B Doc No.',
    'Table 8A Doc No.',
    'Tally Taxable',
    'Tally Tax',
    'Portal 2B Taxable',
    'Portal 2B Tax',
    'Table 8A Taxable',
    'Table 8A Tax',
    'Taxable Diff (Tally - Portal)',
    'Tax Diff (Tally - Portal)',
    'Mismatch Note',
  ];
  const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q'];
  cols.forEach((col, idx) => {
    s.getCell(`${col}4`).value = headers[idx];
    styleHeaderCell(s.getCell(`${col}4`), 'FF334155');
  });

  const statusLabels: Record<TransactionMismatchItem['status'], string> = {
    matched: 'MATCHED',
    value_mismatch: 'VALUE MISMATCH',
    only_in_tally: 'ONLY IN TALLY',
    only_in_portal_2b: 'ONLY IN GSTR-2B',
    only_in_table_8a: 'ONLY IN TABLE 8A',
    ineligible_8a: 'INELIGIBLE IN 8A',
  };

  let r = 5;
  let sumTallyTaxable = 0;
  let sumTallyTax = 0;
  let sum2bTaxable = 0;
  let sum2bTax = 0;
  let sum8aTaxable = 0;
  let sum8aTax = 0;
  let sumTaxableDiff = 0;
  let sumTaxDiff = 0;

  for (const item of items) {
    const bg =
      item.status === 'matched'
        ? undefined
        : item.status === 'value_mismatch' || item.status === 'only_in_portal_2b'
          ? 'FFFFF1F2'
          : 'FFFFFBEB';

    const tTaxable = item.tally?.taxableValue ?? 0;
    const tTax = item.tally ? round2(item.tally.igst + item.tally.cgst + item.tally.sgst) : 0;
    const pTaxable = item.portal2b?.taxableValue ?? 0;
    const pTax = item.portal2b ? round2(item.portal2b.igst + item.portal2b.cgst + item.portal2b.sgst) : 0;
    const aTaxable = item.table8a?.taxableValue ?? 0;
    const aTax = item.table8a ? round2(item.table8a.igst + item.table8a.cgst + item.table8a.sgst) : 0;

    s.getCell(`B${r}`).value = item.monthLabel;
    styleDataCell(s.getCell(`B${r}`), false, false, bg);
    s.getCell(`C${r}`).value = statusLabels[item.status];
    styleDataCell(s.getCell(`C${r}`), false, true, bg);
    s.getCell(`D${r}`).value = item.partyName;
    styleDataCell(s.getCell(`D${r}`), false, false, bg);
    s.getCell(`E${r}`).value = item.gstin;
    styleDataCell(s.getCell(`E${r}`), false, false, bg);
    s.getCell(`F${r}`).value = item.tallyDocNo;
    styleDataCell(s.getCell(`F${r}`), false, false, bg);
    s.getCell(`G${r}`).value = item.portal2bDocNo;
    styleDataCell(s.getCell(`G${r}`), false, false, bg);
    s.getCell(`H${r}`).value = item.table8aDocNo;
    styleDataCell(s.getCell(`H${r}`), false, false, bg);
    s.getCell(`I${r}`).value = tTaxable;
    styleDataCell(s.getCell(`I${r}`), true, false, bg);
    s.getCell(`J${r}`).value = tTax;
    styleDataCell(s.getCell(`J${r}`), true, false, bg);
    s.getCell(`K${r}`).value = pTaxable;
    styleDataCell(s.getCell(`K${r}`), true, false, bg);
    s.getCell(`L${r}`).value = pTax;
    styleDataCell(s.getCell(`L${r}`), true, false, bg);
    s.getCell(`M${r}`).value = aTaxable;
    styleDataCell(s.getCell(`M${r}`), true, false, bg);
    s.getCell(`N${r}`).value = aTax;
    styleDataCell(s.getCell(`N${r}`), true, false, bg);
    s.getCell(`O${r}`).value = item.taxableDiff;
    styleDataCell(s.getCell(`O${r}`), true, item.taxableDiff !== 0, bg);
    s.getCell(`P${r}`).value = item.totalTaxDiff;
    styleDataCell(s.getCell(`P${r}`), true, item.totalTaxDiff !== 0, bg);
    s.getCell(`Q${r}`).value = item.note;
    styleDataCell(s.getCell(`Q${r}`), false, false, bg);

    sumTallyTaxable += tTaxable;
    sumTallyTax += tTax;
    sum2bTaxable += pTaxable;
    sum2bTax += pTax;
    sum8aTaxable += aTaxable;
    sum8aTax += aTax;
    sumTaxableDiff += item.taxableDiff;
    sumTaxDiff += item.totalTaxDiff;
    r++;
  }

  const lastRow = r - 1;
  s.getCell(`B${r}`).value = 'GRAND TOTAL';
  styleDataCell(s.getCell(`B${r}`), false, true, 'FFE2E8F0');
  s.getCell(`C${r}`).value = `${items.length} Transaction(s)`;
  styleDataCell(s.getCell(`C${r}`), false, true, 'FFE2E8F0');
  ['D', 'E', 'F', 'G', 'H'].forEach((c) => {
    s.getCell(`${c}${r}`).value = '';
    styleDataCell(s.getCell(`${c}${r}`), false, true, 'FFE2E8F0');
  });
  setFormulaWithResult(s.getCell(`I${r}`), `SUM(I5:I${lastRow})`, sumTallyTaxable);
  styleDataCell(s.getCell(`I${r}`), true, true, 'FFE2E8F0');
  setFormulaWithResult(s.getCell(`J${r}`), `SUM(J5:J${lastRow})`, sumTallyTax);
  styleDataCell(s.getCell(`J${r}`), true, true, 'FFE2E8F0');
  setFormulaWithResult(s.getCell(`K${r}`), `SUM(K5:K${lastRow})`, sum2bTaxable);
  styleDataCell(s.getCell(`K${r}`), true, true, 'FFE2E8F0');
  setFormulaWithResult(s.getCell(`L${r}`), `SUM(L5:L${lastRow})`, sum2bTax);
  styleDataCell(s.getCell(`L${r}`), true, true, 'FFE2E8F0');
  setFormulaWithResult(s.getCell(`M${r}`), `SUM(M5:M${lastRow})`, sum8aTaxable);
  styleDataCell(s.getCell(`M${r}`), true, true, 'FFE2E8F0');
  setFormulaWithResult(s.getCell(`N${r}`), `SUM(N5:N${lastRow})`, sum8aTax);
  styleDataCell(s.getCell(`N${r}`), true, true, 'FFE2E8F0');
  setFormulaWithResult(s.getCell(`O${r}`), `SUM(O5:O${lastRow})`, sumTaxableDiff);
  styleDataCell(s.getCell(`O${r}`), true, true, 'FFE2E8F0');
  setFormulaWithResult(s.getCell(`P${r}`), `SUM(P5:P${lastRow})`, sumTaxDiff);
  styleDataCell(s.getCell(`P${r}`), true, true, 'FFE2E8F0');
  s.getCell(`Q${r}`).value = `${items.filter((i) => i.status !== 'matched').length} mismatch / unlinked item(s)`;
  styleDataCell(s.getCell(`Q${r}`), false, true, 'FFE2E8F0');

  const widths: Record<string, number> = {
    A: 4,
    B: 14,
    C: 19,
    D: 28,
    E: 18,
    F: 19,
    G: 19,
    H: 22,
    I: 15,
    J: 14,
    K: 15,
    L: 14,
    M: 15,
    N: 14,
    O: 17,
    P: 17,
    Q: 44,
  };
  Object.entries(widths).forEach(([col, w]) => {
    s.getColumn(col).width = w;
  });

  return TRANSACTION_SHEET_NAME;
}

function writeGstr9WorkingSheet(
  wb: ExcelJS.Workbook,
  rows: Gstr9WorkingRow[],
  table9Rows: Gstr9Table9Row[] = [],
  hsnOutward: HsnSummaryItem[] = [],
): string {
  const existing = wb.getWorksheet(WORKING_SHEET_NAME);
  if (existing) wb.removeWorksheet(existing.id);

  const s = wb.addWorksheet(WORKING_SHEET_NAME);
  s.mergeCells('B2:M2');
  s.getCell('B2').value = 'GSTR-9 ANNUAL RETURN AUTO-FILL WORKING SHEET (PORTAL TABLES 4–19) — FY 2025-26';
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  const headers = [
    'GSTR-9 Table',
    'Part',
    'Description',
    'Auto-Fill Source',
    'Taxable Value',
    'IGST',
    'CGST',
    'SGST',
    'Total Tax',
    'System GSTR-9 Tax',
    'Variance vs System',
    'Portal Filing Guidance',
  ];
  const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M'];
  cols.forEach((col, i) => {
    s.getCell(`${col}4`).value = headers[i];
    styleHeaderCell(s.getCell(`${col}4`), 'FF334155');
  });

  rows.forEach((item, idx) => {
    const r = 5 + idx;
    const isNetOrTotal =
      item.tableNo === '4N' ||
      item.tableNo === '5N' ||
      item.tableNo === '6O' ||
      item.tableNo === '7J' ||
      item.tableNo.startsWith('Turnover');
    const isSub =
      item.tableNo === '4H' ||
      item.tableNo === '4M' ||
      item.tableNo === '6A2' ||
      item.tableNo === '6I' ||
      item.tableNo === '6J' ||
      item.tableNo === '7H1' ||
      item.tableNo === '7I' ||
      item.tableNo === '8D' ||
      item.tableNo === '8K';
    const bg = isNetOrTotal ? 'FFECFDF5' : isSub ? 'FFF1F5F9' : undefined;
    s.getCell(`B${r}`).value = item.tableNo;
    styleDataCell(s.getCell(`B${r}`), false, true, bg);
    s.getCell(`C${r}`).value = item.part;
    styleDataCell(s.getCell(`C${r}`), false, false, bg);
    s.getCell(`D${r}`).value = item.description;
    styleDataCell(s.getCell(`D${r}`), false, isNetOrTotal || isSub, bg);
    s.getCell(`E${r}`).value = item.sourceRef;
    styleDataCell(s.getCell(`E${r}`), false, false, bg);
    s.getCell(`F${r}`).value = item.taxableValue;
    styleDataCell(s.getCell(`F${r}`), true, isNetOrTotal, bg);
    s.getCell(`G${r}`).value = item.igst;
    styleDataCell(s.getCell(`G${r}`), true, isNetOrTotal, bg);
    s.getCell(`H${r}`).value = item.cgst;
    styleDataCell(s.getCell(`H${r}`), true, isNetOrTotal, bg);
    s.getCell(`I${r}`).value = item.sgst;
    styleDataCell(s.getCell(`I${r}`), true, isNetOrTotal, bg);
    setFormulaWithResult(s.getCell(`J${r}`), `SUM(G${r}:I${r})`, item.totalTax);
    styleDataCell(s.getCell(`J${r}`), true, true, bg);
    s.getCell(`K${r}`).value = item.systemValueTax;
    styleDataCell(s.getCell(`K${r}`), true, false, bg);
    setFormulaWithResult(s.getCell(`L${r}`), `IF(K${r}=0,0,J${r}-K${r})`, item.varianceTax);
    styleDataCell(s.getCell(`L${r}`), true, item.varianceTax !== 0, item.varianceTax !== 0 ? 'FFFFF1F2' : bg);
    s.getCell(`M${r}`).value = item.filingGuidance;
    styleDataCell(s.getCell(`M${r}`), false, false, bg);
  });

  // Section 2: Portal Table 9 (Details of Tax Paid Matrix)
  let nextRow = 5 + rows.length + 2;
  if (table9Rows.length > 0) {
    s.mergeCells(`B${nextRow}:J${nextRow}`);
    s.getCell(`B${nextRow}`).value =
      'TABLE 9 — DETAILS OF TAX PAID AS DECLARED IN RETURNS FILED DURING THE FINANCIAL YEAR';
    styleHeaderCell(s.getCell(`B${nextRow}`), 'FF1E293B');
    nextRow++;

    const hdr9 = [
      'Description',
      'Tax Payable',
      'Paid Through Cash',
      'Paid ITC: IGST',
      'Paid ITC: CGST',
      'Paid ITC: SGST',
      'Paid ITC: Cess',
      'Total Tax Paid (Cash + ITC)',
      'Difference (Payable - Paid)',
    ];
    ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'].forEach((col, i) => {
      s.getCell(`${col}${nextRow}`).value = hdr9[i];
      styleHeaderCell(s.getCell(`${col}${nextRow}`), 'FF334155');
    });
    nextRow++;

    for (const r9 of table9Rows) {
      s.getCell(`B${nextRow}`).value = r9.description;
      styleDataCell(s.getCell(`B${nextRow}`), false, true);
      s.getCell(`C${nextRow}`).value = r9.taxPayable;
      styleDataCell(s.getCell(`C${nextRow}`), true);
      s.getCell(`D${nextRow}`).value = r9.paidCash;
      styleDataCell(s.getCell(`D${nextRow}`), true);
      s.getCell(`E${nextRow}`).value = r9.itcIgst;
      styleDataCell(s.getCell(`E${nextRow}`), true);
      s.getCell(`F${nextRow}`).value = r9.itcCgst;
      styleDataCell(s.getCell(`F${nextRow}`), true);
      s.getCell(`G${nextRow}`).value = r9.itcSgst;
      styleDataCell(s.getCell(`G${nextRow}`), true);
      s.getCell(`H${nextRow}`).value = r9.itcCess;
      styleDataCell(s.getCell(`H${nextRow}`), true);
      setFormulaWithResult(s.getCell(`I${nextRow}`), `SUM(D${nextRow}:H${nextRow})`, r9.totalPaid);
      styleDataCell(s.getCell(`I${nextRow}`), true, true, 'FFF1F5F9');
      setFormulaWithResult(s.getCell(`J${nextRow}`), `C${nextRow}-I${nextRow}`, r9.difference);
      styleDataCell(s.getCell(`J${nextRow}`), true, r9.difference !== 0, Math.abs(r9.difference) > 1 ? 'FFFFF1F2' : undefined);
      nextRow++;
    }
    nextRow += 2;
  }

  // Section 3: Portal Table 17 (HSN-wise Summary of Outward Supplies)
  if (hsnOutward.length > 0) {
    s.mergeCells(`B${nextRow}:K${nextRow}`);
    s.getCell(`B${nextRow}`).value = 'TABLE 17 — HSN WISE SUMMARY OF OUTWARD SUPPLIES (AUTO-FILLED FROM GSTR-1)';
    styleHeaderCell(s.getCell(`B${nextRow}`), 'FF1E293B');
    nextRow++;

    const hdr17 = [
      'HSN Code',
      'Description',
      'UQC',
      'Total Quantity',
      'Taxable Value',
      'Rate (%)',
      'Integrated Tax',
      'Central Tax',
      'State/UT Tax',
      'Total Tax',
    ];
    ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K'].forEach((col, i) => {
      s.getCell(`${col}${nextRow}`).value = hdr17[i];
      styleHeaderCell(s.getCell(`${col}${nextRow}`), 'FF334155');
    });
    nextRow++;

    const firstHsn = nextRow;
    let sumTv = 0, sumI = 0, sumC = 0, sumS = 0, sumTot = 0;
    for (const h of hsnOutward) {
      s.getCell(`B${nextRow}`).value = h.hsnCode;
      styleDataCell(s.getCell(`B${nextRow}`), false, true);
      s.getCell(`C${nextRow}`).value = h.description;
      styleDataCell(s.getCell(`C${nextRow}`), false);
      s.getCell(`D${nextRow}`).value = h.uqc;
      styleDataCell(s.getCell(`D${nextRow}`), false);
      s.getCell(`E${nextRow}`).value = h.totalQuantity;
      styleDataCell(s.getCell(`E${nextRow}`), true);
      s.getCell(`F${nextRow}`).value = h.taxableValue;
      styleDataCell(s.getCell(`F${nextRow}`), true);
      s.getCell(`G${nextRow}`).value = h.taxRate;
      styleDataCell(s.getCell(`G${nextRow}`), true);
      s.getCell(`H${nextRow}`).value = h.igst;
      styleDataCell(s.getCell(`H${nextRow}`), true);
      s.getCell(`I${nextRow}`).value = h.cgst;
      styleDataCell(s.getCell(`I${nextRow}`), true);
      s.getCell(`J${nextRow}`).value = h.sgst;
      styleDataCell(s.getCell(`J${nextRow}`), true);
      setFormulaWithResult(s.getCell(`K${nextRow}`), `SUM(H${nextRow}:J${nextRow})`, h.totalTax);
      styleDataCell(s.getCell(`K${nextRow}`), true, true, 'FFF1F5F9');
      sumTv = round2(sumTv + h.taxableValue);
      sumI = round2(sumI + h.igst);
      sumC = round2(sumC + h.cgst);
      sumS = round2(sumS + h.sgst);
      sumTot = round2(sumTot + h.totalTax);
      nextRow++;
    }
    const lastHsn = nextRow - 1;
    s.getCell(`B${nextRow}`).value = 'TOTAL (TABLE 17)';
    styleDataCell(s.getCell(`B${nextRow}`), false, true, 'FFE2E8F0');
    ['C', 'D', 'E', 'G'].forEach((c) => {
      s.getCell(`${c}${nextRow}`).value = '';
      styleDataCell(s.getCell(`${c}${nextRow}`), false, true, 'FFE2E8F0');
    });
    setFormulaWithResult(s.getCell(`F${nextRow}`), `SUM(F${firstHsn}:F${lastHsn})`, sumTv);
    styleDataCell(s.getCell(`F${nextRow}`), true, true, 'FFE2E8F0');
    setFormulaWithResult(s.getCell(`H${nextRow}`), `SUM(H${firstHsn}:H${lastHsn})`, sumI);
    styleDataCell(s.getCell(`H${nextRow}`), true, true, 'FFE2E8F0');
    setFormulaWithResult(s.getCell(`I${nextRow}`), `SUM(I${firstHsn}:I${lastHsn})`, sumC);
    styleDataCell(s.getCell(`I${nextRow}`), true, true, 'FFE2E8F0');
    setFormulaWithResult(s.getCell(`J${nextRow}`), `SUM(J${firstHsn}:J${lastHsn})`, sumS);
    styleDataCell(s.getCell(`J${nextRow}`), true, true, 'FFE2E8F0');
    setFormulaWithResult(s.getCell(`K${nextRow}`), `SUM(K${firstHsn}:K${lastHsn})`, sumTot);
    styleDataCell(s.getCell(`K${nextRow}`), true, true, 'FFE2E8F0');
  }

  const widths: Record<string, number> = {
    A: 4,
    B: 20,
    C: 16,
    D: 46,
    E: 28,
    F: 16,
    G: 15,
    H: 15,
    I: 15,
    J: 18,
    K: 17,
    L: 17,
    M: 54,
  };
  Object.entries(widths).forEach(([col, w]) => {
    s.getColumn(col).width = w;
  });

  return WORKING_SHEET_NAME;
}

function writeOutwardSalesRecoSheet(wb: ExcelJS.Workbook, months: MonthlyGstRecord[]): string {
  const existing = wb.getWorksheet(OUTWARD_SHEET_NAME);
  if (existing) wb.removeWorksheet(existing.id);

  const s = wb.addWorksheet(OUTWARD_SHEET_NAME);
  s.mergeCells('B2:P2');
  s.getCell('B2').value = 'OUTWARD SALES RECONCILIATION (GSTR-1 vs GSTR-3B 3.1a vs TALLY) — GSTR-9 TABLE 4 & 10/11';
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  const headers = [
    'Month',
    'GSTR-1 Taxable',
    'GSTR-1 Tax',
    'GSTR-3B (3.1a) Taxable',
    'GSTR-3B Tax',
    'Tally Sales Taxable',
    'Tally Sales Tax',
    'Diff Taxable (1 - 3B)',
    'Diff Tax (1 - 3B)',
    'Diff Taxable (1 - Tally)',
    'Diff Tax (1 - Tally)',
    'Diff Taxable (3B - Tally)',
    'Diff Tax (3B - Tally)',
    'RCM Declared (3.1d) Tax',
    'GSTR-9 Table 4 / 10 Impact',
  ];
  const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P'];
  cols.forEach((col, i) => {
    s.getCell(`${col}4`).value = headers[i];
    styleHeaderCell(s.getCell(`${col}4`), 'FF334155');
  });

  const taxSum = (b: TaxBreakdown | null) => (b ? round2(b.igst + b.cgst + b.sgst) : 0);
  let r = 5;
  const sums = new Array<number>(13).fill(0);

  for (const m of months) {
    const g1Taxb = m.salesGstr1?.taxableValue ?? 0;
    const g1Tax = taxSum(m.salesGstr1);
    const g3Taxb = m.salesGstr3b?.taxableValue ?? 0;
    const g3Tax = taxSum(m.salesGstr3b);
    const tTaxb = m.salesTally?.taxableValue ?? 0;
    const tTax = taxSum(m.salesTally);
    const rcmTax = taxSum(m.rcmDeclared3b);

    const d13bTaxb = round2(g1Taxb - g3Taxb);
    const d13bTax = round2(g1Tax - g3Tax);
    const d1tTaxb = round2(g1Taxb - tTaxb);
    const d1tTax = round2(g1Tax - tTax);
    const d3tTaxb = round2(g3Taxb - tTaxb);
    const d3tTax = round2(g3Tax - tTax);

    const salesCnTax = taxSum(m.salesCreditNoteTally ?? null);
    const cnSuffix = salesCnTax > 0 ? ` (after Tally CN -₹${salesCnTax.toLocaleString('en-IN')})` : '';
    const hasDiff = Math.abs(d13bTax) > 10 || Math.abs(d1tTax) > 10 || Math.abs(d3tTax) > 10;
    const note = (!hasDiff
      ? 'Aligned for Table 4'
      : d13bTax > 10
        ? 'GSTR-1 > 3B: Verify Table 10/11 or DRC-03'
        : 'Outward variance — verify Table 4 vs 9') + cnSuffix;
    const bg = hasDiff ? 'FFFFFBEB' : undefined;

    s.getCell(`B${r}`).value = m.monthLabel;
    styleDataCell(s.getCell(`B${r}`), false, false, bg);
    s.getCell(`C${r}`).value = g1Taxb;
    styleDataCell(s.getCell(`C${r}`), true, false, bg);
    s.getCell(`D${r}`).value = g1Tax;
    styleDataCell(s.getCell(`D${r}`), true, false, bg);
    s.getCell(`E${r}`).value = g3Taxb;
    styleDataCell(s.getCell(`E${r}`), true, false, bg);
    s.getCell(`F${r}`).value = g3Tax;
    styleDataCell(s.getCell(`F${r}`), true, false, bg);
    s.getCell(`G${r}`).value = tTaxb;
    styleDataCell(s.getCell(`G${r}`), true, false, bg);
    s.getCell(`H${r}`).value = tTax;
    styleDataCell(s.getCell(`H${r}`), true, false, bg);

    setFormulaWithResult(s.getCell(`I${r}`), `C${r}-E${r}`, d13bTaxb);
    styleDataCell(s.getCell(`I${r}`), true, d13bTaxb !== 0, bg);
    setFormulaWithResult(s.getCell(`J${r}`), `D${r}-F${r}`, d13bTax);
    styleDataCell(s.getCell(`J${r}`), true, d13bTax !== 0, bg);
    setFormulaWithResult(s.getCell(`K${r}`), `C${r}-G${r}`, d1tTaxb);
    styleDataCell(s.getCell(`K${r}`), true, d1tTaxb !== 0, bg);
    setFormulaWithResult(s.getCell(`L${r}`), `D${r}-H${r}`, d1tTax);
    styleDataCell(s.getCell(`L${r}`), true, d1tTax !== 0, bg);
    setFormulaWithResult(s.getCell(`M${r}`), `E${r}-G${r}`, d3tTaxb);
    styleDataCell(s.getCell(`M${r}`), true, d3tTaxb !== 0, bg);
    setFormulaWithResult(s.getCell(`N${r}`), `F${r}-H${r}`, d3tTax);
    styleDataCell(s.getCell(`N${r}`), true, d3tTax !== 0, bg);

    s.getCell(`O${r}`).value = rcmTax;
    styleDataCell(s.getCell(`O${r}`), true, false, bg);
    s.getCell(`P${r}`).value = note;
    styleDataCell(s.getCell(`P${r}`), false, false, bg);

    [g1Taxb, g1Tax, g3Taxb, g3Tax, tTaxb, tTax, d13bTaxb, d13bTax, d1tTaxb, d1tTax, d3tTaxb, d3tTax, rcmTax].forEach(
      (v, idx) => {
        sums[idx] = round2(sums[idx] + v);
      },
    );
    r++;
  }

  const lastRow = Math.max(5, r - 1);
  s.getCell(`B${r}`).value = 'GRAND TOTAL';
  styleDataCell(s.getCell(`B${r}`), false, true, 'FFE2E8F0');
  ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O'].forEach((col, idx) => {
    setFormulaWithResult(s.getCell(`${col}${r}`), `SUM(${col}5:${col}${lastRow})`, sums[idx]);
    styleDataCell(s.getCell(`${col}${r}`), true, true, 'FFE2E8F0');
  });
  s.getCell(`P${r}`).value = 'Annual GSTR-9 Table 4 & 10/11 Reference';
  styleDataCell(s.getCell(`P${r}`), false, true, 'FFE2E8F0');

  ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P'].forEach((col, idx) => {
    s.getColumn(col).width = idx === 0 ? 15 : idx === 14 ? 36 : 16;
  });
  s.getColumn('A').width = 4;

  return OUTWARD_SHEET_NAME;
}

function writeItcRcmRecoSheet(
  wb: ExcelJS.Workbook,
  months: MonthlyGstRecord[],
  table8aRegister?: Table8aRegisterSummary | null,
): string {
  const existing = wb.getWorksheet(ITC_RCM_SHEET_NAME);
  if (existing) wb.removeWorksheet(existing.id);

  const s = wb.addWorksheet(ITC_RCM_SHEET_NAME);
  s.mergeCells('B2:Q2');
  s.getCell('B2').value = 'ITC & RCM RECONCILIATION (GSTR-2B vs GSTR-3B 4A5 & NET 4B vs TALLY vs RCM) — GSTR-9 TABLE 6, 7 & 8';
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  const headers = [
    'Month',
    '2B B2B Tax',
    '2B CDNR Tax',
    '2B Net ITC Tax',
    '3B ITC Claimed (4A5)',
    '3B Reversed 4(B)',
    '3B Net ITC (4A5-4B)',
    'Diff Net ITC (2B Net - 3B Net)',
    'Tally Purchase Net Taxable',
    'Tally Purchase Net Tax',
    'Diff Pur. Tax (2B Net - Tally Net)',
    'RCM Declared (3.1d) Tax',
    'RCM Claimed (4A3) Tax',
    'RCM Diff (Decl - Claim)',
    'GSTR-9 Table 6/7/8 Impact',
  ];
  const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P'];
  cols.forEach((col, i) => {
    s.getCell(`${col}4`).value = headers[i];
    styleHeaderCell(s.getCell(`${col}4`), 'FF334155');
  });

  const taxSum = (b: TaxBreakdown | null | undefined) => (b ? round2(b.igst + b.cgst + b.sgst) : 0);
  let r = 5;
  const sums = new Array<number>(13).fill(0);

  for (const m of months) {
    const b2bTax = taxSum(m.inwardGstr2b);
    const cdnrTax = taxSum(m.creditNote2b);
    const net2bTax = round2(b2bTax - cdnrTax);
    const itc3bTax = taxSum(m.inwardGstr3bItc);
    const rev4bTax = round2(taxSum(m.itcReversed4b1) + taxSum(m.itcReversed4b2));
    const net3bTax = round2(itc3bTax - rev4bTax);
    const itcDiff = round2(net2bTax - net3bTax);
    const purTaxb = round2((m.purchaseTally?.taxableValue ?? 0) - (m.creditNoteTally?.taxableValue ?? 0));
    const purTax = round2(taxSum(m.purchaseTally) - taxSum(m.creditNoteTally));
    const purDiff = round2(net2bTax - purTax);
    const rcmDecl = taxSum(m.rcmDeclared3b);
    const rcmClaim = taxSum(m.rcmClaimed3b);
    const rcmDiff = round2(rcmDecl - rcmClaim);

    const isWarn = itcDiff < -10 || Math.abs(rcmDiff) > 10;
    const note = isWarn
      ? itcDiff < -10
        ? 'Excess Net 3B ITC vs 2B Net (DRC-03 check)'
        : 'RCM Declared vs Claimed mismatch'
      : itcDiff > 10
        ? rev4bTax > 0
          ? 'Unclaimed 2B / Rule 38,42,43 & 17(5) Reversal in Table 7'
          : 'Unclaimed 2B ITC (check Table 8C/8E)'
        : rev4bTax > 0
          ? 'Aligned · Reversal in Table 7'
          : 'ITC & RCM aligned';
    const bg = isWarn ? 'FFFFF1F2' : itcDiff > 10 ? 'FFFFFBEB' : undefined;

    s.getCell(`B${r}`).value = m.monthLabel;
    styleDataCell(s.getCell(`B${r}`), false, false, bg);
    s.getCell(`C${r}`).value = b2bTax;
    styleDataCell(s.getCell(`C${r}`), true, false, bg);
    s.getCell(`D${r}`).value = cdnrTax;
    styleDataCell(s.getCell(`D${r}`), true, false, bg);
    setFormulaWithResult(s.getCell(`E${r}`), `C${r}-D${r}`, net2bTax);
    styleDataCell(s.getCell(`E${r}`), true, true, bg);
    s.getCell(`F${r}`).value = itc3bTax;
    styleDataCell(s.getCell(`F${r}`), true, false, bg);
    s.getCell(`G${r}`).value = rev4bTax;
    styleDataCell(s.getCell(`G${r}`), true, rev4bTax !== 0, bg);
    setFormulaWithResult(s.getCell(`H${r}`), `F${r}-G${r}`, net3bTax);
    styleDataCell(s.getCell(`H${r}`), true, true, bg ?? 'FFECFDF5');
    setFormulaWithResult(s.getCell(`I${r}`), `E${r}-H${r}`, itcDiff);
    styleDataCell(s.getCell(`I${r}`), true, itcDiff !== 0, bg);
    s.getCell(`J${r}`).value = purTaxb;
    styleDataCell(s.getCell(`J${r}`), true, false, bg);
    s.getCell(`K${r}`).value = purTax;
    styleDataCell(s.getCell(`K${r}`), true, false, bg);
    setFormulaWithResult(s.getCell(`L${r}`), `E${r}-K${r}`, purDiff);
    styleDataCell(s.getCell(`L${r}`), true, purDiff !== 0, bg);
    s.getCell(`M${r}`).value = rcmDecl;
    styleDataCell(s.getCell(`M${r}`), true, false, bg);
    s.getCell(`N${r}`).value = rcmClaim;
    styleDataCell(s.getCell(`N${r}`), true, false, bg);
    setFormulaWithResult(s.getCell(`O${r}`), `M${r}-N${r}`, rcmDiff);
    styleDataCell(s.getCell(`O${r}`), true, rcmDiff !== 0, bg);
    s.getCell(`P${r}`).value = note;
    styleDataCell(s.getCell(`P${r}`), false, false, bg);

    [b2bTax, cdnrTax, net2bTax, itc3bTax, rev4bTax, net3bTax, itcDiff, purTaxb, purTax, purDiff, rcmDecl, rcmClaim, rcmDiff].forEach(
      (v, idx) => {
        sums[idx] = round2(sums[idx] + v);
      },
    );
    r++;
  }

  const lastRow = Math.max(5, r - 1);
  s.getCell(`B${r}`).value = 'GRAND TOTAL';
  styleDataCell(s.getCell(`B${r}`), false, true, 'FFE2E8F0');
  ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O'].forEach((col, idx) => {
    setFormulaWithResult(s.getCell(`${col}${r}`), `SUM(${col}5:${col}${lastRow})`, sums[idx]);
    styleDataCell(s.getCell(`${col}${r}`), true, true, 'FFE2E8F0');
  });
  s.getCell(`P${r}`).value = 'Annual ITC (Net 4B) & RCM Totals';
  styleDataCell(s.getCell(`P${r}`), false, true, 'FFE2E8F0');

  if (table8aRegister) {
    const r8a = r + 2;
    s.mergeCells(`B${r8a}:P${r8a}`);
    s.getCell(`B${r8a}`).value = 'ANNUAL TABLE 8A REGISTER vs GSTR-2B & GSTR-3B NET ITC TIE-OUT';
    styleHeaderCell(s.getCell(`B${r8a}`), 'FF1E293B');

    const rInfo = r8a + 1;
    const net8aTax = taxSum(table8aRegister.netAvailable8a);
    const ineligTax = taxSum(table8aRegister.ineligible);
    s.getCell(`B${rInfo}`).value = 'Table 8A Net Eligible ITC';
    styleDataCell(s.getCell(`B${rInfo}`), false, true);
    s.getCell(`C${rInfo}`).value = taxSum(table8aRegister.eligibleB2b);
    styleDataCell(s.getCell(`C${rInfo}`), true);
    s.getCell(`D${rInfo}`).value = taxSum(table8aRegister.creditNotes);
    styleDataCell(s.getCell(`D${rInfo}`), true);
    s.getCell(`E${rInfo}`).value = net8aTax;
    styleDataCell(s.getCell(`E${rInfo}`), true, true, 'FFF1F5F9');
    s.getCell(`F${rInfo}`).value = sums[3];
    styleDataCell(s.getCell(`F${rInfo}`), true);
    s.getCell(`G${rInfo}`).value = sums[4];
    styleDataCell(s.getCell(`G${rInfo}`), true);
    s.getCell(`H${rInfo}`).value = sums[5];
    styleDataCell(s.getCell(`H${rInfo}`), true, true, 'FFECFDF5');
    setFormulaWithResult(s.getCell(`I${rInfo}`), `E${rInfo}-H${rInfo}`, round2(net8aTax - sums[5]));
    styleDataCell(s.getCell(`I${rInfo}`), true, true, 'FFFEF3C7');
    s.getCell(`J${rInfo}`).value = table8aRegister.ineligible.taxableValue;
    styleDataCell(s.getCell(`J${rInfo}`), true);
    s.getCell(`K${rInfo}`).value = ineligTax;
    styleDataCell(s.getCell(`K${rInfo}`), true);
    s.getCell(`P${rInfo}`).value = 'Col I shows 8A Net minus 3B Net ITC (4A5-4B); Col K shows Blocked 8A Tax';
    styleDataCell(s.getCell(`P${rInfo}`), false);
  }

  cols.forEach((col, idx) => {
    s.getColumn(col).width = idx === 0 ? 22 : idx === cols.length - 1 ? 40 : 16;
  });
  s.getColumn('A').width = 4;

  return ITC_RCM_SHEET_NAME;
}

function writeItcReversalSheet(wb: ExcelJS.Workbook, months: MonthlyGstRecord[]): string {
  const existing = wb.getWorksheet(REVERSAL_SHEET_NAME);
  if (existing) wb.removeWorksheet(existing.id);

  const s = wb.addWorksheet(REVERSAL_SHEET_NAME);
  s.mergeCells('B2:K2');
  s.getCell('B2').value =
    'ITC REVERSAL SCHEDULE (RULES 38, 42, 43 & SEC 17(5)) & NET-OFF GSTR-3B ITC — FY 2025-26';
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  // Table 1: Monthly Tax Summary
  const hdr1 = [
    'Month',
    '3B Gross 4(A)(5) Tax',
    'Less: 4(B)(1) Rules 38,42,43 & 17(5)',
    'Less: 4(B)(2) Others',
    'Total Reversed 4(B)',
    'Net-Off GSTR-3B ITC (4A5 - 4B)',
    'GSTR-2B Net ITC',
    'Diff (2B Net - 3B Gross)',
    'Diff (2B Net - 3B Net)',
    'GSTR-9 Table 7 & 8D Audit Note',
  ];
  const cols1 = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K'];
  cols1.forEach((col, idx) => {
    s.getCell(`${col}4`).value = hdr1[idx];
    styleHeaderCell(s.getCell(`${col}4`), 'FF334155');
  });

  const taxSum = (b: TaxBreakdown | null | undefined) => (b ? round2(b.igst + b.cgst + b.sgst) : 0);
  let r = 5;
  const sums1 = new Array<number>(8).fill(0);

  for (const m of months) {
    const gross4a5 = taxSum(m.inwardGstr3bItc);
    const rev4b1 = taxSum(m.itcReversed4b1);
    const rev4b2 = taxSum(m.itcReversed4b2);
    const totalRev = round2(rev4b1 + rev4b2);
    const net3b = round2(gross4a5 - totalRev);
    const net2b = round2(taxSum(m.inwardGstr2b) - taxSum(m.creditNote2b));
    const diffGross = round2(net2b - gross4a5);
    const diffNet = round2(net2b - net3b);

    const hasRev = totalRev !== 0;
    const note = hasRev
      ? `Reversed ₹${rev4b1.toLocaleString('en-IN')} under Rules 38,42,43/Sec 17(5)${rev4b2 ? ` + ₹${rev4b2.toLocaleString('en-IN')} Others` : ''} · Report in GSTR-9 Table 7`
      : 'No Table 4(B) reversal in GSTR-3B';
    const rowBg = hasRev ? 'FFECFDF5' : undefined;

    s.getCell(`B${r}`).value = m.monthLabel;
    styleDataCell(s.getCell(`B${r}`), false, false, rowBg);
    s.getCell(`C${r}`).value = gross4a5;
    styleDataCell(s.getCell(`C${r}`), true, false, rowBg);
    s.getCell(`D${r}`).value = rev4b1;
    styleDataCell(s.getCell(`D${r}`), true, rev4b1 !== 0, hasRev ? 'FFFFF1F2' : rowBg);
    s.getCell(`E${r}`).value = rev4b2;
    styleDataCell(s.getCell(`E${r}`), true, rev4b2 !== 0, rowBg);
    setFormulaWithResult(s.getCell(`F${r}`), `D${r}+E${r}`, totalRev);
    styleDataCell(s.getCell(`F${r}`), true, totalRev !== 0, hasRev ? 'FFFFF1F2' : rowBg);
    setFormulaWithResult(s.getCell(`G${r}`), `C${r}-F${r}`, net3b);
    styleDataCell(s.getCell(`G${r}`), true, true, 'FFECFDF5');
    s.getCell(`H${r}`).value = net2b;
    styleDataCell(s.getCell(`H${r}`), true, false, rowBg);
    setFormulaWithResult(s.getCell(`I${r}`), `H${r}-C${r}`, diffGross);
    styleDataCell(s.getCell(`I${r}`), true, diffGross !== 0, rowBg);
    setFormulaWithResult(s.getCell(`J${r}`), `H${r}-G${r}`, diffNet);
    styleDataCell(s.getCell(`J${r}`), true, diffNet !== 0, diffNet < -10 ? 'FFFFF1F2' : rowBg);
    s.getCell(`K${r}`).value = note;
    styleDataCell(s.getCell(`K${r}`), false, false, rowBg);

    [gross4a5, rev4b1, rev4b2, totalRev, net3b, net2b, diffGross, diffNet].forEach((v, idx) => {
      sums1[idx] = round2(sums1[idx] + v);
    });
    r++;
  }

  const lastRow1 = Math.max(5, r - 1);
  s.getCell(`B${r}`).value = 'GRAND TOTAL (FY 2025-26)';
  styleDataCell(s.getCell(`B${r}`), false, true, 'FFE2E8F0');
  ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'].forEach((col, idx) => {
    setFormulaWithResult(s.getCell(`${col}${r}`), `SUM(${col}5:${col}${lastRow1})`, sums1[idx]);
    styleDataCell(s.getCell(`${col}${r}`), true, true, col === 'G' ? 'FFD1FAE5' : 'FFE2E8F0');
  });
  s.getCell(`K${r}`).value = 'Annual Total: Gross 4(A)(5) - 4(B) Reversals = Net-Off 3B ITC';
  styleDataCell(s.getCell(`K${r}`), false, true, 'FFE2E8F0');

  // Table 2: Tax-Head Breakup (IGST / CGST / SGST) matching GSTR-3B Table 4(A)(5), 4(B)(1), 4(B)(2) & 4(C) Net ITC
  let r2 = r + 3;
  s.mergeCells(`B${r2}:N${r2}`);
  s.getCell(`B${r2}`).value =
    'HEAD-WISE ITC REVERSAL (RULES 38, 42, 43 & SEC 17(5)) & NET-OFF GSTR-3B ITC BREAKUP (IGST / CGST / SGST)';
  styleHeaderCell(s.getCell(`B${r2}`), 'FF1E293B');
  r2++;

  const hdr2 = [
    'Month',
    '4(A)(5) IGST',
    '4(A)(5) CGST',
    '4(A)(5) SGST',
    '4(B)(1) Rules 38/42/43 & 17(5) IGST',
    '4(B)(1) Rules 38/42/43 & 17(5) CGST',
    '4(B)(1) Rules 38/42/43 & 17(5) SGST',
    '4(B)(2) Others IGST',
    '4(B)(2) Others CGST',
    '4(B)(2) Others SGST',
    'Net-Off 3B ITC IGST',
    'Net-Off 3B ITC CGST',
    'Net-Off 3B ITC SGST',
  ];
  const cols2 = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N'];
  cols2.forEach((col, idx) => {
    s.getCell(`${col}${r2}`).value = hdr2[idx];
    styleHeaderCell(s.getCell(`${col}${r2}`), 'FF334155');
  });
  r2++;

  const firstRow2 = r2;
  const sums2 = new Array<number>(12).fill(0);
  for (const m of months) {
    const g = m.inwardGstr3bItc ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
    const r1 = m.itcReversed4b1 ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
    const r2v = m.itcReversed4b2 ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
    const netI = round2(g.igst - r1.igst - r2v.igst);
    const netC = round2(g.cgst - r1.cgst - r2v.cgst);
    const netS = round2(g.sgst - r1.sgst - r2v.sgst);

    s.getCell(`B${r2}`).value = m.monthLabel;
    styleDataCell(s.getCell(`B${r2}`), false);
    const vals = [g.igst, g.cgst, g.sgst, r1.igst, r1.cgst, r1.sgst, r2v.igst, r2v.cgst, r2v.sgst];
    vals.forEach((v, idx) => {
      const col = cols2[idx + 1];
      s.getCell(`${col}${r2}`).value = round2(v);
      styleDataCell(s.getCell(`${col}${r2}`), true);
      sums2[idx] = round2(sums2[idx] + v);
    });
    setFormulaWithResult(s.getCell(`L${r2}`), `C${r2}-F${r2}-I${r2}`, netI);
    styleDataCell(s.getCell(`L${r2}`), true, true, 'FFECFDF5');
    setFormulaWithResult(s.getCell(`M${r2}`), `D${r2}-G${r2}-J${r2}`, netC);
    styleDataCell(s.getCell(`M${r2}`), true, true, 'FFECFDF5');
    setFormulaWithResult(s.getCell(`N${r2}`), `E${r2}-H${r2}-K${r2}`, netS);
    styleDataCell(s.getCell(`N${r2}`), true, true, 'FFECFDF5');
    sums2[9] = round2(sums2[9] + netI);
    sums2[10] = round2(sums2[10] + netC);
    sums2[11] = round2(sums2[11] + netS);
    r2++;
  }

  const lastRow2 = Math.max(firstRow2, r2 - 1);
  s.getCell(`B${r2}`).value = 'GRAND TOTAL (HEAD-WISE)';
  styleDataCell(s.getCell(`B${r2}`), false, true, 'FFE2E8F0');
  cols2.slice(1).forEach((col, idx) => {
    setFormulaWithResult(s.getCell(`${col}${r2}`), `SUM(${col}${firstRow2}:${col}${lastRow2})`, sums2[idx]);
    styleDataCell(
      s.getCell(`${col}${r2}`),
      true,
      true,
      col === 'L' || col === 'M' || col === 'N' ? 'FFD1FAE5' : 'FFE2E8F0',
    );
  });

  ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N'].forEach((col, idx) => {
    s.getColumn(col).width = idx === 0 ? 22 : col === 'K' ? 22 : 17;
  });
  s.getColumn('A').width = 4;

  return REVERSAL_SHEET_NAME;
}

function writePortalTaxComparisonSheet(
  wb: ExcelJS.Workbook,
  summary: TaxLiabilityComparisonSummary,
): string {
  const existing = wb.getWorksheet(PORTAL_COMP_SHEET_NAME);
  if (existing) wb.removeWorksheet(existing.id);

  const s = wb.addWorksheet(PORTAL_COMP_SHEET_NAME);
  s.mergeCells('B2:P2');
  s.getCell('B2').value = `GST PORTAL TAX LIABILITIES & ITC COMPARISON SCHEDULE — FY ${summary.financialYear}${summary.gstin ? ` (${summary.gstin})` : ''}`;
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  const headers = [
    'Tax Period',
    'GSTR-1/2B Liability Tax',
    'GSTR-3B Paid Tax',
    'Shortfall/Excess (Liab)',
    'Outward 3B (3.1a)',
    'Outward GSTR-1',
    'RCM 3B (3.1d)',
    'RCM 2B Auto-Drafted',
    'RCM ITC Claimed (4A3)',
    '2B Non-RCM ITC',
    '3B Gross ITC (Excl Rev)',
    'ITC Reversed 4(B)',
    '3B Net ITC (Incl Rev)',
    'Net ITC Diff (3B Net - 2B)',
    'Cumulative Net ITC Diff',
    'DRC-03 Paid',
  ];
  const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q'];
  s.unMergeCells('B2:P2');
  s.mergeCells('B2:Q2');
  cols.forEach((col, i) => {
    s.getCell(`${col}4`).value = headers[i];
    styleHeaderCell(s.getCell(`${col}4`), 'FF334155');
  });

  const taxSum = (b: TaxBreakdown) => round2(b.igst + b.cgst + b.sgst);
  let r = 5;
  let cumNetItcDiff = 0;
  const sums = new Array<number>(15).fill(0);

  for (const m of summary.months) {
    const l1 = taxSum(m.summaryLiability1);
    const p3 = taxSum(m.summaryPaid3b);
    const liabDiff = round2(p3 - l1);
    const o3 = taxSum(m.outward3b);
    const o1 = taxSum(m.outward1);
    const rcm3 = taxSum(m.rcm3b);
    const rcm2 = taxSum(m.rcm2b);
    const rcm4a3 = taxSum(m.rcmItcClaimed3b);
    const itc2b = taxSum(m.itc2bNonRcm);
    const itc3Ex = taxSum(m.itc3bExclReversal);
    const rev4b = taxSum(m.itcReversed4bDerived);
    const itc3Net = taxSum(m.itc3bConsideringReversal);
    const netItcDiff = round2(itc3Net - itc2b);
    cumNetItcDiff = round2(cumNetItcDiff + netItcDiff);
    const drc = taxSum(m.drc03Paid);

    const hasRev = rev4b !== 0;
    const bg = liabDiff < -10 ? 'FFFFF1F2' : hasRev ? 'FFECFDF5' : undefined;

    s.getCell(`B${r}`).value = m.monthLabel;
    styleDataCell(s.getCell(`B${r}`), false, false, bg);
    const vals = [l1, p3, liabDiff, o3, o1, rcm3, rcm2, rcm4a3, itc2b, itc3Ex, rev4b, itc3Net, netItcDiff, cumNetItcDiff, drc];
    vals.forEach((v, i) => {
      const col = cols[i + 1];
      if (col === 'E') setFormulaWithResult(s.getCell(`${col}${r}`), `D${r}-C${r}`, v);
      else if (col === 'N') setFormulaWithResult(s.getCell(`${col}${r}`), `L${r}-M${r}`, v);
      else if (col === 'O') setFormulaWithResult(s.getCell(`${col}${r}`), `N${r}-K${r}`, v);
      else s.getCell(`${col}${r}`).value = v;
      styleDataCell(s.getCell(`${col}${r}`), true, col === 'N' || (col === 'M' && v !== 0), bg);
      if (i < 13 || i === 14) sums[i] = round2(sums[i] + v);
    });
    sums[13] = cumNetItcDiff;
    r++;
  }

  const lastRow = Math.max(5, r - 1);
  s.getCell(`B${r}`).value = 'TOTAL (FY)';
  styleDataCell(s.getCell(`B${r}`), false, true, 'FFE2E8F0');
  cols.slice(1).forEach((col, i) => {
    if (col === 'P') {
      s.getCell(`${col}${r}`).value = cumNetItcDiff;
    } else {
      setFormulaWithResult(s.getCell(`${col}${r}`), `SUM(${col}5:${col}${lastRow})`, sums[i]);
    }
    styleDataCell(s.getCell(`${col}${r}`), true, true, col === 'N' ? 'FFD1FAE5' : 'FFE2E8F0');
  });

  cols.forEach((col, idx) => {
    s.getColumn(col).width = idx === 0 ? 18 : 18;
  });
  s.getColumn('A').width = 4;

  return PORTAL_COMP_SHEET_NAME;
}

function writeVendorRecoSheet(wb: ExcelJS.Workbook, vendors: VendorRecoSummaryItem[]): string {
  const existing = wb.getWorksheet(VENDOR_SHEET_NAME);
  if (existing) wb.removeWorksheet(existing.id);

  const s = wb.addWorksheet(VENDOR_SHEET_NAME);
  s.mergeCells('B2:O2');
  s.getCell('B2').value = 'VENDOR-WISE ITC & TABLE 8A RECONCILIATION (BY SUPPLIER GSTIN / PARTY)';
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  const headers = [
    'Supplier GSTIN',
    'Party / Legal Name',
    'Status',
    'Tx Count',
    'Tally Taxable',
    'Tally Tax',
    '2B Net Taxable',
    '2B Net Tax',
    '8A Eligible Taxable',
    '8A Eligible Tax',
    '8A Ineligible Tax',
    'Taxable Diff',
    'Tax Diff',
    'Recommended Vendor Action',
  ];
  const cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O'];
  cols.forEach((col, i) => {
    s.getCell(`${col}4`).value = headers[i];
    styleHeaderCell(s.getCell(`${col}4`), 'FF334155');
  });

  const statusText: Record<VendorRecoSummaryItem['status'], string> = {
    matched: 'MATCHED',
    excess_in_books: 'EXCESS IN BOOKS',
    missing_in_books: 'MISSING IN BOOKS',
    ineligible_only: 'INELIGIBLE (8A)',
    mismatch: 'MISMATCH',
  };

  let r = 5;
  const sums = new Array<number>(10).fill(0);

  for (const v of vendors) {
    const bg =
      v.status === 'matched'
        ? undefined
        : v.status === 'missing_in_books' || v.status === 'mismatch'
          ? 'FFFFF1F2'
          : 'FFFFFBEB';

    s.getCell(`B${r}`).value = v.gstin;
    styleDataCell(s.getCell(`B${r}`), false, false, bg);
    s.getCell(`C${r}`).value = v.partyName;
    styleDataCell(s.getCell(`C${r}`), false, true, bg);
    s.getCell(`D${r}`).value = statusText[v.status];
    styleDataCell(s.getCell(`D${r}`), false, true, bg);
    s.getCell(`E${r}`).value = v.txCount;
    styleDataCell(s.getCell(`E${r}`), true, false, bg);
    s.getCell(`F${r}`).value = v.tallyTaxable;
    styleDataCell(s.getCell(`F${r}`), true, false, bg);
    s.getCell(`G${r}`).value = v.tallyTax;
    styleDataCell(s.getCell(`G${r}`), true, false, bg);
    s.getCell(`H${r}`).value = v.portal2bTaxable;
    styleDataCell(s.getCell(`H${r}`), true, false, bg);
    s.getCell(`I${r}`).value = v.portal2bTax;
    styleDataCell(s.getCell(`I${r}`), true, false, bg);
    s.getCell(`J${r}`).value = v.table8aEligibleTaxable;
    styleDataCell(s.getCell(`J${r}`), true, false, bg);
    s.getCell(`K${r}`).value = v.table8aEligibleTax;
    styleDataCell(s.getCell(`K${r}`), true, false, bg);
    s.getCell(`L${r}`).value = v.table8aIneligibleTax;
    styleDataCell(s.getCell(`L${r}`), true, false, bg);
    s.getCell(`M${r}`).value = v.taxableDiff;
    styleDataCell(s.getCell(`M${r}`), true, v.taxableDiff !== 0, bg);
    s.getCell(`N${r}`).value = v.taxDiff;
    styleDataCell(s.getCell(`N${r}`), true, v.taxDiff !== 0, bg);
    s.getCell(`O${r}`).value = v.actionNote;
    styleDataCell(s.getCell(`O${r}`), false, false, bg);

    [
      v.txCount,
      v.tallyTaxable,
      v.tallyTax,
      v.portal2bTaxable,
      v.portal2bTax,
      v.table8aEligibleTaxable,
      v.table8aEligibleTax,
      v.table8aIneligibleTax,
      v.taxableDiff,
      v.taxDiff,
    ].forEach((val, idx) => {
      sums[idx] = round2(sums[idx] + val);
    });
    r++;
  }

  const lastRow = Math.max(5, r - 1);
  s.getCell(`B${r}`).value = 'GRAND TOTAL';
  styleDataCell(s.getCell(`B${r}`), false, true, 'FFE2E8F0');
  s.getCell(`C${r}`).value = `${vendors.length} Supplier(s)`;
  styleDataCell(s.getCell(`C${r}`), false, true, 'FFE2E8F0');
  s.getCell(`D${r}`).value = `${vendors.filter((v) => v.status !== 'matched').length} Action(s)`;
  styleDataCell(s.getCell(`D${r}`), false, true, 'FFE2E8F0');
  ['E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N'].forEach((col, idx) => {
    setFormulaWithResult(s.getCell(`${col}${r}`), `SUM(${col}5:${col}${lastRow})`, sums[idx]);
    styleDataCell(s.getCell(`${col}${r}`), true, true, 'FFE2E8F0');
  });
  s.getCell(`O${r}`).value = 'Ties to Transaction Mismatch Report Grand Total';
  styleDataCell(s.getCell(`O${r}`), false, true, 'FFE2E8F0');

  const widths: Record<string, number> = {
    A: 4,
    B: 20,
    C: 28,
    D: 18,
    E: 10,
    F: 15,
    G: 14,
    H: 15,
    I: 14,
    J: 17,
    K: 14,
    L: 16,
    M: 15,
    N: 14,
    O: 48,
  };
  Object.entries(widths).forEach(([col, w]) => {
    s.getColumn(col).width = w;
  });

  return VENDOR_SHEET_NAME;
}

function writeDrc03ChecklistSheet(wb: ExcelJS.Workbook, checks: Drc03ActionItem[]): string {
  const existing = wb.getWorksheet(DRC03_SHEET_NAME);
  if (existing) wb.removeWorksheet(existing.id);

  const s = wb.addWorksheet(DRC03_SHEET_NAME);
  s.mergeCells('B2:G2');
  s.getCell('B2').value = 'GSTR-9 PRE-FILING & DRC-03 LIABILITY CHECKLIST';
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  ['Category', 'Audit Check', 'Status', 'Tax Impact (₹)', 'Severity', 'Recommended Action Before Filing GSTR-9'].forEach(
    (lbl, idx) => {
      const col = ['B', 'C', 'D', 'E', 'F', 'G'][idx];
      s.getCell(`${col}4`).value = lbl;
      styleHeaderCell(s.getCell(`${col}4`), 'FF334155');
    },
  );

  let r = 5;
  for (const c of checks) {
    const bg = c.severity === 'critical' ? 'FFFFF1F2' : c.severity === 'minor' ? 'FFFFFBEB' : undefined;
    s.getCell(`B${r}`).value = c.category;
    styleDataCell(s.getCell(`B${r}`), false, true, bg);
    s.getCell(`C${r}`).value = c.checkTitle;
    styleDataCell(s.getCell(`C${r}`), false, false, bg);
    s.getCell(`D${r}`).value = c.statusLabel;
    styleDataCell(s.getCell(`D${r}`), false, true, bg);
    s.getCell(`E${r}`).value = c.amountImpact;
    styleDataCell(s.getCell(`E${r}`), true, c.amountImpact !== 0, bg);
    s.getCell(`F${r}`).value = c.severity.toUpperCase();
    styleDataCell(s.getCell(`F${r}`), false, true, bg);
    s.getCell(`G${r}`).value = c.recommendedAction;
    styleDataCell(s.getCell(`G${r}`), false, false, bg);
    r++;
  }

  const widths: Record<string, number> = {
    A: 4,
    B: 26,
    C: 42,
    D: 24,
    E: 16,
    F: 12,
    G: 62,
  };
  Object.entries(widths).forEach(([col, w]) => {
    s.getColumn(col).width = w;
  });

  return DRC03_SHEET_NAME;
}

function writeGstr9Sheet(
  wb: ExcelJS.Workbook,
  comparisonSheetName: string,
  payload: Gstr9WorkbookPayload,
): string {
  const existing = wb.getWorksheet(GSTR9_SHEET_NAME);
  if (existing) {
    wb.removeWorksheet(existing.id);
  }
  const s = wb.addWorksheet(GSTR9_SHEET_NAME);
  const compRef = `'${comparisonSheetName.replace(/'/g, "''")}'`;

  s.mergeCells('B2:H2');
  s.getCell('B2').value = 'GSTR-9 ANNUAL RETURN & TABLE 8A RECONCILIATION — FY 2025-26';
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  // Section 1: GSTR-9 Filing Table Summary
  s.mergeCells('B4:H4');
  s.getCell('B4').value = '1. GSTR-9 Table Summary & Annual Comparison Sheet Totals';
  styleHeaderCell(s.getCell('B4'), 'FF1E293B');

  const hdr1 = ['GSTR-9 Ref / Source', 'Particulars', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'TOTAL'];
  ['B', 'C', 'D', 'E', 'F', 'G', 'H'].forEach((col, idx) => {
    const cell = s.getCell(`${col}5`);
    cell.value = hdr1[idx];
    styleHeaderCell(cell, 'FF334155');
  });

  const sys = payload.gstr9System;
  const reg8a = payload.table8aRegister;

  interface RowDef {
    ref: string;
    label: string;
    data: TaxBreakdown | null;
    formulaRow?: boolean;
    formulaCols?: Record<string, string>;
  }

  const rows1: RowDef[] = [
    { ref: 'Comp. Sheet (G19)', label: 'Annual Sales As per GSTR-3B (3.1a)', data: null, formulaCols: { D: `${compRef}!C19`, E: `${compRef}!D19`, F: `${compRef}!E19`, G: `${compRef}!F19` } },
    { ref: 'Comp. Sheet (N19)', label: 'Annual Sales As per GSTR-1', data: null, formulaCols: { D: `${compRef}!J19`, E: `${compRef}!K19`, F: `${compRef}!L19`, G: `${compRef}!M19` } },
    { ref: 'Comp. Sheet (U19)', label: 'Annual Sales As per Tally', data: null, formulaCols: { D: `${compRef}!Q19`, E: `${compRef}!R19`, F: `${compRef}!S19`, G: `${compRef}!T19` } },
    { ref: 'GSTR-9 Table 4N', label: 'System GSTR-9 Outward Taxable Supplies', data: sys?.table4Outward ?? null },
    { ref: 'GSTR-9 Table 5M', label: 'System GSTR-9 Exempt / Nil / Non-GST Supplies', data: sys?.table5Exempt ?? null },
    { ref: 'Comp. Sheet (G54)', label: 'Annual GSTR-3B All Other ITC (4A5)', data: null, formulaCols: { D: `${compRef}!C54`, E: `${compRef}!D54`, F: `${compRef}!E54`, G: `${compRef}!F54` } },
    { ref: 'GSTR-9 Table 6A', label: 'System GSTR-9 Total ITC Availed (3B)', data: sys?.table6aItc3b ?? null },
    { ref: 'GSTR-9 Table 6O', label: 'System GSTR-9 Total ITC Classified (6B–6H)', data: sys?.table6bInputsItc ?? null },
    { ref: 'GSTR-9 Table 8A', label: 'System GSTR-9 Auto-Drafted ITC (8A)', data: sys?.table8aAutoItc ?? null },
    { ref: '8A Register Net', label: '8A Register Net Eligible (B2B - CDNR)', data: reg8a?.netAvailable8a ?? null },
    { ref: '8A Register Inelig.', label: '8A Register Ineligible / Blocked Rows', data: reg8a?.ineligible ?? null },
    { ref: 'GSTR-9 Table 8D', label: 'Computed Table 8D Diff (8A Register Net - Table 6A)', data: null, formulaCols: { D: '0', E: 'E15-E12', F: 'F15-F12', G: 'G15-G12' } },
    { ref: 'GSTR-9 Table 9', label: 'Tax Payable as Declared in Returns', data: sys?.table9TaxPayable ?? null },
    { ref: 'GSTR-9 Table 9 (ITC)', label: 'Tax Paid Through ITC', data: sys?.table9TaxPaidItc ?? null },
    { ref: 'GSTR-9 Table 9 (Cash)', label: 'Tax Paid Through Cash', data: sys?.table9TaxPaidCash ?? null },
  ];

  rows1.forEach((def, idx) => {
    const r = 6 + idx;
    s.getCell(`B${r}`).value = def.ref;
    styleDataCell(s.getCell(`B${r}`), false, true);
    s.getCell(`C${r}`).value = def.label;
    styleDataCell(s.getCell(`C${r}`), false);

    if (def.formulaCols) {
      ['D', 'E', 'F', 'G'].forEach((col) => {
        const f = def.formulaCols![col];
        s.getCell(`${col}${r}`).value = f === '0' ? 0 : { formula: f };
        styleDataCell(s.getCell(`${col}${r}`), true);
      });
    } else {
      const vals = def.data ? [def.data.taxableValue, def.data.igst, def.data.cgst, def.data.sgst] : [0, 0, 0, 0];
      ['D', 'E', 'F', 'G'].forEach((col, cIdx) => {
        s.getCell(`${col}${r}`).value = Math.round((vals[cIdx] || 0) * 100) / 100;
        styleDataCell(s.getCell(`${col}${r}`), true);
      });
    }
    s.getCell(`H${r}`).value = { formula: `SUM(D${r}:G${r})` };
    styleDataCell(s.getCell(`H${r}`), true, true, 'FFF1F5F9');
  });

  // Section 2: GSTR-9 Cross-Source Reconciliation Checks
  let nextRow = 6 + rows1.length + 2;
  s.mergeCells(`B${nextRow}:I${nextRow}`);
  s.getCell(`B${nextRow}`).value = '2. GSTR-9 Filing Reconciliation & Table 8A Audit';
  styleHeaderCell(s.getCell(`B${nextRow}`), 'FF1E293B');
  nextRow++;

  const hdr2 = ['Table Ref', 'Check', 'Status', 'Taxable Δ', 'IGST Δ', 'CGST Δ', 'SGST Δ', 'Suggested GSTR-9 Action'];
  ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'].forEach((col, idx) => {
    const cell = s.getCell(`${col}${nextRow}`);
    cell.value = hdr2[idx];
    styleHeaderCell(cell, 'FF334155');
  });
  nextRow++;

  const recoLines = payload.gstr9RecoLines ?? [];
  if (recoLines.length === 0) {
    s.mergeCells(`B${nextRow}:I${nextRow}`);
    s.getCell(`B${nextRow}`).value = 'Upload 8A Register, GSTR-9 System Summary, or monthly returns to compute GSTR-9 filing checks.';
    styleDataCell(s.getCell(`B${nextRow}`), false);
    nextRow++;
  } else {
    recoLines.forEach((line) => {
      const statusLabel = line.severity === 'match' ? 'MATCHED' : line.severity === 'minor' ? 'ROUNDING' : 'ACTION REQUIRED';
      s.getCell(`B${nextRow}`).value = line.tableRef;
      styleDataCell(s.getCell(`B${nextRow}`), false, true);
      s.getCell(`C${nextRow}`).value = line.title;
      styleDataCell(s.getCell(`C${nextRow}`), false);
      s.getCell(`D${nextRow}`).value = statusLabel;
      styleDataCell(s.getCell(`D${nextRow}`), false, true);
      s.getCell(`E${nextRow}`).value = line.taxableDiff;
      styleDataCell(s.getCell(`E${nextRow}`), true);
      s.getCell(`F${nextRow}`).value = line.igstDiff;
      styleDataCell(s.getCell(`F${nextRow}`), true);
      s.getCell(`G${nextRow}`).value = line.cgstDiff;
      styleDataCell(s.getCell(`G${nextRow}`), true);
      s.getCell(`H${nextRow}`).value = line.sgstDiff;
      styleDataCell(s.getCell(`H${nextRow}`), true);
      s.getCell(`I${nextRow}`).value = line.suggestedFilingAction;
      styleDataCell(s.getCell(`I${nextRow}`), false);
      nextRow++;
    });
  }

  // Section 3: Table 8A Sheet Breakdown (if present)
  if (reg8a && reg8a.sheetBreakdown.length > 0) {
    nextRow += 1;
    s.mergeCells(`B${nextRow}:E${nextRow}`);
    s.getCell(`B${nextRow}`).value = '3. Table 8A Register Breakdown by Sheet';
    styleHeaderCell(s.getCell(`B${nextRow}`), 'FF1E293B');
    nextRow++;

    ['Sheet Name', 'Rows', 'Net Taxable Value', 'Net Total Tax'].forEach((lbl, idx) => {
      const col = ['B', 'C', 'D', 'E'][idx];
      s.getCell(`${col}${nextRow}`).value = lbl;
      styleHeaderCell(s.getCell(`${col}${nextRow}`), 'FF334155');
    });
    nextRow++;

    reg8a.sheetBreakdown.forEach((sb) => {
      s.getCell(`B${nextRow}`).value = sb.sheetName;
      styleDataCell(s.getCell(`B${nextRow}`), false, true);
      s.getCell(`C${nextRow}`).value = sb.rows;
      styleDataCell(s.getCell(`C${nextRow}`), true);
      s.getCell(`D${nextRow}`).value = sb.taxableValue;
      styleDataCell(s.getCell(`D${nextRow}`), true);
      s.getCell(`E${nextRow}`).value = sb.totalTax;
      styleDataCell(s.getCell(`E${nextRow}`), true);
      nextRow++;
    });
  }

  const widths: Record<string, number> = {
    A: 4,
    B: 22,
    C: 44,
    D: 16,
    E: 15,
    F: 15,
    G: 15,
    H: 17,
    I: 48,
  };
  Object.entries(widths).forEach(([col, w]) => {
    s.getColumn(col).width = w;
  });

  return GSTR9_SHEET_NAME;
}

function writeTable8ReconciliationSheet(
  wb: ExcelJS.Workbook,
  report: Table8ReconciliationReport,
): string {
  const existing = wb.getWorksheet(TABLE8_SHEET_NAME);
  if (existing) {
    wb.removeWorksheet(existing.id);
  }
  const s = wb.addWorksheet(TABLE8_SHEET_NAME);

  s.mergeCells('B2:I2');
  s.getCell('B2').value = `GSTR-9 TABLE 8 RECONCILIATION & WORKING PAPER BRIDGE (AUDIT & NOTICE DEFENSE) — FY ${report.financialYear}${report.gstin ? ` (${report.gstin})` : ''}`;
  styleHeaderCell(s.getCell('B2'), 'FF0F172A');
  s.getRow(2).height = 28;

  // SECTION 1: Core Table 8 Reconciliation Formula (GSTR-9)
  s.mergeCells('B4:I4');
  s.getCell('B4').value = '1. Core Table 8 Reconciliation Formula (GSTR-9)';
  styleHeaderCell(s.getCell('B4'), 'FF1E293B');

  const hdr1 = ['Table Row', 'Description', 'Source / Calculation', 'IGST', 'CGST', 'SGST', 'Cess', 'Total'];
  ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'].forEach((col, idx) => {
    const cell = s.getCell(`${col}5`);
    cell.value = hdr1[idx];
    styleHeaderCell(cell, 'FF334155');
  });

  const rowNumByCode = new Map<string, number>();
  let r = 6;
  report.coreFormulaRows.forEach((row) => {
    rowNumByCode.set(row.tableRow, r);
    const bg =
      row.highlight === 'total'
        ? 'FFFEE2E2'
        : row.highlight === 'alert'
          ? 'FFFEF3C7'
          : row.highlight === 'subtotal'
            ? 'FFF1F5F9'
            : undefined;
    const isBold = Boolean(row.highlight);

    s.getCell(`B${r}`).value = row.tableRow;
    styleDataCell(s.getCell(`B${r}`), false, true, bg);
    s.getCell(`C${r}`).value = row.description;
    styleDataCell(s.getCell(`C${r}`), false, isBold, bg);
    s.getCell(`D${r}`).value = row.sourceCalculation;
    styleDataCell(s.getCell(`D${r}`), false, false, bg);

    const heads: Array<{ col: string; key: 'igst' | 'cgst' | 'sgst' | 'cess' }> = [
      { col: 'E', key: 'igst' },
      { col: 'F', key: 'cgst' },
      { col: 'G', key: 'sgst' },
      { col: 'H', key: 'cess' },
    ];
    heads.forEach(({ col, key }) => {
      const cell = s.getCell(`${col}${r}`);
      const val = round2(row.amounts[key]);
      if (row.tableRow === '8D' && rowNumByCode.has('8A') && rowNumByCode.has('8B') && rowNumByCode.has('8C')) {
        const r8a = rowNumByCode.get('8A')!;
        const r8b = rowNumByCode.get('8B')!;
        const r8c = rowNumByCode.get('8C')!;
        setFormulaWithResult(cell, `ROUND(${col}${r8a}-(${col}${r8b}+${col}${r8c}),2)`, val);
      } else if (row.tableRow === '8I' && rowNumByCode.has('8G') && rowNumByCode.has('8H') && rowNumByCode.has('8H1')) {
        const r8g = rowNumByCode.get('8G')!;
        const r8h = rowNumByCode.get('8H')!;
        const r8h1 = rowNumByCode.get('8H1')!;
        setFormulaWithResult(cell, `ROUND(${col}${r8g}-(${col}${r8h}+${col}${r8h1}),2)`, val);
      } else if (row.tableRow === '8K' && rowNumByCode.has('8E') && rowNumByCode.has('8F') && rowNumByCode.has('8J')) {
        const r8e = rowNumByCode.get('8E')!;
        const r8f = rowNumByCode.get('8F')!;
        const r8j = rowNumByCode.get('8J')!;
        setFormulaWithResult(cell, `ROUND(${col}${r8e}+${col}${r8f}+${col}${r8j},2)`, val);
      } else {
        cell.value = val;
      }
      styleDataCell(cell, true, isBold, bg);
    });

    setFormulaWithResult(s.getCell(`I${r}`), `ROUND(SUM(E${r}:H${r}),2)`, round2(row.amounts.total));
    styleDataCell(s.getCell(`I${r}`), true, true, bg ?? 'FFF8FAFC');
    r++;
  });

  // SECTION 2: Working Paper Bridge Format (For Audit & Notice Defense)
  r += 1;
  s.mergeCells(`B${r}:H${r}`);
  s.getCell(`B${r}`).value = '2. Working Paper Bridge Format (For Audit & Notice Defense)';
  styleHeaderCell(s.getCell(`B${r}`), 'FF1E293B');
  r++;

  const hdrBridge = ['Reconciliation Particulars', 'IGST', 'CGST', 'SGST', 'Cess', 'Total', 'Audit / Defense Note'];
  ['B', 'C', 'D', 'E', 'F', 'G', 'H'].forEach((col, idx) => {
    const cell = s.getCell(`${col}${r}`);
    cell.value = hdrBridge[idx];
    styleHeaderCell(cell, 'FF334155');
  });
  r++;

  const bridgeRowMap = new Map<string, number>();
  const colToSec1Col: Record<string, string> = { C: 'E', D: 'F', E: 'G', F: 'H' };

  report.workingPaperBridge.forEach((bRow) => {
    bridgeRowMap.set(bRow.key, r);
    if (bRow.rowRole === 'section_header') {
      s.mergeCells(`B${r}:H${r}`);
      s.getCell(`B${r}`).value = bRow.particulars;
      styleDataCell(s.getCell(`B${r}`), false, true, 'FFE2E8F0');
      r++;
      return;
    }

    const bg =
      bRow.rowRole === 'unreconciled'
        ? report.isReconciledZero
          ? 'FFD1FAE5'
          : 'FFFEE2E2'
        : bRow.rowRole === 'net_diff'
          ? 'FFF1F5F9'
          : bRow.rowRole === 'base'
            ? 'FFF8FAFC'
            : undefined;
    const bold = bRow.rowRole === 'base' || bRow.rowRole === 'net_diff' || bRow.rowRole === 'unreconciled';

    s.getCell(`B${r}`).value = bRow.particulars;
    styleDataCell(s.getCell(`B${r}`), false, bold, bg);

    const headCols: Array<{ col: string; key: 'igst' | 'cgst' | 'sgst' | 'cess' }> = [
      { col: 'C', key: 'igst' },
      { col: 'D', key: 'cgst' },
      { col: 'E', key: 'sgst' },
      { col: 'F', key: 'cess' },
    ];
    headCols.forEach(({ col, key }) => {
      const cell = s.getCell(`${col}${r}`);
      const val = round2(bRow.amounts[key]);
      const sec1Col = colToSec1Col[col];
      if (bRow.key === 'bridge-8a' && rowNumByCode.has('8A')) {
        setFormulaWithResult(cell, `${sec1Col}${rowNumByCode.get('8A')}`, val);
      } else if (bRow.key === 'bridge-8b' && rowNumByCode.has('8B')) {
        setFormulaWithResult(cell, `${sec1Col}${rowNumByCode.get('8B')}`, val);
      } else if (bRow.key === 'bridge-8c' && rowNumByCode.has('8C')) {
        setFormulaWithResult(cell, `${sec1Col}${rowNumByCode.get('8C')}`, val);
      } else if (
        bRow.key === 'bridge-8d' &&
        bridgeRowMap.has('bridge-8a') &&
        bridgeRowMap.has('bridge-8b') &&
        bridgeRowMap.has('bridge-8c')
      ) {
        const ra = bridgeRowMap.get('bridge-8a')!;
        const rb = bridgeRowMap.get('bridge-8b')!;
        const rc = bridgeRowMap.get('bridge-8c')!;
        setFormulaWithResult(cell, `ROUND(${col}${ra}-(${col}${rb}+${col}${rc}),2)`, val);
      } else if (
        bRow.key === 'bridge-unrec' &&
        bridgeRowMap.has('bridge-8d') &&
        bridgeRowMap.has('bridge-1') &&
        bridgeRowMap.has('bridge-5')
      ) {
        const rd = bridgeRowMap.get('bridge-8d')!;
        const r1 = bridgeRowMap.get('bridge-1')!;
        const r5 = bridgeRowMap.get('bridge-5')!;
        setFormulaWithResult(cell, `ROUND(${col}${rd}-SUM(${col}${r1}:${col}${r5}),2)`, val);
      } else {
        cell.value = val;
      }
      styleDataCell(cell, true, bold, bg);
    });

    setFormulaWithResult(s.getCell(`G${r}`), `ROUND(SUM(C${r}:F${r}),2)`, round2(bRow.amounts.total));
    styleDataCell(s.getCell(`G${r}`), true, true, bg ?? 'FFF8FAFC');
    s.getCell(`H${r}`).value = bRow.note || '';
    styleDataCell(s.getCell(`H${r}`), false, bRow.rowRole === 'unreconciled', bg);
    r++;
  });

  // SECTION 3: Step-by-Step Reconciliation Workflow (8A vs 2B vs 3B & Books)
  r += 1;
  s.mergeCells(`B${r}:I${r}`);
  s.getCell(`B${r}`).value = '3. Step-by-Step Reconciliation Workflow (8A vs GSTR-2B vs Books & GSTR-3B)';
  styleHeaderCell(s.getCell(`B${r}`), 'FF1E293B');
  r++;

  const hdrWf = ['Step / Category', 'Particulars', 'Status', 'IGST', 'CGST', 'SGST', 'Total Tax', 'Audit Guidance / Action'];
  ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'].forEach((col, idx) => {
    const cell = s.getCell(`${col}${r}`);
    cell.value = hdrWf[idx];
    styleHeaderCell(cell, 'FF334155');
  });
  r++;

  report.workflowChecks.forEach((chk) => {
    const bg = chk.status === 'ok' ? 'FFECFDF5' : chk.status === 'attention' ? 'FFFEF3C7' : undefined;
    s.getCell(`B${r}`).value = chk.category;
    styleDataCell(s.getCell(`B${r}`), false, true, bg);
    s.getCell(`C${r}`).value = chk.particulars;
    styleDataCell(s.getCell(`C${r}`), false, false, bg);
    s.getCell(`D${r}`).value = chk.status.toUpperCase();
    styleDataCell(s.getCell(`D${r}`), false, true, bg);
    s.getCell(`E${r}`).value = round2(chk.igst);
    styleDataCell(s.getCell(`E${r}`), true, false, bg);
    s.getCell(`F${r}`).value = round2(chk.cgst);
    styleDataCell(s.getCell(`F${r}`), true, false, bg);
    s.getCell(`G${r}`).value = round2(chk.sgst);
    styleDataCell(s.getCell(`G${r}`), true, false, bg);
    s.getCell(`H${r}`).value = round2(chk.total);
    styleDataCell(s.getCell(`H${r}`), true, true, bg);
    s.getCell(`I${r}`).value = chk.auditGuidance;
    styleDataCell(s.getCell(`I${r}`), false, false, bg);
    r++;
  });

  // SECTION 4: 8A Register to GSTR-3B Net ITC Reconciliation Summary (CA Schedule)
  if (report.caSummaryRows && report.caSummaryRows.length > 0) {
    r += 1;
    s.mergeCells(`B${r}:I${r}`);
    s.getCell(`B${r}`).value = '4. 8A Register to GSTR-3B Net ITC Reconciliation Summary (CA Working Schedule)';
    styleHeaderCell(s.getCell(`B${r}`), 'FF1E293B');
    r++;

    const hdrCa = ['Particulars', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Cess', 'Total Tax', 'Reference / Remarks'];
    ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'].forEach((col, idx) => {
      const cell = s.getCell(`${col}${r}`);
      cell.value = hdrCa[idx];
      styleHeaderCell(cell, 'FF334155');
    });
    r++;

    const caRowMap = new Map<string, number>();
    report.caSummaryRows.forEach((ca) => {
      caRowMap.set(ca.key, r);
      const bg =
        ca.rowRole === 'net8a'
          ? 'FFE0F2FE'
          : ca.rowRole === 'net2b'
            ? 'FFF1F5F9'
            : ca.rowRole === 'net3b'
              ? 'FFECFDF5'
              : ca.rowRole === 'subtotal'
                ? 'FFF8FAFC'
                : undefined;
      const bold =
        ca.rowRole === 'gross' ||
        ca.rowRole === 'subtotal' ||
        ca.rowRole === 'net8a' ||
        ca.rowRole === 'net2b' ||
        ca.rowRole === 'net3b';

      s.getCell(`B${r}`).value = ca.particulars;
      styleDataCell(s.getCell(`B${r}`), false, bold, bg);

      const numFields: Array<{ col: string; val: number }> = [
        { col: 'C', val: round2(ca.taxableValue) },
        { col: 'D', val: round2(ca.igst) },
        { col: 'E', val: round2(ca.cgst) },
        { col: 'F', val: round2(ca.sgst) },
        { col: 'G', val: round2(ca.cess) },
      ];
      numFields.forEach(({ col, val }) => {
        const cell = s.getCell(`${col}${r}`);
        if (ca.key === 'ca-after-rcm' && caRowMap.has('ca-gross') && caRowMap.has('ca-less-rcm')) {
          setFormulaWithResult(cell, `ROUND(${col}${caRowMap.get('ca-gross')}-${col}${caRowMap.get('ca-less-rcm')},2)`, val);
        } else if (ca.key === 'ca-after-amend' && caRowMap.has('ca-after-rcm') && caRowMap.has('ca-less-amend')) {
          setFormulaWithResult(cell, `ROUND(${col}${caRowMap.get('ca-after-rcm')}-${col}${caRowMap.get('ca-less-amend')},2)`, val);
        } else if (ca.key === 'ca-net-8a' && caRowMap.has('ca-after-amend') && caRowMap.has('ca-less-cn')) {
          setFormulaWithResult(cell, `ROUND(${col}${caRowMap.get('ca-after-amend')}-${col}${caRowMap.get('ca-less-cn')},2)`, val);
        } else {
          cell.value = val;
        }
        styleDataCell(cell, true, bold, bg);
      });

      setFormulaWithResult(s.getCell(`H${r}`), `ROUND(SUM(D${r}:G${r}),2)`, round2(ca.total));
      styleDataCell(s.getCell(`H${r}`), true, true, bg ?? 'FFF8FAFC');
      s.getCell(`I${r}`).value = ca.note || '';
      styleDataCell(s.getCell(`I${r}`), false, false, bg);
      r++;
    });
  }

  // SECTION 5: Next-FY Apr-Oct Spillover Invoices (Table 8C Schedule)
  if (report.nextFySpilloverItems && report.nextFySpilloverItems.length > 0) {
    r += 1;
    s.mergeCells(`B${r}:K${r}`);
    s.getCell(`B${r}`).value = '5. Invoices Reported in Apr–Oct Next-FY GSTR-2B (Table 8C Schedule)';
    styleHeaderCell(s.getCell(`B${r}`), 'FF1E293B');
    r++;

    const hdrSpill = ['Supplier GSTIN', 'Supplier Name', 'Invoice / Note No.', 'Invoice Date', 'GSTR-2B Period', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Total Tax'];
    ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K'].forEach((col, idx) => {
      const cell = s.getCell(`${col}${r}`);
      cell.value = hdrSpill[idx];
      styleHeaderCell(cell, 'FF334155');
    });
    r++;

    report.nextFySpilloverItems.forEach((sp) => {
      s.getCell(`B${r}`).value = sp.gstin || '—';
      styleDataCell(s.getCell(`B${r}`), false, true, 'FFFEF3C7');
      s.getCell(`C${r}`).value = sp.partyName || '—';
      styleDataCell(s.getCell(`C${r}`), false, false, 'FFFEF3C7');
      s.getCell(`D${r}`).value = sp.docNo || '—';
      styleDataCell(s.getCell(`D${r}`), false, true, 'FFFEF3C7');
      s.getCell(`E${r}`).value = sp.docDate || '—';
      styleDataCell(s.getCell(`E${r}`), false, false, 'FFFEF3C7');
      s.getCell(`F${r}`).value = sp.gstr2bPeriod;
      styleDataCell(s.getCell(`F${r}`), false, true, 'FFFEF3C7');
      s.getCell(`G${r}`).value = round2(sp.taxableValue);
      styleDataCell(s.getCell(`G${r}`), true, false, 'FFFEF3C7');
      s.getCell(`H${r}`).value = round2(sp.igst);
      styleDataCell(s.getCell(`H${r}`), true, false, 'FFFEF3C7');
      s.getCell(`I${r}`).value = round2(sp.cgst);
      styleDataCell(s.getCell(`I${r}`), true, false, 'FFFEF3C7');
      s.getCell(`J${r}`).value = round2(sp.sgst);
      styleDataCell(s.getCell(`J${r}`), true, false, 'FFFEF3C7');
      setFormulaWithResult(s.getCell(`K${r}`), `ROUND(SUM(H${r}:J${r}),2)`, round2(sp.totalTax));
      styleDataCell(s.getCell(`K${r}`), true, true, 'FFFEF3C7');
      r++;
    });
  }

  const widths: Record<string, number> = {
    A: 4,
    B: 42,
    C: 38,
    D: 42,
    E: 16,
    F: 16,
    G: 16,
    H: 26,
    I: 48,
    J: 16,
    K: 18,
  };
  Object.entries(widths).forEach(([col, w]) => {
    s.getColumn(col).width = w;
  });

  return TABLE8_SHEET_NAME;
}

export async function populateComparisonWorkbook(
  months: MonthlyGstRecord[],
  templateBuffer?: Buffer,
  templateFileName?: string,
  gstr9Payload?: Gstr9WorkbookPayload,
): Promise<{
  buffer: Buffer;
  sheetName: string;
  gstr9SheetName?: string;
  table8SheetName?: string;
  varianceSheetName?: string;
  transactionSheetName?: string;
  reversalSheetName?: string;
  portalComparisonSheetName?: string;
  generatedSheets: string[];
  usedUploadedTemplate: boolean;
  warnings: string[];
}> {
  const warnings: string[] = [];
  const wb = new ExcelJS.Workbook();
  let usedUploadedTemplate = false;

  if (templateBuffer) {
    let loadBuffer = templateBuffer;
    if (templateFileName?.toLowerCase().endsWith('.xls')) {
      const xlsWb = XLSX.read(templateBuffer, { type: 'buffer' });
      const converted = XLSX.write(xlsWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
      loadBuffer = Buffer.from(converted);
      warnings.push('Converted legacy .xls comparison template to .xlsx before populating.');
    }
    await wb.xlsx.load(loadBuffer as unknown as ArrayBuffer);
    usedUploadedTemplate = true;
  } else {
    const defaultBuf = await createBlankComparisonTemplateBuffer();
    await wb.xlsx.load(defaultBuf as unknown as ArrayBuffer);
  }

  // Locate target sheet "Compairion Sheet -2025-26"
  let sheet =
    wb.getWorksheet(TARGET_SHEET_NAME) ||
    wb.worksheets.find((ws) => ws.name.trim().toLowerCase() === TARGET_SHEET_NAME.toLowerCase()) ||
    wb.worksheets.find((ws) => ws.name.toLowerCase().includes('2025-26')) ||
    wb.worksheets.find((ws) => ws.name.toLowerCase().includes('compa')) ||
    wb.worksheets[0];

  if (!sheet) {
    throw new Error('Could not find worksheet "Compairion Sheet -2025-26" in the uploaded workbook.');
  }

  for (const record of months) {
    // 1. Sales section (Rows 7-18)
    const salesRow = resolveRowInBlock(sheet, SECTION_ROWS.sales, record.monthKey, record.fyIndex);
    if (salesRow) {
      writeTaxBlockSafe(sheet, salesRow, ['C', 'D', 'E', 'F'], record.salesGstr3b, warnings);
      writeTaxBlockSafe(sheet, salesRow, ['J', 'K', 'L', 'M'], record.salesGstr1, warnings);
      writeTaxBlockSafe(sheet, salesRow, ['Q', 'R', 'S', 'T'], record.salesTally, warnings);
    } else {
      warnings.push(`Could not find row for ${record.monthLabel} in Sales section (Rows 7–18).`);
    }

    // 2. GSTR-2B Inward & Credit Note (Rows 25-36)
    const gstr2bRow = resolveRowInBlock(sheet, SECTION_ROWS.gstr2b, record.monthKey, record.fyIndex);
    if (gstr2bRow) {
      writeTaxBlockSafe(sheet, gstr2bRow, ['C', 'D', 'E', 'F'], record.inwardGstr2b, warnings);
      writeTaxBlockSafe(sheet, gstr2bRow, ['J', 'K', 'L', 'M'], record.creditNote2b, warnings);
    }

    // 3. GSTR-3B Inward Supply ITC & Credit Note (Rows 42-53)
    const gstr3bItcRow = resolveRowInBlock(sheet, SECTION_ROWS.gstr3bItc, record.monthKey, record.fyIndex);
    if (gstr3bItcRow) {
      writeTaxBlockSafe(sheet, gstr3bItcRow, ['C', 'D', 'E', 'F'], record.inwardGstr3bItc, warnings);
      writeTaxBlockSafe(sheet, gstr3bItcRow, ['J', 'K', 'L', 'M'], record.creditNote3bItc, warnings);
    }

    // 4. Purchase As per Tally & Credit Note (Rows 60-71)
    const purchaseRow = resolveRowInBlock(sheet, SECTION_ROWS.tallyPurchase, record.monthKey, record.fyIndex);
    if (purchaseRow) {
      writeTaxBlockSafe(sheet, purchaseRow, ['C', 'D', 'E', 'F'], record.purchaseTally, warnings);
      writeTaxBlockSafe(sheet, purchaseRow, ['J', 'K', 'L', 'M'], record.creditNoteTally, warnings);
    }

    // 5. RCM Declared & Claimed in GSTR-3B (Rows 77-88)
    const rcmRow = resolveRowInBlock(sheet, SECTION_ROWS.rcm, record.monthKey, record.fyIndex);
    if (rcmRow) {
      writeTaxBlockSafe(sheet, rcmRow, ['C', 'D', 'E', 'F'], record.rcmDeclared3b, warnings);
      writeTaxBlockSafe(sheet, rcmRow, ['J', 'K', 'L', 'M'], record.rcmClaimed3b, warnings);
    }
  }

  refreshComparisonSheetFormulaCaches(sheet);
  appendDifferenceAndGrandTotalBlock(sheet, months);
  appendItcReversalBlockToComparisonSheet(sheet, months);

  const reversalSheetName = writeItcReversalSheet(wb, months);

  if (gstr9Payload?.gstr9WorkingRows && gstr9Payload.gstr9WorkingRows.length > 0) {
    writeGstr9WorkingSheet(
      wb,
      gstr9Payload.gstr9WorkingRows,
      gstr9Payload.gstr9Table9Rows ?? [],
      gstr9Payload.gstr9HsnOutward ?? [],
    );
  }

  let gstr9SheetName: string | undefined;
  if (
    gstr9Payload &&
    (gstr9Payload.gstr9System ||
      gstr9Payload.table8aRegister ||
      (gstr9Payload.gstr9RecoLines && gstr9Payload.gstr9RecoLines.length > 0))
  ) {
    gstr9SheetName = writeGstr9Sheet(wb, sheet.name, gstr9Payload);
  }
  writeOutwardSalesRecoSheet(wb, months);
  writeItcRcmRecoSheet(wb, months, gstr9Payload?.table8aRegister);
  if (gstr9Payload?.vendorRecoSummary && gstr9Payload.vendorRecoSummary.length > 0) {
    writeVendorRecoSheet(wb, gstr9Payload.vendorRecoSummary);
  }

  const varianceSheetName = writeVarianceAndGrandTotalsSheet(wb, months, gstr9Payload?.variances ?? []);
  const table8SheetName = gstr9Payload?.table8Reconciliation
    ? writeTable8ReconciliationSheet(wb, gstr9Payload.table8Reconciliation)
    : undefined;
  const portalComparisonSheetName = gstr9Payload?.taxLiabilitySummary
    ? writePortalTaxComparisonSheet(wb, gstr9Payload.taxLiabilitySummary)
    : undefined;
  const transactionSheetName =
    gstr9Payload?.transactionMismatches && gstr9Payload.transactionMismatches.length > 0
      ? writeTransactionMismatchSheet(wb, gstr9Payload.transactionMismatches)
      : undefined;
  if (gstr9Payload?.drc03Checklist && gstr9Payload.drc03Checklist.length > 0) {
    writeDrc03ChecklistSheet(wb, gstr9Payload.drc03Checklist);
  }

  wb.calcProperties.fullCalcOnLoad = true;

  const outArrayBuffer = await wb.xlsx.writeBuffer();
  return {
    buffer: Buffer.from(outArrayBuffer),
    sheetName: sheet.name,
    gstr9SheetName,
    table8SheetName,
    varianceSheetName,
    transactionSheetName,
    reversalSheetName,
    portalComparisonSheetName,
    generatedSheets: wb.worksheets.map((ws) => ws.name),
    usedUploadedTemplate,
    warnings,
  };
}
