import ExcelJS from 'exceljs';
import XLSX from 'xlsx';
import type {
  Gstr9RecoLine,
  Gstr9SystemSummary,
  MonthlyGstRecord,
  Table8aRegisterSummary,
  TaxBreakdown,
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
}

const GSTR9_SHEET_NAME = 'GSTR-9 Filing & 8A Reco';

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

export async function populateComparisonWorkbook(
  months: MonthlyGstRecord[],
  templateBuffer?: Buffer,
  templateFileName?: string,
  gstr9Payload?: Gstr9WorkbookPayload,
): Promise<{
  buffer: Buffer;
  sheetName: string;
  gstr9SheetName?: string;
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

  let gstr9SheetName: string | undefined;
  if (
    gstr9Payload &&
    (gstr9Payload.gstr9System ||
      gstr9Payload.table8aRegister ||
      (gstr9Payload.gstr9RecoLines && gstr9Payload.gstr9RecoLines.length > 0))
  ) {
    gstr9SheetName = writeGstr9Sheet(wb, sheet.name, gstr9Payload);
  }

  const outArrayBuffer = await wb.xlsx.writeBuffer();
  return {
    buffer: Buffer.from(outArrayBuffer),
    sheetName: sheet.name,
    gstr9SheetName,
    usedUploadedTemplate,
    warnings,
  };
}
