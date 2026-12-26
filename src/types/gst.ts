export interface TaxBreakdown {
  taxableValue: number;
  igst: number;
  cgst: number;
  sgst: number;
}

export interface Gstr1OutwardBreakup {
  b2c: TaxBreakdown; // 4A
  b2b: TaxBreakdown; // 4B
  exports: TaxBreakdown; // 4C
  sez: TaxBreakdown; // 4D
  deemedExports: TaxBreakdown; // 4E
  advances: TaxBreakdown; // 4F
  creditNotes: TaxBreakdown; // 4I (-)
  debitNotes: TaxBreakdown; // 4J (+)
  amendmentsPlus: TaxBreakdown; // 4K (+)
  amendmentsMinus: TaxBreakdown; // 4L (-)
  exemptNil: TaxBreakdown; // 5A-5F
}

export interface HsnSummaryItem {
  hsnCode: string;
  description: string;
  uqc: string;
  totalQuantity: number;
  taxableValue: number;
  taxRate: number;
  igst: number;
  cgst: number;
  sgst: number;
  totalTax: number;
}

export interface Gstr3bPaymentLine {
  payable: number;
  paidCash: number;
  itcIgst: number;
  itcCgst: number;
  itcSgst: number;
  totalPaid: number;
}

export interface Gstr3bTaxPaymentSummary {
  igst: Gstr3bPaymentLine;
  cgst: Gstr3bPaymentLine;
  sgst: Gstr3bPaymentLine;
  cess: Gstr3bPaymentLine;
  interestPaidCash: number;
  lateFeePaidCash: number;
}

export interface Gstr9Table9Row {
  description: string;
  taxPayable: number;
  paidCash: number;
  itcIgst: number;
  itcCgst: number;
  itcSgst: number;
  itcCess: number;
  totalPaid: number;
  difference: number;
}

export interface MonthlyGstRecord {
  monthKey: string; // YYYY-MM, e.g. "2025-04"
  monthLabel: string; // e.g. "April 2025"
  fyIndex: number; // 0 (April 2025) .. 11 (March 2026)
  salesGstr3b: TaxBreakdown | null;
  salesGstr1: TaxBreakdown | null;
  gstr1Breakup?: Gstr1OutwardBreakup | null;
  salesTally: TaxBreakdown | null;
  salesCreditNoteTally?: TaxBreakdown | null;
  inwardGstr2b: TaxBreakdown | null;
  creditNote2b: TaxBreakdown | null;
  inwardGstr3bItc: TaxBreakdown | null;
  creditNote3bItc: TaxBreakdown | null;
  itcReversed4b1?: TaxBreakdown | null; // Table 4(B)(1): Rules 38, 42, 43 & Section 17(5)
  itcReversed4b2?: TaxBreakdown | null; // Table 4(B)(2): Others
  netItc3b?: TaxBreakdown | null; // Net-Off GSTR-3B ITC = Table 4(A)(5) - Table 4(B) reversals
  itcReclaimed4d1?: TaxBreakdown | null; // Table 4(D)(1) Reclaimed ITC -> GSTR-9 Table 6H
  purchaseTally: TaxBreakdown | null;
  creditNoteTally: TaxBreakdown | null;
  rcmDeclared3b: TaxBreakdown | null;
  rcmClaimed3b: TaxBreakdown | null;
  taxPayment3b?: Gstr3bTaxPaymentSummary | null;
}

export type VarianceSeverity = 'match' | 'minor' | 'critical';

export interface VarianceFlag {
  id: string;
  monthKey: string;
  monthLabel: string;
  comparison: string;
  severity: VarianceSeverity;
  taxableDiff: number;
  igstDiff: number;
  cgstDiff: number;
  sgstDiff: number;
  totalTaxDiff: number;
  note: string;
}

export interface ParsedSourceInfo {
  fileType:
    | 'gstr3b_pdf'
    | 'gstr1_pdf'
    | 'gstr2b_excel'
    | 'tally_sales'
    | 'tally_purchase'
    | 'tally_credit_note'
    | 'tally_debit_note'
    | 'table8a_register'
    | 'gstr9_system'
    | 'tax_liability_comparison'
    | 'comparison_template';
  fileName: string;
  detectedMonths: string[];
  mappedMonths?: string[];
  excludedMonths?: string[];
  targetSection?: string;
  status?: 'mapped' | 'partial' | 'excluded' | 'empty';
  details: string;
}

export interface Gstr9SystemSummary {
  financialYear: string;
  table4Outward: TaxBreakdown;
  table5Exempt: TaxBreakdown;
  table6aItc3b: TaxBreakdown;
  table6bInputsItc: TaxBreakdown;
  table8aAutoItc: TaxBreakdown;
  table9TaxPayable: TaxBreakdown;
  table9TaxPaidCash: TaxBreakdown;
  table9TaxPaidItc: TaxBreakdown;
}

export interface Table8aRegisterSummary {
  eligibleB2b: TaxBreakdown;
  creditNotes: TaxBreakdown;
  ineligible: TaxBreakdown;
  wrongPosIneligible?: TaxBreakdown;
  grossB2b?: TaxBreakdown;
  rcmExcluded?: TaxBreakdown;
  amendedAdjustment?: TaxBreakdown;
  nextFySpillover8c?: TaxBreakdown;
  netAvailable8a: TaxBreakdown;
  rowCount: number;
  eligibleRows: number;
  ineligibleRows: number;
  sheetBreakdown: Array<{
    sheetName: string;
    rows: number;
    taxableValue: number;
    totalTax: number;
  }>;
}

export interface Gstr9RecoLine {
  id: string;
  tableRef: string;
  title: string;
  sourceALabel: string;
  sourceA: TaxBreakdown;
  sourceBLabel: string;
  sourceB: TaxBreakdown;
  taxableDiff: number;
  igstDiff: number;
  cgstDiff: number;
  sgstDiff: number;
  totalTaxDiff: number;
  severity: VarianceSeverity;
  note: string;
  suggestedFilingAction: string;
}

export type TransactionMismatchStatus =
  | 'matched'
  | 'value_mismatch'
  | 'only_in_tally'
  | 'only_in_portal_2b'
  | 'only_in_table_8a'
  | 'ineligible_8a';

export interface TransactionSourceRef {
  docNo: string;
  date: string;
  partyName: string;
  gstin?: string;
  voucherType?: string;
  eligibility?: string;
  taxableValue: number;
  igst: number;
  cgst: number;
  sgst: number;
  totalTax: number;
}

export interface TransactionMismatchItem {
  id: string;
  domain: 'purchase_itc' | 'sales';
  monthKey: string;
  monthLabel: string;
  status: TransactionMismatchStatus;
  partyName: string;
  gstin: string;
  tallyDocNo: string;
  portal2bDocNo: string;
  table8aDocNo: string;
  tally: TaxBreakdown | null;
  portal2b: TaxBreakdown | null;
  table8a: TaxBreakdown | null;
  taxableDiff: number;
  igstDiff: number;
  cgstDiff: number;
  sgstDiff: number;
  totalTaxDiff: number;
  note: string;
}

export interface VendorRecoSummaryItem {
  id: string;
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
  taxableDiff: number;
  taxDiff: number;
  status: 'matched' | 'excess_in_books' | 'missing_in_books' | 'ineligible_only' | 'mismatch';
  actionNote: string;
}

export interface Gstr9WorkingRow {
  tableNo: string;
  part: string;
  description: string;
  sourceRef: string;
  taxableValue: number;
  igst: number;
  cgst: number;
  sgst: number;
  totalTax: number;
  systemValueTax: number;
  varianceTax: number;
  filingGuidance: string;
}

export interface Drc03ActionItem {
  id: string;
  category: string;
  checkTitle: string;
  severity: VarianceSeverity;
  amountImpact: number;
  statusLabel: string;
  recommendedAction: string;
}

export interface TaxLiabilityComparisonMonth {
  monthKey: string;
  monthLabel: string;
  fyIndex: number;
  summaryLiability1: TaxBreakdown;
  summaryPaid3b: TaxBreakdown;
  drc03Paid: TaxBreakdown;
  outward3b: TaxBreakdown; // Sec 1: 3B 3.1(a)
  outward1: TaxBreakdown; // Sec 1: GSTR-1 outward
  rcm3b: TaxBreakdown; // Sec 2: 3B 3.1(d)
  rcm2b: TaxBreakdown; // Sec 2: GSTR-2B RCM auto-drafted
  exportSez3b: TaxBreakdown; // Sec 3: 3B 3.1(b)
  exportSez1: TaxBreakdown; // Sec 3: GSTR-1 6A/6B
  itc3bExclReversal: TaxBreakdown; // Sec 4: 4A(4)+4A(5)-4D(1)
  itc2bNonRcm: TaxBreakdown; // Sec 4: GSTR-2B non-RCM
  itc3bConsideringReversal: TaxBreakdown; // Sec 4: 3B net after 4B(1)+4B(2)
  itcReversed4bDerived: TaxBreakdown; // Sec 4: Gross - Considering Reversal
  importGoods3b: TaxBreakdown; // Sec 5: 4A(1)
  importGoods2b: TaxBreakdown; // Sec 5: IMPG
  rcmItcClaimed3b: TaxBreakdown; // Sec 6: 4A(2)+4A(3)
}

export interface TaxLiabilityComparisonSummary {
  gstin?: string;
  legalName?: string;
  tradeName?: string;
  financialYear: string;
  months: TaxLiabilityComparisonMonth[];
  totals: TaxLiabilityComparisonMonth;
}

export interface Table8HeadAmounts {
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
  total: number;
}

export interface Table8CoreRow {
  tableRow: string;
  description: string;
  sourceCalculation: string;
  amounts: Table8HeadAmounts;
  highlight?: 'subtotal' | 'total' | 'alert';
}

export interface Table8WorkflowCheckItem {
  stepGroup: 'step1_extract' | 'step2_8a_vs_2b' | 'step3_8a_vs_3b';
  category: string;
  particulars: string;
  status: 'ok' | 'attention' | 'info';
  igst: number;
  cgst: number;
  sgst: number;
  total: number;
  auditGuidance: string;
}

export interface Table8BridgeRow {
  key: string;
  particulars: string;
  amounts: Table8HeadAmounts;
  rowRole: 'base' | 'less' | 'net_diff' | 'section_header' | 'breakup_add' | 'breakup_less' | 'unreconciled';
  note?: string;
}

export interface Table8CaSummaryRow {
  key: string;
  particulars: string;
  taxableValue: number;
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
  total: number;
  rowRole: 'gross' | 'less' | 'subtotal' | 'net8a' | 'net2b' | 'net3b';
  note?: string;
}

export interface Table8SpilloverItem {
  docNo: string;
  docDate: string;
  partyName: string;
  gstin: string;
  gstr2bPeriod: string;
  taxableValue: number;
  igst: number;
  cgst: number;
  sgst: number;
  totalTax: number;
}

export interface Table8ReconciliationReport {
  financialYear: string;
  gstin?: string;
  coreFormulaRows: Table8CoreRow[];
  caSummaryRows?: Table8CaSummaryRow[];
  nextFySpilloverItems?: Table8SpilloverItem[];
  workflowChecks: Table8WorkflowCheckItem[];
  workingPaperBridge: Table8BridgeRow[];
  isReconciledZero: boolean;
  compositeMatchStats: {
    matchedInvoices: number;
    matchedTax: number;
    onlyInPortalCount: number;
    onlyInPortalTax: number;
    onlyInTallyCount: number;
    onlyInTallyTax: number;
    priorFyIn2bCount: number;
    priorFyIn2bTax: number;
    nextFySpilloverCount: number;
    nextFySpilloverTax: number;
  };
}

export interface ReconciliationResponse {
  targetScope: string;
  usedUploadedTemplate: boolean;
  templateSheetName: string;
  months: MonthlyGstRecord[];
  variances: VarianceFlag[];
  sources: ParsedSourceInfo[];
  warnings: string[];
  gstr9System?: Gstr9SystemSummary | null;
  table8aRegister?: Table8aRegisterSummary | null;
  gstr9RecoLines?: Gstr9RecoLine[];
  gstr9SheetName?: string;
  transactionMismatches?: TransactionMismatchItem[];
  vendorRecoSummary?: VendorRecoSummaryItem[];
  gstr9WorkingRows?: Gstr9WorkingRow[];
  gstr9Table9Rows?: Gstr9Table9Row[];
  gstr9HsnOutward?: HsnSummaryItem[];
  gstr9HsnInward?: HsnSummaryItem[];
  taxLiabilitySummary?: TaxLiabilityComparisonSummary | null;
  portalComparisonSheetName?: string;
  table8Reconciliation?: Table8ReconciliationReport | null;
  table8SheetName?: string;
  drc03Checklist?: Drc03ActionItem[];
  varianceSheetName?: string;
  transactionSheetName?: string;
  reversalSheetName?: string;
  generatedSheets?: string[];
  workbookBase64?: string;
  downloadId: string;
  outputFileName: string;
}

export const FY_2025_26_MONTHS: Array<{
  fyIndex: number;
  monthKey: string;
  monthLabel: string;
  shortLabel: string;
}> = [
  { fyIndex: 0, monthKey: '2025-04', monthLabel: 'April 2025', shortLabel: 'Apr 2025' },
  { fyIndex: 1, monthKey: '2025-05', monthLabel: 'May 2025', shortLabel: 'May 2025' },
  { fyIndex: 2, monthKey: '2025-06', monthLabel: 'June 2025', shortLabel: 'Jun 2025' },
  { fyIndex: 3, monthKey: '2025-07', monthLabel: 'July 2025', shortLabel: 'Jul 2025' },
  { fyIndex: 4, monthKey: '2025-08', monthLabel: 'August 2025', shortLabel: 'Aug 2025' },
  { fyIndex: 5, monthKey: '2025-09', monthLabel: 'September 2025', shortLabel: 'Sep 2025' },
  { fyIndex: 6, monthKey: '2025-10', monthLabel: 'October 2025', shortLabel: 'Oct 2025' },
  { fyIndex: 7, monthKey: '2025-11', monthLabel: 'November 2025', shortLabel: 'Nov 2025' },
  { fyIndex: 8, monthKey: '2025-12', monthLabel: 'December 2025', shortLabel: 'Dec 2025' },
  { fyIndex: 9, monthKey: '2026-01', monthLabel: 'January 2026', shortLabel: 'Jan 2026' },
  { fyIndex: 10, monthKey: '2026-02', monthLabel: 'February 2026', shortLabel: 'Feb 2026' },
  { fyIndex: 11, monthKey: '2026-03', monthLabel: 'March 2026', shortLabel: 'Mar 2026' },
];
