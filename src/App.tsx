import { AlertCircle, CheckCircle2, Download, FileCheck2, KeyRound, Loader2, Play, RotateCcw, Sparkles, X } from 'lucide-react';
import React, { useEffect, useMemo, useState } from 'react';
import { Gstr9Summary } from './components/Gstr9Summary';
import { ItcReversalReport } from './components/ItcReversalReport';
import { PortalLiabilityComparison } from './components/PortalLiabilityComparison';
import { SummaryTables } from './components/SummaryTables';
import { Table8BridgeReport } from './components/Table8BridgeReport';
import { TransactionMismatchTable } from './components/TransactionMismatchTable';
import { UploadSlot } from './components/UploadSlot';
import { VarianceTable } from './components/VarianceTable';
import type { MonthlyGstRecord, ParsedSourceInfo, ReconciliationResponse, TaxBreakdown } from './types/gst';
import { FY_2025_26_MONTHS } from './types/gst';
import { downloadBase64Excel, formatInr, sumTax } from './utils/formatters';

const SOURCE_TYPE_LABELS: Record<ParsedSourceInfo['fileType'], string> = {
  gstr3b_pdf: '1. GSTR-3B Return',
  gstr1_pdf: '2. GSTR-1 Return',
  gstr2b_excel: '3. GSTR-2B Statement',
  tally_sales: '4. Tally Sales Register',
  tally_purchase: '5. Tally Purchase Register',
  tally_credit_note: '6. Tally Credit Note (Outward CN)',
  tally_debit_note: '7. Tally Debit Note (Inward DN)',
  comparison_template: '8. Comparison Template',
  table8a_register: '9. Table 8A Register',
  gstr9_system: '10. GSTR-9 System Generated',
  tax_liability_comparison: '11. Portal Liability & ITC Comparison',
};

const MAPPING_RULES = [
  {
    section: 'Sales As per GSTR-3B',
    rows: 'Rows 7–18',
    cols: 'Cols C–F (Protected: G)',
    rule: 'Table 3.1(a) Taxable Value, IGST, CGST, SGST',
  },
  {
    section: 'Sales As per GSTR-1',
    rows: 'Rows 7–18',
    cols: 'Cols J–M (Protected: N)',
    rule: '"Total Liability (Outward supplies other than Reverse charge)" Value, IGST, CGST, SGST',
  },
  {
    section: 'Sales As per Tally',
    rows: 'Rows 7–18',
    cols: 'Cols Q–T (Protected: U)',
    rule: 'Net monthly Sales (Sales Register minus Tally Credit Notes, excl. Grand Total)',
  },
  {
    section: 'GSTR-2B Inward Supply',
    rows: 'Rows 25–36',
    cols: 'Cols C–F (Protected: G)',
    rule: 'Sum of Taxable Value, IGST, CGST, SGST from "B2B" sheet (skipping header rows 1–6)',
  },
  {
    section: 'Credit Note As per 2B Portal',
    rows: 'Rows 25–36',
    cols: 'Cols J–M (Protected: N)',
    rule: 'Sum of Taxable Value, IGST, CGST, SGST from "B2B-CDNR" sheet (0.00 if empty)',
  },
  {
    section: 'GSTR-3B Inward Supply ITC',
    rows: 'Rows 42–53',
    cols: 'Cols C–F (Protected: G)',
    rule: 'Turnover left at 0.00; Table 4(A)(5) "All other ITC" for IGST, CGST, SGST',
  },
  {
    section: 'Credit Note As per 3B Portal ITC',
    rows: 'Rows 42–53',
    cols: 'Cols J–M (Protected: N)',
    rule: '0.00 unless credit notes are separately disclosed',
  },
  {
    section: 'Purchase As per Tally',
    rows: 'Rows 60–71',
    cols: 'Cols C–F (Protected: G)',
    rule: 'Sum of monthly Purchase, IGST, CGST, SGST from "Purchase Register" (filtered by Date, excl. Grand Total)',
  },
  {
    section: 'Credit Note As per Tally',
    rows: 'Rows 60–71',
    cols: 'Cols J–M (Protected: N)',
    rule: 'Tally Debit Note / Purchase Return register (deducted from Net Tally Purchase & matched vs 2B CDNR)',
  },
  {
    section: 'RCM Declared & Claimed in GSTR-3B',
    rows: 'Rows 77–88',
    cols: 'Cols C–F & J–M (Protected: G, N)',
    rule: 'Table 3.1(d) (declared) and Table 4(A)(3) (claimed) values',
  },
  {
    section: 'GSTR-9 Annual Filing & Table 8A Reco',
    rows: 'Sheet 2',
    cols: 'Cols B–I',
    rule: 'Maps Table 8A Register & GSTR-9 System Summary (Tables 4N, 5M, 6A, 6O, 8A, 8D, 9) and links annual totals from Sheet 1',
  },
];

export default function App() {
  const [targetMonthKey, setTargetMonthKey] = useState<string>('ALL');
  const [gstr3bPdfs, setGstr3bPdfs] = useState<File[]>([]);
  const [gstr1Pdfs, setGstr1Pdfs] = useState<File[]>([]);
  const [gstr2bExcels, setGstr2bExcels] = useState<File[]>([]);
  const [tallySalesExcels, setTallySalesExcels] = useState<File[]>([]);
  const [tallyPurchaseExcels, setTallyPurchaseExcels] = useState<File[]>([]);
  const [tallyCreditNoteFiles, setTallyCreditNoteFiles] = useState<File[]>([]);
  const [tallyDebitNoteFiles, setTallyDebitNoteFiles] = useState<File[]>([]);
  const [comparisonTemplate, setComparisonTemplate] = useState<File[]>([]);
  const [table8aFiles, setTable8aFiles] = useState<File[]>([]);
  const [gstr9SystemFiles, setGstr9SystemFiles] = useState<File[]>([]);
  const [taxLiabilityFiles, setTaxLiabilityFiles] = useState<File[]>([]);

  const [isProcessing, setIsProcessing] = useState(false);
  const [isLoadingSamples, setIsLoadingSamples] = useState(false);
  const [isExportingEdited, setIsExportingEdited] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [result, setResult] = useState<ReconciliationResponse | null>(null);

  const [desktopStatus, setDesktopStatus] = useState<{
    isDesktop: boolean;
    hasGeminiKey: boolean;
  }>({ isDesktop: false, hasGeminiKey: true });
  const [showSettingsModal, setShowSettingsModal] = useState(false);
  const [apiKeyInput, setApiKeyInput] = useState('');
  const [isSavingKey, setIsSavingKey] = useState(false);

  useEffect(() => {
    fetch('/api/desktop-status')
      .then((r) => (r.ok ? r.json() : null))
      .then((data) => {
        if (data) {
          setDesktopStatus({
            isDesktop: Boolean(data.isDesktop),
            hasGeminiKey: Boolean(data.hasGeminiKey),
          });
        }
      })
      .catch(() => {});
  }, []);

  const handleSaveApiKey = async (e: React.FormEvent) => {
    e.preventDefault();
    setIsSavingKey(true);
    try {
      const res = await fetch('/api/desktop-config', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ geminiApiKey: apiKeyInput }),
      });
      if (res.ok) {
        const data = await res.json();
        setDesktopStatus((prev) => ({ ...prev, hasGeminiKey: Boolean(data.hasGeminiKey) }));
        setApiKeyInput('');
        setShowSettingsModal(false);
      }
    } finally {
      setIsSavingKey(false);
    }
  };

  const totalSelectedFiles =
    gstr3bPdfs.length +
    gstr1Pdfs.length +
    gstr2bExcels.length +
    tallySalesExcels.length +
    tallyPurchaseExcels.length +
    tallyCreditNoteFiles.length +
    tallyDebitNoteFiles.length +
    table8aFiles.length +
    gstr9SystemFiles.length +
    taxLiabilityFiles.length;

  const kpiTotals = useMemo(() => {
    if (!result) return null;
    let gstr3bTaxable = 0;
    let gstr3bTax = 0;
    let itcClaimed = 0;
    let itcReversed = 0;
    let netItc3bTotal = 0;
    for (const m of result.months) {
      gstr3bTaxable += m.salesGstr3b?.taxableValue ?? 0;
      gstr3bTax += sumTax(m.salesGstr3b);
      const grossM = sumTax(m.inwardGstr3bItc);
      const revM = sumTax(m.itcReversed4b1) + sumTax(m.itcReversed4b2);
      itcClaimed += grossM;
      itcReversed += revM;
      netItc3bTotal += grossM - revM;
    }
    const flaggedVariances = result.variances.filter((v) => v.severity !== 'match').length;
    return { gstr3bTaxable, gstr3bTax, itcClaimed, itcReversed, netItc3bTotal, flaggedVariances };
  }, [result]);

  const handleLoadSampleDataset = async () => {
    setErrorMessage(null);
    setIsLoadingSamples(true);
    try {
      const fetchAsFile = async (url: string, name: string, mime: string) => {
        const res = await fetch(url);
        if (!res.ok) throw new Error(`Failed to fetch sample file: ${name}`);
        const blob = await res.blob();
        return new File([blob], name, { type: mime });
      };

      const [f3b, f1, f2b, fSales, fPurch, fTpl, f8a, f9sys] = await Promise.all([
        fetchAsFile('/api/sample-files/gstr3b', 'GSTR3B_April_2025.pdf', 'application/pdf'),
        fetchAsFile('/api/sample-files/gstr1', 'GSTR1_April_2025.pdf', 'application/pdf'),
        fetchAsFile(
          '/api/sample-files/gstr2b',
          'GSTR2B_April_2025.xlsx',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        ),
        fetchAsFile(
          '/api/sample-files/tally-sales',
          'Tally_Sales_Register_FY25-26.xlsx',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        ),
        fetchAsFile(
          '/api/sample-files/tally-purchase',
          'Tally_Purchase_Register_FY25-26.xlsx',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        ),
        fetchAsFile(
          '/api/sample-template',
          'Comparision Sheet GST.xlsx',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        ),
        fetchAsFile(
          '/api/sample-files/table8a',
          'Table_8A_Register_FY25-26.xlsx',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        ),
        fetchAsFile(
          '/api/sample-files/gstr9-system',
          'GSTR9_System_Generated_FY25-26.pdf',
          'application/pdf',
        ),
      ]);

      setGstr3bPdfs([f3b]);
      setGstr1Pdfs([f1]);
      setGstr2bExcels([f2b]);
      setTallySalesExcels([fSales]);
      setTallyPurchaseExcels([fPurch]);
      setTallyCreditNoteFiles([]);
      setTallyDebitNoteFiles([]);
      setComparisonTemplate([fTpl]);
      setTable8aFiles([f8a]);
      setGstr9SystemFiles([f9sys]);
      setTargetMonthKey('2025-04');
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Unable to load sample files.');
    } finally {
      setIsLoadingSamples(false);
    }
  };

  const handleReset = () => {
    setGstr3bPdfs([]);
    setGstr1Pdfs([]);
    setGstr2bExcels([]);
    setTallySalesExcels([]);
    setTallyPurchaseExcels([]);
    setTallyCreditNoteFiles([]);
    setTallyDebitNoteFiles([]);
    setComparisonTemplate([]);
    setTable8aFiles([]);
    setGstr9SystemFiles([]);
    setTaxLiabilityFiles([]);
    setResult(null);
    setErrorMessage(null);
  };

  const handleRunReconciliation = async (e: React.FormEvent) => {
    e.preventDefault();
    if (totalSelectedFiles === 0) {
      setErrorMessage('Please attach at least one GSTR-3B, GSTR-1, GSTR-2B, 8A Register, GSTR-9 System, or Tally file.');
      return;
    }

    setErrorMessage(null);
    setIsProcessing(true);
    try {
      const formData = new FormData();
      formData.append('targetMonthKey', targetMonthKey);
      gstr3bPdfs.forEach((f) => formData.append('gstr3bFiles', f));
      gstr1Pdfs.forEach((f) => formData.append('gstr1Files', f));
      gstr2bExcels.forEach((f) => formData.append('gstr2bFiles', f));
      tallySalesExcels.forEach((f) => formData.append('tallySalesFiles', f));
      tallyPurchaseExcels.forEach((f) => formData.append('tallyPurchaseFiles', f));
      tallyCreditNoteFiles.forEach((f) => formData.append('tallyCreditNoteFiles', f));
      tallyDebitNoteFiles.forEach((f) => formData.append('tallyDebitNoteFiles', f));
      table8aFiles.forEach((f) => formData.append('table8aFiles', f));
      gstr9SystemFiles.forEach((f) => formData.append('gstr9SystemFiles', f));
      taxLiabilityFiles.forEach((f) => formData.append('taxLiabilityFiles', f));
      if (comparisonTemplate[0]) {
        formData.append('comparisonTemplate', comparisonTemplate[0]);
      }

      const res = await fetch('/api/reconcile', {
        method: 'POST',
        body: formData,
      });

      const rawText = await res.text();
      let payload: any;
      try {
        payload = JSON.parse(rawText);
      } catch {
        const contentType = res.headers.get('content-type') || 'unknown';
        const snippet = rawText.replace(/\s+/g, ' ').trim().slice(0, 140);
        throw new Error(
          res.ok
            ? `Unexpected server response (${res.status}, ${contentType}): ${snippet || 'empty response'}`
            : `Server error (${res.status}): ${snippet || 'Please retry or upload Excel/CSV files.'}`,
        );
      }

      if (!res.ok) {
        throw new Error(payload?.error || 'Reconciliation failed.');
      }

      const data = payload as ReconciliationResponse;
      setResult(data);
      triggerWorkbookDownload(data.workbookBase64, data.downloadId, data.outputFileName);
      setTimeout(() => {
        document.getElementById('summary')?.scrollIntoView({ behavior: 'smooth' });
      }, 100);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Unexpected extraction error.');
    } finally {
      setIsProcessing(false);
    }
  };

  const triggerWorkbookDownload = (
    workbookBase64: string | undefined,
    downloadId: string | undefined,
    fileName: string,
  ) => {
    if (workbookBase64) {
      downloadBase64Excel(workbookBase64, fileName);
      return;
    }
    if (downloadId) {
      const anchor = document.createElement('a');
      anchor.href = `/api/download-workbook/${downloadId}`;
      anchor.download = fileName;
      document.body.appendChild(anchor);
      anchor.click();
      document.body.removeChild(anchor);
    }
  };

  const recomputeMonthVariances = (m: MonthlyGstRecord) => {
    const round2 = (n: number) => Math.round((n || 0) * 100) / 100;
    const subB = (a: TaxBreakdown | null, b: TaxBreakdown | null): TaxBreakdown | null => {
      if (!a && !b) return null;
      return {
        taxableValue: round2((a?.taxableValue ?? 0) - (b?.taxableValue ?? 0)),
        igst: round2((a?.igst ?? 0) - (b?.igst ?? 0)),
        cgst: round2((a?.cgst ?? 0) - (b?.cgst ?? 0)),
        sgst: round2((a?.sgst ?? 0) - (b?.sgst ?? 0)),
      };
    };
    const net2b = subB(m.inwardGstr2b, m.creditNote2b);
    const netTallyPurchase = subB(m.purchaseTally, m.creditNoteTally);
    const hasMonthRev =
      Boolean(m.itcReversed4b1 && (m.itcReversed4b1.igst || m.itcReversed4b1.cgst || m.itcReversed4b1.sgst)) ||
      Boolean(m.itcReversed4b2 && (m.itcReversed4b2.igst || m.itcReversed4b2.cgst || m.itcReversed4b2.sgst));
    const checks: Array<{
      comparison: string;
      a: TaxBreakdown | null;
      b: TaxBreakdown | null;
      compareTaxable: boolean;
    }> = [
      { comparison: 'Sales (GSTR-1 vs GSTR-3B)', a: m.salesGstr1, b: m.salesGstr3b, compareTaxable: true },
      { comparison: 'Sales (GSTR-1 vs Tally)', a: m.salesGstr1, b: m.salesTally, compareTaxable: true },
      { comparison: 'Sales (GSTR-3B vs Tally)', a: m.salesGstr3b, b: m.salesTally, compareTaxable: true },
      { comparison: 'ITC (GSTR-2B vs GSTR-3B)', a: net2b, b: m.inwardGstr3bItc, compareTaxable: false },
      ...(hasMonthRev && m.netItc3b
        ? [{ comparison: 'ITC Net (GSTR-2B vs 3B Net after 4B)', a: net2b, b: m.netItc3b, compareTaxable: false }]
        : []),
      { comparison: 'Purchase Tax (GSTR-2B vs Tally)', a: net2b, b: netTallyPurchase, compareTaxable: true },
      { comparison: 'Purchase Tax (GSTR-3B vs Tally)', a: m.inwardGstr3bItc, b: netTallyPurchase, compareTaxable: false },
      { comparison: 'RCM (Declared vs Claimed)', a: m.rcmDeclared3b, b: m.rcmClaimed3b, compareTaxable: false },
    ];
    return checks.flatMap((c) => {
      if (!c.a || !c.b) return [];
      const taxableDiff = c.compareTaxable ? round2(c.a.taxableValue - c.b.taxableValue) : 0;
      const igstDiff = round2(c.a.igst - c.b.igst);
      const cgstDiff = round2(c.a.cgst - c.b.cgst);
      const sgstDiff = round2(c.a.sgst - c.b.sgst);
      const totalTaxDiff = round2(igstDiff + cgstDiff + sgstDiff);
      const absMax = Math.max(
        Math.abs(taxableDiff),
        Math.abs(igstDiff),
        Math.abs(cgstDiff),
        Math.abs(sgstDiff),
        Math.abs(totalTaxDiff),
      );
      const severity = absMax > 10 ? ('critical' as const) : absMax > 0.5 ? ('minor' as const) : ('match' as const);
      let note = 'Exact match (within ₹0.50 rounding)';
      if (severity === 'minor') note = 'Minor rounding variance (≤ ₹10.00)';
      if (severity === 'critical') {
        const parts: string[] = [];
        if (Math.abs(taxableDiff) > 1) parts.push(`Taxable Δ ₹${taxableDiff.toLocaleString('en-IN')}`);
        if (Math.abs(totalTaxDiff) > 1) parts.push(`Total Tax Δ ₹${totalTaxDiff.toLocaleString('en-IN')}`);
        note = parts.join(' · ') || 'Variance detected';
      }
      return [
        {
          id: `${m.monthKey}-${c.comparison}`,
          monthKey: m.monthKey,
          monthLabel: m.monthLabel,
          comparison: c.comparison,
          severity,
          taxableDiff,
          igstDiff,
          cgstDiff,
          sgstDiff,
          totalTaxDiff,
          note,
        },
      ];
    });
  };

  const handleUpdateRecord = (
    monthKey: string,
    field: {
      [K in keyof MonthlyGstRecord]-?: NonNullable<MonthlyGstRecord[K]> extends TaxBreakdown ? K : never;
    }[keyof MonthlyGstRecord],
    next: TaxBreakdown,
  ) => {
    setResult((prev) => {
      if (!prev) return prev;
      const r2 = (n: number) => Math.round((n || 0) * 100) / 100;
      const nextMonths = prev.months.map((m) => {
        if (m.monthKey !== monthKey) return m;
        const updated = { ...m, [field]: next };
        if (field === 'inwardGstr3bItc' || field === 'itcReversed4b1' || field === 'itcReversed4b2') {
          const g = updated.inwardGstr3bItc ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
          const r1 = updated.itcReversed4b1 ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
          const r2v = updated.itcReversed4b2 ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
          updated.netItc3b = {
            taxableValue: 0,
            igst: r2(g.igst - r1.igst - r2v.igst),
            cgst: r2(g.cgst - r1.cgst - r2v.cgst),
            sgst: r2(g.sgst - r1.sgst - r2v.sgst),
          };
        }
        return updated;
      });
      return {
        ...prev,
        months: nextMonths,
        variances: nextMonths.flatMap(recomputeMonthVariances),
      };
    });
  };

  const handleExportEdited = async () => {
    if (!result) return;
    setIsExportingEdited(true);
    setErrorMessage(null);
    try {
      const formData = new FormData();
      formData.append('months', JSON.stringify(result.months));
      if (result.gstr9System) {
        formData.append('gstr9System', JSON.stringify(result.gstr9System));
      }
      if (result.table8aRegister) {
        formData.append('table8aRegister', JSON.stringify(result.table8aRegister));
      }
      if (result.gstr9RecoLines) {
        formData.append('gstr9RecoLines', JSON.stringify(result.gstr9RecoLines));
      }
      if (result.variances) {
        formData.append('variances', JSON.stringify(result.variances));
      }
      if (result.transactionMismatches) {
        formData.append('transactionMismatches', JSON.stringify(result.transactionMismatches));
      }
      if (result.gstr9HsnOutward) {
        formData.append('gstr9HsnOutward', JSON.stringify(result.gstr9HsnOutward));
      }
      if (result.taxLiabilitySummary) {
        formData.append('taxLiabilitySummary', JSON.stringify(result.taxLiabilitySummary));
      }
      if (result.table8Reconciliation) {
        formData.append('table8Reconciliation', JSON.stringify(result.table8Reconciliation));
      }
      if (comparisonTemplate[0]) {
        formData.append('comparisonTemplate', comparisonTemplate[0]);
      }
      const res = await fetch('/api/export-edited', {
        method: 'POST',
        body: formData,
      });
      const payload = await res.json();
      if (!res.ok) {
        throw new Error(payload?.error || 'Failed to rebuild workbook.');
      }
      triggerWorkbookDownload(payload.workbookBase64, payload.downloadId, result.outputFileName);
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : 'Excel export failed.');
    } finally {
      setIsExportingEdited(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {/* Top Bar Contract: 3 zones separated by gap-8 */}
      <header className="sticky top-0 z-30 bg-white/95 backdrop-blur border-b border-slate-200">
        <div className="max-w-[1320px] mx-auto px-6 h-16 flex items-center justify-between gap-8">
          <a
            href="#intake"
            className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            GST Reconciliation Ledger
          </a>

          <nav className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600">
            <a href="#intake" className="hover:text-slate-900 transition-colors whitespace-nowrap shrink-0">
              Upload Sources
            </a>
            <a href="#summary" className="hover:text-slate-900 transition-colors whitespace-nowrap shrink-0">
              Summary Matrix
            </a>
            <a href="#variances" className="hover:text-slate-900 transition-colors whitespace-nowrap shrink-0">
              Variance Audit
            </a>
            <a href="#transactions" className="hover:text-slate-900 transition-colors whitespace-nowrap shrink-0">
              Tx Mismatches
            </a>
            <a href="#gstr9" className="hover:text-slate-900 transition-colors whitespace-nowrap shrink-0">
              GSTR-9 & 8A Reco
            </a>
            <a href="#mapping" className="hover:text-slate-900 transition-colors whitespace-nowrap shrink-0">
              Cell Mapping
            </a>
          </nav>

          <div className="flex items-center gap-2.5 shrink-0">
            {desktopStatus.isDesktop && (
              <button
                type="button"
                onClick={() => setShowSettingsModal(true)}
                title="Optional Gemini API Key for scanned/image PDFs"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-md border text-slate-700 bg-white hover:bg-slate-50 border-slate-200 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <KeyRound className="w-3.5 h-3.5" aria-hidden="true" />
                <span>{desktopStatus.hasGeminiKey ? 'AI Fallback Key Set' : 'Optional AI Key'}</span>
              </button>
            )}
            {result ? (
              <button
                type="button"
                onClick={() =>
                  triggerWorkbookDownload(result.workbookBase64, result.downloadId, result.outputFileName)
                }
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Download Updated .xlsx</span>
              </button>
            ) : (
              <a
                href="/api/sample-template"
                download="Comparision Sheet GST.xlsx"
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-slate-900 bg-slate-100 hover:bg-slate-200 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Blank FY 2025-26 Template</span>
              </a>
            )}
          </div>
        </div>
      </header>

      <main className="flex-1 max-w-[1320px] w-full mx-auto px-6 py-8 space-y-10">
        {/* Hero / Intake Workspace */}
        <section id="intake" className="space-y-6">
          <div className="flex flex-wrap items-end justify-between gap-6 border-b border-slate-200 pb-6">
            <div className="max-w-2xl">
              <p className="text-xs font-medium text-teal-700">
                FY 2025-26 · Compairion Sheet -2025-26
              </p>
              <h1 className="mt-1.5 text-2xl sm:text-3xl font-bold tracking-tight text-slate-900 text-balance">
                GST Portal & Tally Register Reconciliation
              </h1>
              <p className="mt-2 text-sm text-slate-600 leading-relaxed">
                Import GSTR-3B, GSTR-1, GSTR-2B, and Tally Sales & Purchase registers in Excel (.xlsx/.xls), CSV (.csv), or PDF (.pdf). Extracted values populate rows 7–88 while preserving formulas in columns G, N, U, and any existing formula cells across Q–U.
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-3">
              <button
                type="button"
                onClick={handleLoadSampleDataset}
                disabled={isLoadingSamples || isProcessing}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                {isLoadingSamples ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" aria-hidden="true" />
                ) : (
                  <Sparkles className="w-3.5 h-3.5 text-teal-700" aria-hidden="true" />
                )}
                <span>Load Sample April 2025 Kit</span>
              </button>
              {totalSelectedFiles > 0 && (
                <button
                  type="button"
                  onClick={handleReset}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-600 hover:text-slate-900 bg-white border border-slate-200 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>Clear</span>
                </button>
              )}
            </div>
          </div>

          {errorMessage && (
            <div
              role="alert"
              className="flex items-start gap-3 p-4 bg-rose-50 border border-rose-200 rounded-lg text-sm text-rose-800"
            >
              <AlertCircle className="w-4 h-4 mt-0.5 shrink-0 text-rose-600" aria-hidden="true" />
              <div>
                <p className="font-semibold">Extraction Issue</p>
                <p className="mt-0.5 text-rose-700">{errorMessage}</p>
              </div>
            </div>
          )}

          <form onSubmit={handleRunReconciliation} className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
              <UploadSlot
                title="1. GSTR-3B Return"
                subtitle="Extracts Table 3.1(a), Table 3.1(d) RCM, Table 4(A)(3) & Table 4(A)(5) ITC."
                accept=".xlsx,.xls,.csv,.pdf,application/pdf,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="Excel, CSV, or PDF"
                multiple
                files={gstr3bPdfs}
                onFilesChange={setGstr3bPdfs}
                targetHint="Rows 7–18, 42–53, 77–88"
              />
              <UploadSlot
                title="2. GSTR-1 Return"
                subtitle='Extracts "Total Liability (Outward supplies other than Reverse charge)".'
                accept=".xlsx,.xls,.csv,.pdf,application/pdf,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="Excel, CSV, or PDF"
                multiple
                files={gstr1Pdfs}
                onFilesChange={setGstr1Pdfs}
                targetHint="Rows 7–18 · Cols J–M"
              />
              <UploadSlot
                title="3. GSTR-2B Statement"
                subtitle='Sums "B2B" and "B2B-CDNR" entries (skips header rows 1–6 in Excel).'
                accept=".xlsx,.xls,.csv,.pdf,application/pdf,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="Excel, CSV, or PDF"
                multiple
                files={gstr2bExcels}
                onFilesChange={setGstr2bExcels}
                targetHint="Rows 25–36 · Cols C–F, J–M"
              />
              <UploadSlot
                title="4. Tally Sales Register"
                subtitle='Groups monthly Sales, IGST, CGST, SGST by Date (excl. Grand Total).'
                accept=".xlsx,.xls,.csv,.pdf,application/pdf,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="Excel, CSV, or PDF"
                multiple
                files={tallySalesExcels}
                onFilesChange={setTallySalesExcels}
                targetHint="Rows 7–18 · Cols Q–T"
              />
              <UploadSlot
                title="5. Tally Purchase Register"
                subtitle='Groups monthly Purchase, IGST, CGST, SGST by Date (excl. Grand Total).'
                accept=".xlsx,.xls,.csv,.pdf,application/pdf,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="Excel, CSV, or PDF"
                multiple
                files={tallyPurchaseExcels}
                onFilesChange={setTallyPurchaseExcels}
                targetHint="Rows 60–71 · Cols C–F"
              />
              <UploadSlot
                title="6. Tally Credit Note (Outward CN)"
                subtitle='Sales Return / Credit Note Register — deducts from Tally Sales & Output GST.'
                accept=".xlsx,.xls,.csv,.pdf,application/pdf,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="Excel, CSV, or PDF"
                multiple
                files={tallyCreditNoteFiles}
                onFilesChange={setTallyCreditNoteFiles}
                targetHint="Less in Rows 7–18 · Q–T"
                optional
              />
              <UploadSlot
                title="7. Tally Debit Note (Inward DN)"
                subtitle='Purchase Return / Debit Note Register — maps to Cols J–M & reduces Net Purchase ITC.'
                accept=".xlsx,.xls,.csv,.pdf,application/pdf,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="Excel, CSV, or PDF"
                multiple
                files={tallyDebitNoteFiles}
                onFilesChange={setTallyDebitNoteFiles}
                targetHint="Rows 60–71 · Cols J–M"
                optional
              />
              <UploadSlot
                title="8. Comparision Sheet GST (.xlsx / .xls)"
                subtitle='Preserves all formulas, styling, and layout on "Compairion Sheet -2025-26".'
                accept=".xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="Excel (.xlsx / .xls)"
                multiple={false}
                files={comparisonTemplate}
                onFilesChange={setComparisonTemplate}
                targetHint="Target Workbook (Optional)"
                optional
              />
              <UploadSlot
                title="9. Table 8A Register (GSTR-9)"
                subtitle='Extracts B2B, B2BA, CDNR, ISD, IMPG & Eligibility status for GSTR-9 Table 8A / 8D.'
                accept=".xlsx,.xls,.csv,.pdf,application/pdf,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="Excel, CSV, or PDF"
                multiple
                files={table8aFiles}
                onFilesChange={setTable8aFiles}
                targetHint="GSTR-9 Filing & 8A Reco"
                optional
              />
              <UploadSlot
                title="10. GSTR-9 System Generated"
                subtitle='Extracts Portal System-Computed Tables 4N, 5M, 6A, 6O, 8A & Table 9 tax paid.'
                accept=".pdf,.xlsx,.xls,.csv,application/pdf,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="PDF, Excel, or CSV"
                multiple
                files={gstr9SystemFiles}
                onFilesChange={setGstr9SystemFiles}
                targetHint="GSTR-9 Filing & 8A Reco"
                optional
              />
              <UploadSlot
                title="11. Tax Liability & ITC Comparison (GST Site)"
                subtitle='Portal "Tax liabilities and ITC Comparison" Excel/CSV — fills all 12 months (3.1a, 3.1b, 3.1d RCM, 4A5, 4B Reversal, Net ITC & DRC-03).'
                accept=".csv,.xlsx,.xls,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                formatLabel="CSV or Excel"
                multiple
                files={taxLiabilityFiles}
                onFilesChange={setTaxLiabilityFiles}
                targetHint="Portal Liability vs 3B-2B"
                optional
              />
            </div>

            <div className="flex flex-wrap items-center justify-between gap-4 bg-white border border-slate-200 rounded-lg px-5 py-4">
              <div className="flex flex-wrap items-center gap-4">
                <label htmlFor="period-select" className="text-xs font-semibold text-slate-700">
                  Target Period Scope
                </label>
                <select
                  id="period-select"
                  value={targetMonthKey}
                  onChange={(e) => setTargetMonthKey(e.target.value)}
                  className="px-3 py-2 text-xs font-medium text-slate-900 bg-slate-50 border border-slate-200 rounded-md focus:outline-none focus:border-teal-600"
                >
                  <option value="ALL">All Available Months Detected in Registers</option>
                  {FY_2025_26_MONTHS.map((m) => (
                    <option key={m.monthKey} value={m.monthKey}>
                      {m.monthLabel} (Row +{m.fyIndex})
                    </option>
                  ))}
                </select>
                <span className="text-xs text-slate-500">
                  {totalSelectedFiles} source file{totalSelectedFiles === 1 ? '' : 's'} queued
                  {comparisonTemplate.length > 0 ? ' · Template attached' : ' · Auto-generating FY 2025-26 sheet'}
                </span>
              </div>

              <button
                type="submit"
                disabled={isProcessing || totalSelectedFiles === 0}
                className="inline-flex items-center gap-2 px-5 py-2.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 disabled:bg-slate-300 disabled:cursor-not-allowed rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                {isProcessing ? (
                  <>
                    <Loader2 className="w-4 h-4 animate-spin" aria-hidden="true" />
                    <span>Extracting & Mapping Workbook...</span>
                  </>
                ) : (
                  <>
                    <Play className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>Extract & Populate Comparison Sheet</span>
                  </>
                )}
              </button>
            </div>
          </form>
        </section>

        {/* Extracted Results Workspace */}
        {result ? (
          <>
            {/* Prominent Generated Comparison Sheet Download Bar */}
            <section className="flex flex-wrap items-center justify-between gap-4 bg-white border border-teal-200 rounded-lg px-5 py-4">
              <div className="min-w-0">
                <p className="text-sm font-semibold text-slate-900">
                  Comparison Sheet Ready: {result.outputFileName}
                </p>
                <p className="text-xs text-slate-600 mt-0.5">
                  Populated {result.months.length} month{result.months.length === 1 ? '' : 's'} on "{result.templateSheetName}"
                  {result.varianceSheetName ? ` + "${result.varianceSheetName}"` : ''}
                  {result.reversalSheetName ? ` + "${result.reversalSheetName}"` : ''}
                  {result.transactionSheetName ? ` + "${result.transactionSheetName}"` : ''}
                  {result.gstr9SheetName ? ` + "${result.gstr9SheetName}"` : ''}
                  {result.table8SheetName ? ` + "${result.table8SheetName}"` : ''}
                  {result.portalComparisonSheetName ? ` + "${result.portalComparisonSheetName}"` : ''} · Totals & Differences calculated
                </p>
              </div>
              <div className="flex items-center gap-3 shrink-0">
                <button
                  type="button"
                  onClick={() =>
                    triggerWorkbookDownload(result.workbookBase64, result.downloadId, result.outputFileName)
                  }
                  className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>Download .xlsx</span>
                </button>
                {result.downloadId && (
                  <a
                    href={`/api/download-workbook/${result.downloadId}`}
                    download={result.outputFileName}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-slate-50 hover:bg-slate-100 border border-slate-200 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    <span>Direct Download Link</span>
                  </a>
                )}
              </div>
            </section>

            {/* 4-Column KPI Strip */}
            {kpiTotals && (
              <section className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 bg-white border border-slate-200 rounded-lg divide-y sm:divide-y-0 sm:divide-x divide-slate-200">
                <div className="p-4">
                  <p className="text-xs text-slate-500">GSTR-3B Outward Taxable</p>
                  <p className="mt-1 text-lg font-bold font-mono tabular-nums text-slate-900">
                    ₹{formatInr(kpiTotals.gstr3bTaxable)}
                  </p>
                  <p className="mt-1 text-xs text-slate-500">
                    {result.months.length} month{result.months.length === 1 ? '' : 's'} populated
                  </p>
                </div>
                <div className="p-4">
                  <p className="text-xs text-slate-500">GSTR-3B Output Tax</p>
                  <p className="mt-1 text-lg font-bold font-mono tabular-nums text-slate-900">
                    ₹{formatInr(kpiTotals.gstr3bTax)}
                  </p>
                  <p className="mt-1 text-xs text-slate-500">IGST + CGST + SGST (3.1a)</p>
                </div>
                <div className="p-4">
                  <p className="text-xs text-slate-500">GSTR-3B All Other ITC (4A5)</p>
                  <p className="mt-1 text-lg font-bold font-mono tabular-nums text-slate-900">
                    ₹{formatInr(kpiTotals.itcClaimed)}
                  </p>
                  <p className="mt-1 text-xs text-slate-500">
                    {kpiTotals.itcReversed !== 0
                      ? `Less 4(B) ₹${formatInr(kpiTotals.itcReversed)} · Net ₹${formatInr(kpiTotals.netItc3bTotal)}`
                      : 'Table 4(A)(5) · Turnover 0.00'}
                  </p>
                </div>
                <div className="p-4">
                  <p className="text-xs text-slate-500">Flagged Variances</p>
                  <p
                    className={`mt-1 text-lg font-bold font-mono tabular-nums ${
                      kpiTotals.flaggedVariances > 0 ? 'text-rose-700' : 'text-emerald-700'
                    }`}
                  >
                    {kpiTotals.flaggedVariances}
                  </p>
                  <p className="mt-1 text-xs text-slate-500">
                    Sheet "{result.templateSheetName}"
                  </p>
                </div>
              </section>
            )}

            {/* Uploaded Files Mapping & Audit */}
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
                <h2 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
                  <FileCheck2 className="w-4 h-4 text-teal-700" aria-hidden="true" />
                  <span>Uploaded Files → Generated Report Mapping ({result.sources.length} files)</span>
                </h2>
                <span className="text-xs text-slate-500">
                  {result.usedUploadedTemplate
                    ? `Updated uploaded template "${result.templateSheetName}" (formulas preserved)`
                    : `Generated standard FY 2025-26 sheet "${result.templateSheetName}"`}
                </span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                      <th className="py-2.5 px-4 whitespace-nowrap">Uploaded File</th>
                      <th className="py-2.5 px-4 whitespace-nowrap">Source Slot</th>
                      <th className="py-2.5 px-4 whitespace-nowrap">Mapped Report Section</th>
                      <th className="py-2.5 px-4 whitespace-nowrap">Detected → Included Months</th>
                      <th className="py-2.5 px-4 whitespace-nowrap">Status</th>
                      <th className="py-2.5 px-4 whitespace-nowrap">Extraction Summary</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-xs">
                    {result.sources.map((src, i) => {
                      const mapped = src.mappedMonths ?? src.detectedMonths;
                      const excluded = src.excludedMonths ?? [];
                      const status = src.status ?? (mapped.length > 0 ? 'mapped' : 'empty');
                      return (
                        <tr key={`${src.fileName}-${i}`} className="hover:bg-slate-50/70">
                          <td className="py-2.5 px-4 font-semibold text-slate-900 whitespace-nowrap">
                            {src.fileName}
                          </td>
                          <td className="py-2.5 px-4 text-slate-700 whitespace-nowrap">
                            {SOURCE_TYPE_LABELS[src.fileType] ?? src.fileType}
                          </td>
                          <td className="py-2.5 px-4 font-mono text-[11px] text-slate-700">
                            {src.targetSection ?? '—'}
                          </td>
                          <td className="py-2.5 px-4 font-mono text-slate-700">
                            {src.detectedMonths.length > 0 ? (
                              <div className="flex flex-wrap items-center gap-1.5">
                                <span>{mapped.length > 0 ? mapped.join(', ') : 'None included'}</span>
                                {excluded.length > 0 && (
                                  <span className="text-amber-700">(excluded: {excluded.join(', ')})</span>
                                )}
                              </div>
                            ) : (
                              'No months detected'
                            )}
                          </td>
                          <td className="py-2.5 px-4 whitespace-nowrap">
                            {status === 'mapped' && (
                              <span className="inline-flex items-center gap-1 font-medium text-emerald-700">
                                <CheckCircle2 className="w-3.5 h-3.5" aria-hidden="true" />
                                <span>Mapped</span>
                              </span>
                            )}
                            {status === 'partial' && (
                              <span className="inline-flex items-center gap-1 font-medium text-amber-700">
                                <AlertCircle className="w-3.5 h-3.5" aria-hidden="true" />
                                <span>Partial</span>
                              </span>
                            )}
                            {status === 'excluded' && (
                              <span className="inline-flex items-center gap-1 font-medium text-rose-700">
                                <AlertCircle className="w-3.5 h-3.5" aria-hidden="true" />
                                <span>Scope Mismatch</span>
                              </span>
                            )}
                            {status === 'empty' && (
                              <span className="inline-flex items-center gap-1 font-medium text-slate-500">
                                <AlertCircle className="w-3.5 h-3.5" aria-hidden="true" />
                                <span>No Data</span>
                              </span>
                            )}
                          </td>
                          <td className="py-2.5 px-4 text-slate-600">{src.details}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
              {result.warnings.length > 0 && (
                <div className="px-4 py-3 border-t border-slate-100 bg-amber-50/40 space-y-1">
                  {result.warnings.map((w, idx) => (
                    <p key={idx} className="text-xs text-amber-800">
                      Note: {w}
                    </p>
                  ))}
                </div>
              )}
            </section>

            {/* Summary Matrix Section */}
            <section id="summary" className="space-y-4">
              <div>
                <h2 className="text-lg font-bold text-slate-900">Extracted Monthly Values</h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Review extracted figures mapped to exact rows and columns. Click Adjust Values if you need manual overrides before exporting.
                </p>
              </div>
              <SummaryTables
                months={result.months}
                onUpdateRecord={handleUpdateRecord}
                onExportEdited={handleExportEdited}
                isExporting={isExportingEdited}
              />
            </section>

            {/* Standalone ITC Reversal (Rules 38, 42, 43 & Sec 17(5)) & Net-Off 3B ITC Section */}
            <section id="itc-reversal" className="space-y-4">
              <div>
                <h2 className="text-lg font-bold text-slate-900">
                  ITC Reversal (Rules 38, 42, 43 & Sec 17(5)) & Net-Off GSTR-3B ITC
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Separate Net-Off GSTR-3B ITC statement showing Gross 4(A)(5), Reversals under 4(B)(1)/(2), and Net Available ITC.
                </p>
              </div>
              <ItcReversalReport
                months={result.months}
                reversalSheetName={result.reversalSheetName}
              />
            </section>

            {result.taxLiabilitySummary && (
              <section id="portal-comparison" className="scroll-mt-16">
                <PortalLiabilityComparison
                  summary={result.taxLiabilitySummary}
                  sheetName={result.portalComparisonSheetName}
                />
              </section>
            )}

            {/* Variance Audit Section */}
            <section id="variances" className="space-y-4">
              <div>
                <h2 className="text-lg font-bold text-slate-900">Reconciliation Variance Report</h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Automated differences across GSTR-1, GSTR-3B, GSTR-2B, and Tally Sales & Purchase registers.
                </p>
              </div>
              <VarianceTable variances={result.variances} />
            </section>

            {/* Individual Transaction Mismatch Report */}
            <TransactionMismatchTable
              items={result.transactionMismatches}
              transactionSheetName={result.transactionSheetName}
            />

            {/* GSTR-9 Annual Return & Table 8A Reco Section */}
            <Gstr9Summary
              months={result.months}
              gstr9System={result.gstr9System}
              table8aRegister={result.table8aRegister}
              gstr9RecoLines={result.gstr9RecoLines}
              gstr9WorkingRows={result.gstr9WorkingRows}
              gstr9Table9Rows={result.gstr9Table9Rows}
              gstr9HsnOutward={result.gstr9HsnOutward}
              vendorRecoSummary={result.vendorRecoSummary}
              drc03Checklist={result.drc03Checklist}
              generatedSheets={result.generatedSheets}
              gstr9SheetName={result.gstr9SheetName}
              reversalSheetName={result.reversalSheetName}
            />

            {result.table8Reconciliation && (
              <section id="table8-bridge" className="space-y-4">
                <div>
                  <h2 className="text-lg font-bold text-slate-900">
                    GSTR-9 Table 8 Reconciliation &amp; Working Paper Bridge
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Dedicated sheet &amp; audit bridge covering Formula 8A–8K, 8A vs 2B spillover/IMS checks, composite-key matching &amp; Sec 17(5) / Rule 42-43 / 6H variance breakup.
                  </p>
                </div>
                <Table8BridgeReport
                  report={result.table8Reconciliation}
                  sheetName={result.table8SheetName}
                />
              </section>
            )}
          </>
        ) : (
          <section
            id="summary"
            className="bg-white border border-dashed border-slate-300 rounded-lg p-10 text-center space-y-3"
          >
            <h2 className="text-base font-semibold text-slate-900">No Reconciliation Run Yet</h2>
            <p className="text-sm text-slate-500 max-w-xl mx-auto">
              Upload your GSTR-3B PDF, GSTR-1 PDF, GSTR-2B Excel, and Tally registers above—or click Load Sample April 2025 Kit—to inspect extracted monthly figures, flag variances, and download the updated Excel sheet.
            </p>
          </section>
        )}

        {/* Exact Cell Mapping Reference */}
        <section id="mapping" className="space-y-4">
          <div>
            <h2 className="text-lg font-bold text-slate-900">Workbook Cell Mapping & Formula Guardrails</h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Target sheet: <span className="font-mono text-slate-700">Compairion Sheet -2025-26</span>. Formula cells in Columns G, N, U, and any existing formula cells across Q–U are protected against overwrites.
            </p>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-slate-50/70">
                    <th className="py-2.5 px-4 whitespace-nowrap">Section</th>
                    <th className="py-2.5 px-4 whitespace-nowrap">Rows</th>
                    <th className="py-2.5 px-4 whitespace-nowrap">Target Columns</th>
                    <th className="py-2.5 px-4 whitespace-nowrap">Extraction & Mapping Rule</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-xs">
                  {MAPPING_RULES.map((item) => (
                    <tr key={item.section} className="hover:bg-slate-50/70">
                      <td className="py-2.5 px-4 font-semibold text-slate-900 whitespace-nowrap">
                        {item.section}
                      </td>
                      <td className="py-2.5 px-4 font-mono text-slate-700 whitespace-nowrap">
                        {item.rows}
                      </td>
                      <td className="py-2.5 px-4 font-mono text-slate-700 whitespace-nowrap">
                        {item.cols}
                      </td>
                      <td className="py-2.5 px-4 text-slate-600">{item.rule}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </section>
      </main>

      {showSettingsModal && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="api-key-modal-title"
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4"
        >
          <div className="w-full max-w-md bg-white border border-slate-200 rounded-lg shadow-xl p-5 space-y-4">
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 id="api-key-modal-title" className="text-base font-semibold text-slate-900">
                  Optional Gemini API Key (Scanned PDF Fallback)
                </h2>
                <p className="text-xs text-slate-500 mt-1">
                  Excel (.xlsx/.xls), CSV, and standard text-based PDFs (GSTR-3B, GSTR-1, GSTR-2B, Tally Sales/Purchase, Table 8A, and GSTR-9 System) run 100% offline with no API key. A Gemini API key is only needed for scanned/image-only PDFs or unrecognized custom layouts.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowSettingsModal(false)}
                className="p-1 text-slate-400 hover:text-slate-700 rounded cursor-pointer"
                aria-label="Close settings"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={handleSaveApiKey} className="space-y-4">
              <div>
                <label htmlFor="gemini-key-input" className="block text-xs font-medium text-slate-700 mb-1">
                  GEMINI_API_KEY
                </label>
                <input
                  id="gemini-key-input"
                  type="password"
                  value={apiKeyInput}
                  onChange={(e) => setApiKeyInput(e.target.value)}
                  placeholder={desktopStatus.hasGeminiKey ? '•••••••• (already configured — enter new key to replace)' : 'AIza...'}
                  className="w-full px-3 py-2 text-xs font-mono bg-slate-50 border border-slate-300 rounded-md focus:outline-none focus:border-teal-600"
                />
              </div>
              <div className="flex items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setShowSettingsModal(false)}
                  className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-md cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={isSavingKey}
                  className="px-4 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 disabled:opacity-60 rounded-md cursor-pointer"
                >
                  {isSavingKey ? 'Saving...' : 'Save Key'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
