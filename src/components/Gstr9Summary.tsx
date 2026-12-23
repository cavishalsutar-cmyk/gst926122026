import { AlertTriangle, CheckCircle2, FileSpreadsheet, Info } from 'lucide-react';
import React, { useMemo, useState } from 'react';
import type {
  Drc03ActionItem,
  Gstr9RecoLine,
  Gstr9SystemSummary,
  Gstr9Table9Row,
  Gstr9WorkingRow,
  HsnSummaryItem,
  MonthlyGstRecord,
  Table8aRegisterSummary,
  TaxBreakdown,
  VendorRecoSummaryItem,
} from '../types/gst';
import { formatInr, sumTax } from '../utils/formatters';
import { ItcReversalReport } from './ItcReversalReport';

interface Gstr9SummaryProps {
  months?: MonthlyGstRecord[];
  gstr9System?: Gstr9SystemSummary | null;
  table8aRegister?: Table8aRegisterSummary | null;
  gstr9RecoLines?: Gstr9RecoLine[];
  gstr9WorkingRows?: Gstr9WorkingRow[];
  gstr9Table9Rows?: Gstr9Table9Row[];
  gstr9HsnOutward?: HsnSummaryItem[];
  vendorRecoSummary?: VendorRecoSummaryItem[];
  drc03Checklist?: Drc03ActionItem[];
  generatedSheets?: string[];
  gstr9SheetName?: string;
  reversalSheetName?: string;
}

type Gstr9Tab = 'working' | 'reversals' | 'drc03' | 'vendors' | 'audit8a';
type PartFilter = 'ALL' | 'Part II' | 'Part III' | 'Part IV' | 'Part V-VI';

export const Gstr9Summary: React.FC<Gstr9SummaryProps> = ({
  months = [],
  gstr9System,
  table8aRegister,
  gstr9RecoLines = [],
  gstr9WorkingRows = [],
  gstr9Table9Rows = [],
  gstr9HsnOutward = [],
  vendorRecoSummary = [],
  drc03Checklist = [],
  generatedSheets = [],
  gstr9SheetName,
  reversalSheetName,
}) => {
  const [activeTab, setActiveTab] = useState<Gstr9Tab>('working');
  const [partFilter, setPartFilter] = useState<PartFilter>('ALL');

  const filteredWorkingRows = useMemo(() => {
    if (partFilter === 'ALL') return gstr9WorkingRows;
    if (partFilter === 'Part V-VI') {
      return gstr9WorkingRows.filter((r) => r.part === 'Part V' || r.part === 'Part VI');
    }
    return gstr9WorkingRows.filter((r) => r.part === partFilter);
  }, [gstr9WorkingRows, partFilter]);

  const hasReversalData = months.some(
    (m) => m.inwardGstr3bItc || m.itcReversed4b1 || m.itcReversed4b2 || m.netItc3b,
  );

  const hasAny = Boolean(
    hasReversalData ||
      gstr9System ||
      table8aRegister ||
      gstr9RecoLines.length > 0 ||
      gstr9WorkingRows.length > 0 ||
      vendorRecoSummary.length > 0 ||
      drc03Checklist.length > 0,
  );
  if (!hasAny) return null;

  const vendorTotals = useMemo(() => {
    return vendorRecoSummary.reduce(
      (acc, v) => {
        acc.txCount += v.txCount;
        acc.tallyTaxable += v.tallyTaxable;
        acc.tallyTax += v.tallyTax;
        acc.portal2bTaxable += v.portal2bTaxable;
        acc.portal2bTax += v.portal2bTax;
        acc.t8aTaxable += v.table8aEligibleTaxable;
        acc.t8aTax += v.table8aEligibleTax;
        acc.ineligTax += v.table8aIneligibleTax;
        acc.taxableDiff += v.taxableDiff;
        acc.taxDiff += v.taxDiff;
        return acc;
      },
      {
        txCount: 0,
        tallyTaxable: 0,
        tallyTax: 0,
        portal2bTaxable: 0,
        portal2bTax: 0,
        t8aTaxable: 0,
        t8aTax: 0,
        ineligTax: 0,
        taxableDiff: 0,
        taxDiff: 0,
      },
    );
  }, [vendorRecoSummary]);

  const systemRows: Array<{ ref: string; label: string; val: TaxBreakdown | null }> = gstr9System
    ? [
        { ref: 'Table 4N', label: 'Outward Taxable Supplies (Tax Payable)', val: gstr9System.table4Outward },
        { ref: 'Table 5M', label: 'Outward Exempt / Nil / Non-GST Supplies', val: gstr9System.table5Exempt },
        { ref: 'Table 6A', label: 'Total ITC Availed via GSTR-3B', val: gstr9System.table6aItc3b },
        { ref: 'Table 6O', label: 'Total ITC Classified (6B–6H)', val: gstr9System.table6bInputsItc },
        { ref: 'Table 8A', label: 'System Auto-Drafted ITC (GSTR-2A/2B)', val: gstr9System.table8aAutoItc },
        { ref: 'Table 9', label: 'Tax Payable Declared in Returns', val: gstr9System.table9TaxPayable },
        { ref: 'Table 9 (ITC)', label: 'Tax Paid Through ITC', val: gstr9System.table9TaxPaidItc },
        { ref: 'Table 9 (Cash)', label: 'Tax Paid Through Cash', val: gstr9System.table9TaxPaidCash },
      ]
    : [];

  return (
    <section id="gstr9" className="space-y-5">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h2 className="text-lg font-bold text-slate-900">GSTR-9 Annual Return Suite & Table 8A Reconciliation</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Complete GSTR-9 filing schedules benchmarked against leading GST platforms (ClearTax, TallyPrime, IRISGST, Taxmann)
            {gstr9SheetName ? ` · Exported across ${generatedSheets.length || 4} Excel worksheets` : ''}.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
          <button
            type="button"
            onClick={() => setActiveTab('working')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              activeTab === 'working' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Tables 4–19 Auto-Fill ({gstr9WorkingRows.length})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('reversals')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              activeTab === 'reversals' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            ITC Reversal (4B) & Net 3B ITC
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('drc03')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              activeTab === 'drc03' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            DRC-03 & Checklist ({drc03Checklist.length})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('vendors')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              activeTab === 'vendors' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Vendor-Wise 8A Reco ({vendorRecoSummary.length})
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('audit8a')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              activeTab === 'audit8a' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Table 8A & System 9
          </button>
        </div>
      </div>

      {/* Included Excel Worksheets Strip */}
      {generatedSheets.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center gap-2 text-xs">
          <span className="inline-flex items-center gap-1.5 font-semibold text-slate-700 mr-1">
            <FileSpreadsheet className="w-3.5 h-3.5 text-teal-700" aria-hidden="true" />
            <span>Included .xlsx Schedules ({generatedSheets.length}):</span>
          </span>
          {generatedSheets.map((name) => (
            <span
              key={name}
              className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 font-mono text-[11px] border border-slate-200"
            >
              {name}
            </span>
          ))}
        </div>
      )}

      {/* TAB 2: ITC Reversal (Rules 38, 42, 43 & Sec 17(5)) & Net-Off GSTR-3B ITC */}
      {activeTab === 'reversals' && (
        <ItcReversalReport months={months} reversalSheetName={reversalSheetName} />
      )}

      {/* TAB 3: GSTR-9 Working Sheet (Tables 4-19 Auto-Fill) */}
      {activeTab === 'working' && gstr9WorkingRows.length > 0 && (
        <div className="space-y-5">
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 bg-slate-50/70">
              <div>
                <h3 className="text-sm font-semibold text-slate-900">
                  GSTR-9 Auto-Filled Return Schedule (Portal Tables 4–19)
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Auto-populated directly from your uploaded GSTR-1, GSTR-3B, GSTR-2B, Table 8A Register & Tally Books.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-1">
                {(['ALL', 'Part II', 'Part III', 'Part IV', 'Part V-VI'] as const).map((pf) => (
                  <button
                    key={pf}
                    type="button"
                    onClick={() => setPartFilter(pf)}
                    className={`px-2.5 py-1 text-[11px] font-medium rounded border transition-colors cursor-pointer ${
                      partFilter === pf
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-100'
                    }`}
                  >
                    {pf === 'ALL'
                      ? 'All (4–19)'
                      : pf === 'Part II'
                        ? 'Tables 4–5'
                        : pf === 'Part III'
                          ? 'Tables 6–8'
                          : pf === 'Part IV'
                            ? 'Table 9'
                            : 'Tables 10–19'}
                  </button>
                ))}
              </div>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                    <th className="py-2.5 px-3 whitespace-nowrap">Table</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">Description & Auto-Fill Source</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">Taxable Value</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">IGST</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">CGST</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">SGST</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap bg-slate-50/60">Total Tax</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">System 9 Tax</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">Var. vs Sys</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">Filing Guidance</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-xs">
                  {filteredWorkingRows.map((row) => {
                    const isNetOrTotal =
                      row.tableNo === '4N' ||
                      row.tableNo === '5N' ||
                      row.tableNo === '6O' ||
                      row.tableNo === '7J' ||
                      row.tableNo.startsWith('Turnover');
                    const isSub =
                      row.tableNo === '4H' ||
                      row.tableNo === '4M' ||
                      row.tableNo === '6J' ||
                      row.tableNo === '7H1' ||
                      row.tableNo === '7I' ||
                      row.tableNo === '8D' ||
                      row.tableNo === '8K';
                    return (
                      <tr
                        key={row.tableNo}
                        className={
                          isNetOrTotal
                            ? 'bg-emerald-50/60 font-semibold'
                            : isSub
                              ? 'bg-slate-50/90 font-medium'
                              : 'hover:bg-slate-50/60'
                        }
                      >
                        <td className="py-2.5 px-3 font-mono font-semibold text-slate-900 whitespace-nowrap">
                          <div>{row.tableNo}</div>
                          <div className="text-[10px] font-normal text-slate-500">{row.part}</div>
                        </td>
                        <td className="py-2.5 px-3 text-slate-800 max-w-xs">
                          <div className="font-medium text-slate-900">{row.description}</div>
                          <div className="text-[11px] text-slate-500">{row.sourceRef}</div>
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.taxableValue)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.igst)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.cgst)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.sgst)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums font-semibold text-slate-900 bg-slate-50/60 whitespace-nowrap">
                          {formatInr(row.totalTax)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-700 whitespace-nowrap">
                          {row.systemValueTax > 0 ? formatInr(row.systemValueTax) : '—'}
                        </td>
                        <td
                          className={`py-2.5 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                            Math.abs(row.varianceTax) > 10 ? 'text-rose-700' : 'text-emerald-700'
                          }`}
                        >
                          {row.systemValueTax > 0 ? formatInr(row.varianceTax) : '—'}
                        </td>
                        <td className="py-2.5 px-3 text-slate-600 max-w-xs">{row.filingGuidance}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          {/* Portal Table 9 Tax Paid Matrix */}
          {(partFilter === 'ALL' || partFilter === 'Part IV') && gstr9Table9Rows.length > 0 && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900">
                    Table 9 — Details of Tax Paid as Declared in Returns (Cash + ITC Matrix)
                  </h3>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Auto-filled from GSTR-3B Table 6.1 (Payment of Tax) & Table 5.1 (Interest / Late Fees) and GSTR-9 System Table 9.
                  </p>
                </div>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                      <th className="py-2.5 px-3 whitespace-nowrap">Description</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">Tax Payable</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">Paid Cash</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">ITC: IGST</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">ITC: CGST</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">ITC: SGST</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap bg-slate-50/60">Total Paid</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">Difference</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-xs">
                    {gstr9Table9Rows.map((r9) => (
                      <tr key={r9.description} className="hover:bg-slate-50/70">
                        <td className="py-2 px-3 font-medium text-slate-900 whitespace-nowrap">{r9.description}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(r9.taxPayable)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(r9.paidCash)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(r9.itcIgst)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(r9.itcCgst)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(r9.itcSgst)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums font-semibold bg-slate-50/60">
                          {formatInr(r9.totalPaid)}
                        </td>
                        <td
                          className={`py-2 px-3 text-right font-mono tabular-nums font-semibold ${
                            Math.abs(r9.difference) > 1 ? 'text-rose-700' : 'text-emerald-700'
                          }`}
                        >
                          {formatInr(r9.difference)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Portal Table 17 Outward HSN Summary */}
          {(partFilter === 'ALL' || partFilter === 'Part V-VI') && gstr9HsnOutward.length > 0 && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900">
                    Table 17 — HSN-Wise Summary of Outward Supplies ({gstr9HsnOutward.length} HSN line{gstr9HsnOutward.length === 1 ? '' : 's'})
                  </h3>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Auto-aggregated by HSN Code, Rate & UQC from your uploaded GSTR-1 workbooks.
                  </p>
                </div>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                      <th className="py-2.5 px-3 whitespace-nowrap">HSN Code</th>
                      <th className="py-2.5 px-3 whitespace-nowrap">Description</th>
                      <th className="py-2.5 px-3 whitespace-nowrap">UQC</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">Total Qty</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">Taxable Value</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">Rate %</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">IGST</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">CGST</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">SGST</th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap bg-slate-50/60">Total Tax</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-xs">
                    {gstr9HsnOutward.map((h, idx) => (
                      <tr key={`${h.hsnCode}-${h.taxRate}-${idx}`} className="hover:bg-slate-50/70">
                        <td className="py-2 px-3 font-mono font-semibold text-slate-900 whitespace-nowrap">{h.hsnCode}</td>
                        <td className="py-2 px-3 text-slate-700 max-w-xs truncate">{h.description || '—'}</td>
                        <td className="py-2 px-3 font-mono text-slate-600 whitespace-nowrap">{h.uqc}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(h.totalQuantity)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(h.taxableValue)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{h.taxRate}%</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(h.igst)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(h.cgst)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums">{formatInr(h.sgst)}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums font-semibold bg-slate-50/60">
                          {formatInr(h.totalTax)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}

      {/* TAB 2: DRC-03 & Pre-Filing Checklist */}
      {activeTab === 'drc03' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">DRC-03 & GSTR-9 Pre-Filing Audit Checklist</h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Identifies short-paid outward tax, excess ITC claimed, RCM gaps, Sec 17(5) blocked credits, and invoice follow-ups.
              </p>
            </div>
            <span className="font-mono text-xs text-slate-600">Sheet: DRC-03 & Filing Checklist</span>
          </div>
          {drc03Checklist.length === 0 ? (
            <div className="p-8 text-center text-sm text-slate-500">
              Upload at least two returns/registers to evaluate DRC-03 & GSTR-9 pre-filing checks.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                    <th className="py-2.5 px-4 whitespace-nowrap">Category</th>
                    <th className="py-2.5 px-4 whitespace-nowrap">Pre-Filing Check</th>
                    <th className="py-2.5 px-4 whitespace-nowrap">Status</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap">Tax Impact (₹)</th>
                    <th className="py-2.5 px-4 whitespace-nowrap">Recommended Action</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-xs">
                  {drc03Checklist.map((c) => (
                    <tr
                      key={c.id}
                      className={
                        c.severity === 'critical'
                          ? 'bg-rose-50/30'
                          : c.severity === 'minor'
                            ? 'bg-amber-50/30'
                            : 'hover:bg-slate-50/60'
                      }
                    >
                      <td className="py-2.5 px-4 font-semibold text-slate-800 whitespace-nowrap">{c.category}</td>
                      <td className="py-2.5 px-4 font-medium text-slate-900">{c.checkTitle}</td>
                      <td className="py-2.5 px-4 whitespace-nowrap">
                        {c.severity === 'match' && (
                          <span className="inline-flex items-center gap-1.5 font-medium text-emerald-700">
                            <CheckCircle2 className="w-3.5 h-3.5" aria-hidden="true" />
                            <span>{c.statusLabel}</span>
                          </span>
                        )}
                        {c.severity === 'minor' && (
                          <span className="inline-flex items-center gap-1.5 font-medium text-amber-700">
                            <Info className="w-3.5 h-3.5" aria-hidden="true" />
                            <span>{c.statusLabel}</span>
                          </span>
                        )}
                        {c.severity === 'critical' && (
                          <span className="inline-flex items-center gap-1.5 font-medium text-rose-700">
                            <AlertTriangle className="w-3.5 h-3.5" aria-hidden="true" />
                            <span>{c.statusLabel}</span>
                          </span>
                        )}
                      </td>
                      <td
                        className={`py-2.5 px-4 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                          c.severity === 'critical'
                            ? 'text-rose-700'
                            : c.severity === 'minor'
                              ? 'text-amber-700'
                              : 'text-emerald-700'
                        }`}
                      >
                        {formatInr(c.amountImpact)}
                      </td>
                      <td className="py-2.5 px-4 text-slate-700 max-w-md">{c.recommendedAction}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {/* TAB 3: Vendor-Wise 8A & 2B Reco */}
      {activeTab === 'vendors' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                Vendor-Wise ITC & Table 8A Reconciliation ({vendorRecoSummary.length} suppliers)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Groups Tally Purchase, GSTR-2B, and Table 8A Register by Supplier GSTIN / Party Name.
              </p>
            </div>
            <span className="font-mono text-xs text-slate-600">Sheet: Vendor-Wise ITC & 8A Reco</span>
          </div>
          {vendorRecoSummary.length === 0 ? (
            <div className="p-8 text-center text-sm text-slate-500">
              Upload Tally Purchase, GSTR-2B, or Table 8A Register files to view supplier-wise reconciliation.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                    <th className="py-2.5 px-3 whitespace-nowrap">Supplier GSTIN</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">Party Name</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">Status</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">Tx</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">Tally Tax</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">2B Net Tax</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">8A Elig. Tax</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">8A Inelig.</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">Tax Δ</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">Vendor Action</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-xs">
                  {vendorRecoSummary.map((v) => (
                    <tr
                      key={v.id}
                      className={
                        v.status === 'matched'
                          ? 'hover:bg-slate-50/70'
                          : v.status === 'missing_in_books' || v.status === 'mismatch'
                            ? 'bg-rose-50/30'
                            : 'bg-amber-50/30'
                      }
                    >
                      <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">{v.gstin}</td>
                      <td className="py-2 px-3 font-medium text-slate-900 whitespace-nowrap">{v.partyName}</td>
                      <td className="py-2 px-3 whitespace-nowrap">
                        {v.status === 'matched' && <span className="font-medium text-emerald-700">Matched</span>}
                        {v.status === 'excess_in_books' && (
                          <span className="font-medium text-amber-700">Excess in Books</span>
                        )}
                        {v.status === 'missing_in_books' && (
                          <span className="font-medium text-rose-700">Missing in Books</span>
                        )}
                        {v.status === 'ineligible_only' && (
                          <span className="font-medium text-amber-700">Ineligible (8A)</span>
                        )}
                        {v.status === 'mismatch' && <span className="font-medium text-rose-700">Mismatch</span>}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-700">{v.txCount}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                        {formatInr(v.tallyTax)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                        {formatInr(v.portal2bTax)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                        {formatInr(v.table8aEligibleTax)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-600 whitespace-nowrap">
                        {v.table8aIneligibleTax > 0 ? formatInr(v.table8aIneligibleTax) : '—'}
                      </td>
                      <td
                        className={`py-2 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                          Math.abs(v.taxDiff) > 1 ? 'text-rose-700' : 'text-emerald-700'
                        }`}
                      >
                        {formatInr(v.taxDiff)}
                      </td>
                      <td className="py-2 px-3 text-slate-600 max-w-xs">{v.actionNote}</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot>
                  <tr className="border-t-2 border-slate-300 bg-slate-100/90 text-xs font-bold text-slate-900 h-10">
                    <td className="py-2 px-3 whitespace-nowrap">GRAND TOTAL</td>
                    <td className="py-2 px-3 whitespace-nowrap">{vendorRecoSummary.length} vendors</td>
                    <td className="py-2 px-3" />
                    <td className="py-2 px-3 text-right font-mono tabular-nums">{vendorTotals.txCount}</td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(vendorTotals.tallyTax)}
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(vendorTotals.portal2bTax)}
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(vendorTotals.t8aTax)}
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(vendorTotals.ineligTax)}
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(vendorTotals.taxDiff)}
                    </td>
                    <td className="py-2 px-3 text-slate-600 whitespace-nowrap">Ties to Tx Mismatch Report</td>
                  </tr>
                </tfoot>
              </table>
            </div>
          )}
        </div>
      )}

      {/* TAB 4: Table 8A & System 9 Details */}
      {activeTab === 'audit8a' && (
        <div className="space-y-4">
          {table8aRegister && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900">Table 8A Register Summary</h3>
                  <p className="text-xs text-slate-500 mt-0.5">
                    {table8aRegister.rowCount} total row(s) · {table8aRegister.eligibleRows} eligible ·{' '}
                    {table8aRegister.ineligibleRows} ineligible/blocked
                  </p>
                </div>
                <span className="font-mono text-xs text-slate-700">
                  Net 8A ITC: ₹{formatInr(sumTax(table8aRegister.netAvailable8a))}
                </span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                      <th className="py-2.5 px-4 whitespace-nowrap">8A Category</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">Taxable Value</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">IGST</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">CGST</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">SGST</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap bg-slate-50/60">Total Tax</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-[13px]">
                    {[
                      { label: 'Eligible Inward (B2B / B2BA / ISD / IMPG)', val: table8aRegister.eligibleB2b, bold: false },
                      { label: 'Less: Credit Notes (CDNR)', val: table8aRegister.creditNotes, bold: false },
                      { label: 'Net Eligible 8A Available (Table 8A)', val: table8aRegister.netAvailable8a, bold: true },
                      { label: 'Ineligible / Blocked Rows (Excluded)', val: table8aRegister.ineligible, bold: false },
                    ].map((row) => (
                      <tr key={row.label} className={row.bold ? 'bg-teal-50/40 font-semibold' : 'hover:bg-slate-50/70'}>
                        <td className="py-2 px-4 text-slate-900 whitespace-nowrap">{row.label}</td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.val.taxableValue)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.val.igst)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.val.cgst)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.val.sgst)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums font-semibold text-slate-900 bg-slate-50/60 whitespace-nowrap">
                          {formatInr(sumTax(row.val))}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {gstr9System && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
                <h3 className="text-sm font-semibold text-slate-900">
                  GSTR-9 System Generated Figures (FY {gstr9System.financialYear})
                </h3>
                <span className="text-xs text-slate-500">Auto-populated portal summary</span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                      <th className="py-2.5 px-4 whitespace-nowrap">Table</th>
                      <th className="py-2.5 px-4 whitespace-nowrap">Description</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">Taxable Value</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">IGST</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">CGST</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">SGST</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap bg-slate-50/60">Total Tax</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-[13px]">
                    {systemRows.map((row) => (
                      <tr key={row.ref} className="hover:bg-slate-50/70">
                        <td className="py-2 px-4 font-mono text-xs font-semibold text-slate-800 whitespace-nowrap">
                          {row.ref}
                        </td>
                        <td className="py-2 px-4 text-slate-700 whitespace-nowrap">{row.label}</td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.val?.taxableValue)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.val?.igst)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.val?.cgst)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(row.val?.sgst)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums font-semibold text-slate-900 bg-slate-50/60 whitespace-nowrap">
                          {formatInr(sumTax(row.val))}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {gstr9RecoLines.length > 0 && (
            <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900">GSTR-9 Filing Readiness & Table 8D Audit</h3>
                  <p className="text-xs text-slate-500 mt-0.5">
                    {gstr9RecoLines.filter((l) => l.severity !== 'match').length} item(s) requiring review before filing GSTR-9
                  </p>
                </div>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                      <th className="py-2.5 px-4 whitespace-nowrap">Table</th>
                      <th className="py-2.5 px-4 whitespace-nowrap">Reconciliation Check</th>
                      <th className="py-2.5 px-4 whitespace-nowrap">Status</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">Taxable Δ</th>
                      <th className="py-2.5 px-4 text-right whitespace-nowrap">Total Tax Δ</th>
                      <th className="py-2.5 px-4 whitespace-nowrap">Suggested GSTR-9 Filing Action</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-[13px]">
                    {gstr9RecoLines.map((line) => (
                      <tr key={line.id} className="hover:bg-slate-50/70">
                        <td className="py-2.5 px-4 font-mono text-xs font-semibold text-slate-800 whitespace-nowrap">
                          {line.tableRef}
                        </td>
                        <td className="py-2.5 px-4 text-slate-800">
                          <p className="font-medium text-slate-900">{line.title}</p>
                          <p className="text-xs text-slate-500">{line.note}</p>
                        </td>
                        <td className="py-2.5 px-4 whitespace-nowrap">
                          {line.severity === 'match' && (
                            <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700">
                              <CheckCircle2 className="w-3.5 h-3.5" aria-hidden="true" />
                              <span>Matched</span>
                            </span>
                          )}
                          {line.severity === 'minor' && (
                            <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700">
                              <Info className="w-3.5 h-3.5" aria-hidden="true" />
                              <span>Rounding</span>
                            </span>
                          )}
                          {line.severity === 'critical' && (
                            <span className="inline-flex items-center gap-1.5 text-xs font-medium text-rose-700">
                              <AlertTriangle className="w-3.5 h-3.5" aria-hidden="true" />
                              <span>Action Needed</span>
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(line.taxableDiff)}
                        </td>
                        <td
                          className={`py-2.5 px-4 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                            line.severity === 'critical'
                              ? 'text-rose-700'
                              : line.severity === 'minor'
                                ? 'text-amber-700'
                                : 'text-emerald-700'
                          }`}
                        >
                          {formatInr(line.totalTaxDiff)}
                        </td>
                        <td className="py-2.5 px-4 text-xs text-slate-700 max-w-md">{line.suggestedFilingAction}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}
    </section>
  );
};
