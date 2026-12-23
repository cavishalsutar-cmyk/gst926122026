import { AlertTriangle, CheckCircle2, FileSpreadsheet, Info } from 'lucide-react';
import React, { useMemo, useState } from 'react';
import type {
  Drc03ActionItem,
  Gstr9RecoLine,
  Gstr9SystemSummary,
  Gstr9WorkingRow,
  MonthlyGstRecord,
  Table8aRegisterSummary,
  TaxBreakdown,
  VendorRecoSummaryItem,
} from '../types/gst';
import { formatInr, sumTax } from '../utils/formatters';

interface Gstr9SummaryProps {
  months?: MonthlyGstRecord[];
  gstr9System?: Gstr9SystemSummary | null;
  table8aRegister?: Table8aRegisterSummary | null;
  gstr9RecoLines?: Gstr9RecoLine[];
  gstr9WorkingRows?: Gstr9WorkingRow[];
  vendorRecoSummary?: VendorRecoSummaryItem[];
  drc03Checklist?: Drc03ActionItem[];
  generatedSheets?: string[];
  gstr9SheetName?: string;
  reversalSheetName?: string;
}

type Gstr9Tab = 'working' | 'reversals' | 'drc03' | 'vendors' | 'audit8a';

export const Gstr9Summary: React.FC<Gstr9SummaryProps> = ({
  months = [],
  gstr9System,
  table8aRegister,
  gstr9RecoLines = [],
  gstr9WorkingRows = [],
  vendorRecoSummary = [],
  drc03Checklist = [],
  generatedSheets = [],
  gstr9SheetName,
  reversalSheetName,
}) => {
  const [activeTab, setActiveTab] = useState<Gstr9Tab>('working');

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

  const reversalTotals = useMemo(() => {
    const r2 = (n: number) => Math.round((n || 0) * 100) / 100;
    return months.reduce(
      (acc, m) => {
        const g = m.inwardGstr3bItc ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
        const r1 = m.itcReversed4b1 ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
        const r2v = m.itcReversed4b2 ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
        const grossTax = sumTax(g);
        const rev1Tax = sumTax(r1);
        const rev2Tax = sumTax(r2v);
        const totalRevTax = r2(rev1Tax + rev2Tax);
        const netTax = r2(grossTax - totalRevTax);
        const net2bTax = r2(sumTax(m.inwardGstr2b) - sumTax(m.creditNote2b));

        acc.grossTax = r2(acc.grossTax + grossTax);
        acc.rev1Tax = r2(acc.rev1Tax + rev1Tax);
        acc.rev2Tax = r2(acc.rev2Tax + rev2Tax);
        acc.totalRevTax = r2(acc.totalRevTax + totalRevTax);
        acc.netTax = r2(acc.netTax + netTax);
        acc.net2bTax = r2(acc.net2bTax + net2bTax);
        acc.grossIgst = r2(acc.grossIgst + g.igst);
        acc.grossCgst = r2(acc.grossCgst + g.cgst);
        acc.grossSgst = r2(acc.grossSgst + g.sgst);
        acc.revIgst = r2(acc.revIgst + r1.igst + r2v.igst);
        acc.revCgst = r2(acc.revCgst + r1.cgst + r2v.cgst);
        acc.revSgst = r2(acc.revSgst + r1.sgst + r2v.sgst);
        acc.netIgst = r2(acc.netIgst + g.igst - r1.igst - r2v.igst);
        acc.netCgst = r2(acc.netCgst + g.cgst - r1.cgst - r2v.cgst);
        acc.netSgst = r2(acc.netSgst + g.sgst - r1.sgst - r2v.sgst);
        return acc;
      },
      {
        grossTax: 0,
        rev1Tax: 0,
        rev2Tax: 0,
        totalRevTax: 0,
        netTax: 0,
        net2bTax: 0,
        grossIgst: 0,
        grossCgst: 0,
        grossSgst: 0,
        revIgst: 0,
        revCgst: 0,
        revSgst: 0,
        netIgst: 0,
        netCgst: 0,
        netSgst: 0,
      },
    );
  }, [months]);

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
            Tables 4–14 Working ({gstr9WorkingRows.length})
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
        <div className="space-y-5">
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
              <div>
                <h3 className="text-sm font-semibold text-slate-900">
                  ITC Reversal Schedule (CGST Rules 38, 42, 43 & Section 17(5)) & Net-Off GSTR-3B ITC
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Separates Gross Table 4(A)(5) ITC, Table 4(B)(1) [Rules 38, 42, 43 & Sec 17(5)], Table 4(B)(2) [Others], and Net-Off GSTR-3B ITC [4(A)(5) − 4(B)].
                </p>
              </div>
              <span className="font-mono text-xs text-slate-600">
                Sheet: {reversalSheetName || 'ITC Reversal & Net 3B ITC'}
              </span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                    <th className="py-2.5 px-3 whitespace-nowrap">Month</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">3B Gross 4(A)(5)</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">4(B)(1) Rules 38,42,43 & 17(5)</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">4(B)(2) Others</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">Total Reversed 4(B)</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap bg-emerald-50/70 text-emerald-900">
                      Net-Off 3B ITC (4A5 - 4B)
                    </th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">GSTR-2B Net ITC</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">Diff (2B Net - 3B Net)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-xs">
                  {months.map((m) => {
                    const grossTax = sumTax(m.inwardGstr3bItc);
                    const rev1Tax = sumTax(m.itcReversed4b1);
                    const rev2Tax = sumTax(m.itcReversed4b2);
                    const totRev = Math.round((rev1Tax + rev2Tax) * 100) / 100;
                    const netTax = Math.round((grossTax - totRev) * 100) / 100;
                    const net2bTax = Math.round((sumTax(m.inwardGstr2b) - sumTax(m.creditNote2b)) * 100) / 100;
                    const diffNet = Math.round((net2bTax - netTax) * 100) / 100;
                    return (
                      <tr key={`rev-${m.monthKey}`} className="hover:bg-slate-50/70">
                        <td className="py-2 px-3 font-medium text-slate-900 whitespace-nowrap">{m.monthLabel}</td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(grossTax)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums text-rose-700 whitespace-nowrap">
                          {formatInr(rev1Tax)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-700 whitespace-nowrap">
                          {formatInr(rev2Tax)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums font-medium text-rose-800 whitespace-nowrap">
                          {formatInr(totRev)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums font-semibold text-emerald-900 bg-emerald-50/50 whitespace-nowrap">
                          {formatInr(netTax)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                          {formatInr(net2bTax)}
                        </td>
                        <td
                          className={`py-2 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                            diffNet < -10 ? 'text-rose-700' : Math.abs(diffNet) > 10 ? 'text-amber-700' : 'text-emerald-700'
                          }`}
                        >
                          {formatInr(diffNet)}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
                <tfoot>
                  <tr className="border-t-2 border-slate-200 bg-slate-100/80 font-mono text-xs font-bold text-slate-900">
                    <td className="py-2.5 px-3 font-sans">GRAND TOTAL</td>
                    <td className="py-2.5 px-3 text-right tabular-nums">{formatInr(reversalTotals.grossTax)}</td>
                    <td className="py-2.5 px-3 text-right tabular-nums text-rose-700">{formatInr(reversalTotals.rev1Tax)}</td>
                    <td className="py-2.5 px-3 text-right tabular-nums">{formatInr(reversalTotals.rev2Tax)}</td>
                    <td className="py-2.5 px-3 text-right tabular-nums text-rose-800">{formatInr(reversalTotals.totalRevTax)}</td>
                    <td className="py-2.5 px-3 text-right tabular-nums text-emerald-900 bg-emerald-100/70">
                      {formatInr(reversalTotals.netTax)}
                    </td>
                    <td className="py-2.5 px-3 text-right tabular-nums">{formatInr(reversalTotals.net2bTax)}</td>
                    <td className="py-2.5 px-3 text-right tabular-nums">
                      {formatInr(Math.round((reversalTotals.net2bTax - reversalTotals.netTax) * 100) / 100)}
                    </td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>

          {/* Head-wise IGST / CGST / SGST Breakup matching GSTR-3B 4(A)(5) - 4(B) = Net ITC */}
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 bg-slate-50/70">
              <h3 className="text-sm font-semibold text-slate-900">
                Head-Wise Breakup (IGST / CGST / SGST) — Annual Net-Off GSTR-3B ITC vs Reversals
              </h3>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                    <th className="py-2.5 px-4 whitespace-nowrap">GSTR-3B ITC Line Item</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap">IGST</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap">CGST</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap">SGST</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap bg-slate-50/60">Total Tax</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-[13px]">
                  <tr className="hover:bg-slate-50/70">
                    <td className="py-2.5 px-4 font-medium text-slate-900">Gross GSTR-3B Table 4(A)(5) All Other ITC</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums">{formatInr(reversalTotals.grossIgst)}</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums">{formatInr(reversalTotals.grossCgst)}</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums">{formatInr(reversalTotals.grossSgst)}</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums font-semibold bg-slate-50/60">
                      {formatInr(reversalTotals.grossTax)}
                    </td>
                  </tr>
                  <tr className="hover:bg-rose-50/40 text-rose-800">
                    <td className="py-2.5 px-4 font-medium">Less: Table 4(B) Reversals (Rules 38, 42, 43 & Sec 17(5) + Others)</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums">{formatInr(reversalTotals.revIgst)}</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums">{formatInr(reversalTotals.revCgst)}</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums">{formatInr(reversalTotals.revSgst)}</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums font-semibold bg-rose-50/60">
                      {formatInr(reversalTotals.totalRevTax)}
                    </td>
                  </tr>
                  <tr className="bg-emerald-50/60 font-semibold text-emerald-950">
                    <td className="py-2.5 px-4">Net-Off GSTR-3B ITC Available [4(A)(5) minus 4(B)]</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums">{formatInr(reversalTotals.netIgst)}</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums">{formatInr(reversalTotals.netCgst)}</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums">{formatInr(reversalTotals.netSgst)}</td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums bg-emerald-100/70">
                      {formatInr(reversalTotals.netTax)}
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* TAB 3: GSTR-9 Working Sheet (Tables 4-14) */}
      {activeTab === 'working' && gstr9WorkingRows.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                GSTR-9 Table-by-Table Working Sheet (Tables 4–14)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Auto-computed filing values across Outward (Part II), ITC/8D (Part III), Tax Paid (Part IV), and Amendments (Part V).
              </p>
            </div>
            <span className="font-mono text-xs text-slate-600">Sheet: GSTR-9 Working (Tables 4-14)</span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                  <th className="py-2.5 px-3 whitespace-nowrap">Table</th>
                  <th className="py-2.5 px-3 whitespace-nowrap">Description & Source</th>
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
                {gstr9WorkingRows.map((row) => {
                  const isKey = row.tableNo.includes('6J') || row.tableNo.includes('8D') || row.tableNo.includes('4N');
                  return (
                    <tr key={row.tableNo} className={isKey ? 'bg-slate-50/80 font-medium' : 'hover:bg-slate-50/60'}>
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
