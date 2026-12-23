import React from 'react';
import type { TaxLiabilityComparisonMonth, TaxLiabilityComparisonSummary } from '../types/gst';
import { formatInr, sumTax } from '../utils/formatters';

interface PortalLiabilityComparisonProps {
  summary: TaxLiabilityComparisonSummary;
  sheetName?: string;
}

const round2 = (n: number) => Math.round((n || 0) * 100) / 100;

function renderDiffCell(diff: number): React.ReactNode {
  const rounded = round2(diff);
  const colorClass =
    Math.abs(rounded) <= 1
      ? 'text-slate-500'
      : rounded > 0
      ? 'text-amber-700 font-medium'
      : 'text-rose-700 font-medium';
  return (
    <td className={`py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap ${colorClass}`}>
      {formatInr(rounded)}
    </td>
  );
}

function renderRow(row: TaxLiabilityComparisonMonth, isTotal = false): React.ReactNode {
  const liab1 = sumTax(row.summaryLiability1);
  const paid3b = sumTax(row.summaryPaid3b);
  const drc03 = sumTax(row.drc03Paid);
  const liabDiff = round2(paid3b + drc03 - liab1);
  const rcm3bTax = sumTax(row.rcm3b);
  const rcm2bTax = sumTax(row.rcm2b);
  const itc2bTax = sumTax(row.itc2bNonRcm);
  const itc3bExclTax = sumTax(row.itc3bExclReversal);
  const itcRev4bTax = sumTax(row.itcReversed4bDerived);
  const itc3bNetTax = sumTax(row.itc3bConsideringReversal);
  const netItcDiff = round2(itc3bNetTax - itc2bTax);

  return (
    <tr
      key={row.monthKey}
      className={
        isTotal
          ? 'bg-slate-900 text-white font-semibold'
          : 'hover:bg-slate-50/80 transition-colors'
      }
    >
      <td className="py-2 px-3 whitespace-nowrap">{row.monthLabel}</td>
      <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
        {formatInr(liab1)}
      </td>
      <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
        {formatInr(paid3b)}
      </td>
      {isTotal ? (
        <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
          {formatInr(liabDiff)}
        </td>
      ) : (
        renderDiffCell(liabDiff)
      )}
      <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
        {formatInr(rcm3bTax)}
      </td>
      <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
        {formatInr(rcm2bTax)}
      </td>
      <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
        {formatInr(itc2bTax)}
      </td>
      <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
        {formatInr(itc3bExclTax)}
      </td>
      <td
        className={`py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap ${
          isTotal ? 'text-amber-200' : itcRev4bTax > 0 ? 'text-amber-700 font-medium' : 'text-slate-600'
        }`}
      >
        {formatInr(itcRev4bTax)}
      </td>
      <td
        className={`py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap ${
          isTotal ? 'bg-emerald-900/50 text-emerald-200' : 'bg-emerald-50/40 font-medium text-emerald-900'
        }`}
      >
        {formatInr(itc3bNetTax)}
      </td>
      {isTotal ? (
        <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
          {formatInr(netItcDiff)}
        </td>
      ) : (
        renderDiffCell(netItcDiff)
      )}
      <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
        {formatInr(drc03)}
      </td>
    </tr>
  );
}

export const PortalLiabilityComparison: React.FC<PortalLiabilityComparisonProps> = ({
  summary,
  sheetName,
}) => {
  const { totals } = summary;
  const totalRev = totals.itcReversed4bDerived;
  const totalNet = totals.itc3bConsideringReversal;
  const totalExcl = totals.itc3bExclReversal;
  const total2b = totals.itc2bNonRcm;

  return (
    <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
      <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
        <div>
          <h3 className="text-sm font-semibold text-slate-900">
            GST Portal Tax Liability &amp; ITC Comparison (GSTR-1 / 2B vs GSTR-3B)
          </h3>
          <p className="text-xs text-slate-500 mt-0.5">
            {summary.gstin ? `GSTIN ${summary.gstin} · ` : ''}
            FY {summary.financialYear}
            {summary.tradeName || summary.legalName
              ? ` · ${summary.tradeName || summary.legalName}`
              : ''}
            {' · '}Auto-populates missing months &amp; Section 4(B) ITC reversals from Portal Comparison sheet
          </p>
        </div>
        <span className="font-mono text-xs text-slate-600">
          Sheet: {sheetName || 'Portal Liability vs 3B-2B'}
        </span>
      </div>

      {/* Headwise ITC Split Banner */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-3 p-3 bg-slate-50/50 border-b border-slate-200 text-xs">
        <div className="bg-white border border-slate-200 rounded p-2.5">
          <div className="text-slate-500 font-medium">3B Gross ITC (Excl. Reversal) vs 2B Non-RCM</div>
          <div className="mt-1 font-mono text-slate-800">
            IGST {formatInr(totalExcl.igst)} | CGST {formatInr(totalExcl.cgst)} | SGST {formatInr(totalExcl.sgst)}
          </div>
          <div className="text-[11px] text-slate-500 mt-0.5 font-mono">
            2B Non-RCM: IGST {formatInr(total2b.igst)} | CGST {formatInr(total2b.cgst)} | SGST {formatInr(total2b.sgst)}
          </div>
        </div>
        <div className="bg-white border border-amber-200 rounded p-2.5">
          <div className="text-amber-800 font-medium">Derived ITC Reversed 4(B) (Gross − Net)</div>
          <div className="mt-1 font-mono text-amber-900 font-semibold">
            IGST {formatInr(totalRev.igst)} | CGST {formatInr(totalRev.cgst)} | SGST {formatInr(totalRev.sgst)}
          </div>
          <div className="text-[11px] text-amber-700 mt-0.5 font-mono">
            Total 4(B) Reversed: ₹ {formatInr(sumTax(totalRev))}
          </div>
        </div>
        <div className="bg-white border border-emerald-200 rounded p-2.5">
          <div className="text-emerald-800 font-medium">3B Net ITC Claimed (Considering Reversal)</div>
          <div className="mt-1 font-mono text-emerald-900 font-semibold">
            IGST {formatInr(totalNet.igst)} | CGST {formatInr(totalNet.cgst)} | SGST {formatInr(totalNet.sgst)}
          </div>
          <div className="text-[11px] text-emerald-700 mt-0.5 font-mono">
            Total Net ITC: ₹ {formatInr(sumTax(totalNet))}
          </div>
        </div>
      </div>

      <div className="overflow-x-auto">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
              <th className="py-2.5 px-3 whitespace-nowrap">Month</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap">GSTR-1/2B Liability Tax</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap">GSTR-3B Paid Tax</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap">Shortfall/Excess (Liab)</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap">RCM 3B (3.1d)</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap">RCM 2B</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap">2B Non-RCM ITC</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap">3B Gross ITC (Excl Rev)</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap text-amber-800">ITC Reversed 4(B)</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap bg-emerald-50/70 text-emerald-900">
                3B Net ITC (Considering Rev)
              </th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap">Net ITC Diff (3B Net - 2B)</th>
              <th className="py-2.5 px-2.5 text-right whitespace-nowrap">DRC-03 Paid</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 text-xs">
            {summary.months.map((m) => renderRow(m, false))}
          </tbody>
          <tfoot>{renderRow({ ...totals, monthKey: 'TOTAL', monthLabel: 'FY TOTAL' }, true)}</tfoot>
        </table>
      </div>
    </div>
  );
};
