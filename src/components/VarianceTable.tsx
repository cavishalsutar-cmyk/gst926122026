import { AlertTriangle, CheckCircle2, Info } from 'lucide-react';
import React, { useMemo, useState } from 'react';
import type { VarianceFlag } from '../types/gst';
import { formatInr } from '../utils/formatters';

interface VarianceTableProps {
  variances: VarianceFlag[];
}

export const VarianceTable: React.FC<VarianceTableProps> = ({ variances }) => {
  const [filter, setFilter] = useState<'all' | 'flagged' | 'match'>('all');

  const filtered = useMemo(() => {
    if (filter === 'flagged') {
      return variances.filter((v) => v.severity !== 'match');
    }
    if (filter === 'match') {
      return variances.filter((v) => v.severity === 'match');
    }
    return variances;
  }, [variances, filter]);

  const flaggedCount = variances.filter((v) => v.severity !== 'match').length;
  const matchedCount = variances.filter((v) => v.severity === 'match').length;

  return (
    <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
      <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 bg-slate-50/70">
        <div>
          <h3 className="text-sm font-semibold text-slate-900">Cross-Source Variance Audit</h3>
          <p className="text-xs text-slate-500 mt-0.5">
            {flaggedCount} flagged difference{flaggedCount === 1 ? '' : 's'} · {matchedCount} matched check
            {matchedCount === 1 ? '' : 's'}
          </p>
        </div>

        <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
          <button
            type="button"
            onClick={() => setFilter('all')}
            className={`px-3 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              filter === 'all' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            All ({variances.length})
          </button>
          <button
            type="button"
            onClick={() => setFilter('flagged')}
            className={`px-3 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              filter === 'flagged'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Variances ({flaggedCount})
          </button>
          <button
            type="button"
            onClick={() => setFilter('match')}
            className={`px-3 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              filter === 'match' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Matched ({matchedCount})
          </button>
        </div>
      </div>

      {filtered.length === 0 ? (
        <div className="p-8 text-center text-sm text-slate-500">
          No reconciliation checks match the selected filter. Upload both portal returns and Tally registers to compare variances.
        </div>
      ) : (
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                <th className="py-2.5 px-4 whitespace-nowrap">Month</th>
                <th className="py-2.5 px-4 whitespace-nowrap">Comparison</th>
                <th className="py-2.5 px-4 whitespace-nowrap">Status</th>
                <th className="py-2.5 px-4 text-right whitespace-nowrap">Taxable Δ</th>
                <th className="py-2.5 px-4 text-right whitespace-nowrap">IGST Δ</th>
                <th className="py-2.5 px-4 text-right whitespace-nowrap">CGST Δ</th>
                <th className="py-2.5 px-4 text-right whitespace-nowrap">SGST Δ</th>
                <th className="py-2.5 px-4 text-right whitespace-nowrap">Total Tax Δ</th>
                <th className="py-2.5 px-4 whitespace-nowrap">Audit Note</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-[13px]">
              {filtered.map((v) => (
                <tr key={v.id} className="hover:bg-slate-50/70 h-10">
                  <td className="py-2 px-4 font-medium text-slate-900 whitespace-nowrap">{v.monthLabel}</td>
                  <td className="py-2 px-4 text-slate-700 whitespace-nowrap">{v.comparison}</td>
                  <td className="py-2 px-4 whitespace-nowrap">
                    {v.severity === 'match' && (
                      <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700">
                        <CheckCircle2 className="w-3.5 h-3.5" aria-hidden="true" />
                        <span>Matched</span>
                      </span>
                    )}
                    {v.severity === 'minor' && (
                      <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700">
                        <Info className="w-3.5 h-3.5" aria-hidden="true" />
                        <span>Rounding</span>
                      </span>
                    )}
                    {v.severity === 'critical' && (
                      <span className="inline-flex items-center gap-1.5 text-xs font-medium text-rose-700">
                        <AlertTriangle className="w-3.5 h-3.5" aria-hidden="true" />
                        <span>Mismatch</span>
                      </span>
                    )}
                  </td>
                  <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {formatInr(v.taxableDiff)}
                  </td>
                  <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {formatInr(v.igstDiff)}
                  </td>
                  <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {formatInr(v.cgstDiff)}
                  </td>
                  <td className="py-2 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {formatInr(v.sgstDiff)}
                  </td>
                  <td
                    className={`py-2 px-4 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                      v.severity === 'critical'
                        ? 'text-rose-700'
                        : v.severity === 'minor'
                          ? 'text-amber-700'
                          : 'text-emerald-700'
                    }`}
                  >
                    {formatInr(v.totalTaxDiff)}
                  </td>
                  <td className="py-2 px-4 text-xs text-slate-600 whitespace-nowrap">{v.note}</td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              {(() => {
                const net = filtered.reduce(
                  (acc, v) => {
                    acc.taxable += v.taxableDiff;
                    acc.igst += v.igstDiff;
                    acc.cgst += v.cgstDiff;
                    acc.sgst += v.sgstDiff;
                    acc.totalTax += v.totalTaxDiff;
                    return acc;
                  },
                  { taxable: 0, igst: 0, cgst: 0, sgst: 0, totalTax: 0 },
                );
                return (
                  <tr className="border-t-2 border-slate-300 bg-slate-100/90 text-[13px] font-bold text-slate-900 h-10">
                    <td className="py-2 px-4 whitespace-nowrap">GRAND TOTAL</td>
                    <td className="py-2 px-4 whitespace-nowrap">{filtered.length} check(s)</td>
                    <td className="py-2 px-4 whitespace-nowrap text-xs text-slate-600">Net Sum</td>
                    <td className="py-2 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(net.taxable)}
                    </td>
                    <td className="py-2 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(net.igst)}
                    </td>
                    <td className="py-2 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(net.cgst)}
                    </td>
                    <td className="py-2 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(net.sgst)}
                    </td>
                    <td className="py-2 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                      {formatInr(net.totalTax)}
                    </td>
                    <td className="py-2 px-4 text-xs text-slate-600 whitespace-nowrap">
                      Sum of displayed differences
                    </td>
                  </tr>
                );
              })()}
            </tfoot>
          </table>
        </div>
      )}
    </div>
  );
};
