import React, { useMemo } from 'react';
import type { MonthlyGstRecord } from '../types/gst';
import { formatInr, sumTax } from '../utils/formatters';

interface ItcReversalReportProps {
  months: MonthlyGstRecord[];
  reversalSheetName?: string;
}

export const ItcReversalReport: React.FC<ItcReversalReportProps> = ({
  months,
  reversalSheetName,
}) => {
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

  return (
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
            Sheet: {reversalSheetName || 'ITC Reversal & Net 3B ITC'} + Sheet 1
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
  );
};
