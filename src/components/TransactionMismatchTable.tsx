import { AlertTriangle, CheckCircle2, Info } from 'lucide-react';
import React, { useMemo, useState } from 'react';
import type { TransactionMismatchItem } from '../types/gst';
import { formatInr, sumTax } from '../utils/formatters';

interface TransactionMismatchTableProps {
  items?: TransactionMismatchItem[];
  transactionSheetName?: string;
}

type TxFilter = 'all' | 'mismatches' | 'only_tally' | 'only_portal' | 'matched';

export const TransactionMismatchTable: React.FC<TransactionMismatchTableProps> = ({
  items = [],
  transactionSheetName,
}) => {
  const [filter, setFilter] = useState<TxFilter>('all');

  const counts = useMemo(() => {
    const mismatches = items.filter((i) => i.status !== 'matched').length;
    const onlyTally = items.filter((i) => i.status === 'only_in_tally').length;
    const onlyPortal = items.filter(
      (i) => i.status === 'only_in_portal_2b' || i.status === 'only_in_table_8a' || i.status === 'ineligible_8a',
    ).length;
    const matched = items.filter((i) => i.status === 'matched').length;
    return { mismatches, onlyTally, onlyPortal, matched };
  }, [items]);

  const filtered = useMemo(() => {
    if (filter === 'mismatches') return items.filter((i) => i.status !== 'matched');
    if (filter === 'only_tally') return items.filter((i) => i.status === 'only_in_tally');
    if (filter === 'only_portal') {
      return items.filter(
        (i) => i.status === 'only_in_portal_2b' || i.status === 'only_in_table_8a' || i.status === 'ineligible_8a',
      );
    }
    if (filter === 'matched') return items.filter((i) => i.status === 'matched');
    return items;
  }, [items, filter]);

  const grandTotals = useMemo(() => {
    return filtered.reduce(
      (acc, i) => {
        acc.tallyTaxable += i.tally?.taxableValue ?? 0;
        acc.tallyTax += sumTax(i.tally);
        acc.p2bTaxable += i.portal2b?.taxableValue ?? 0;
        acc.p2bTax += sumTax(i.portal2b);
        acc.t8aTaxable += i.table8a?.taxableValue ?? 0;
        acc.t8aTax += sumTax(i.table8a);
        acc.taxableDiff += i.taxableDiff;
        acc.taxDiff += i.totalTaxDiff;
        return acc;
      },
      {
        tallyTaxable: 0,
        tallyTax: 0,
        p2bTaxable: 0,
        p2bTax: 0,
        t8aTaxable: 0,
        t8aTax: 0,
        taxableDiff: 0,
        taxDiff: 0,
      },
    );
  }, [filtered]);

  if (items.length === 0) return null;

  const renderStatusBadge = (status: TransactionMismatchItem['status']) => {
    switch (status) {
      case 'matched':
        return (
          <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700">
            <CheckCircle2 className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Matched</span>
          </span>
        );
      case 'value_mismatch':
        return (
          <span className="inline-flex items-center gap-1.5 text-xs font-medium text-rose-700">
            <AlertTriangle className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Value Mismatch</span>
          </span>
        );
      case 'only_in_tally':
        return (
          <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700">
            <Info className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Only in Tally</span>
          </span>
        );
      case 'only_in_portal_2b':
        return (
          <span className="inline-flex items-center gap-1.5 text-xs font-medium text-rose-700">
            <AlertTriangle className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Only in GSTR-2B</span>
          </span>
        );
      case 'only_in_table_8a':
        return (
          <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700">
            <Info className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Only in 8A</span>
          </span>
        );
      case 'ineligible_8a':
        return (
          <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700">
            <AlertTriangle className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Ineligible (8A)</span>
          </span>
        );
    }
  };

  return (
    <section id="transactions" className="space-y-4">
      <div>
        <h2 className="text-lg font-bold text-slate-900">Individual Transaction Mismatch Report</h2>
        <p className="text-xs text-slate-500 mt-0.5">
          Invoice & voucher-level comparison across Tally Purchase Register, GSTR-2B, and Table 8A Register
          {transactionSheetName ? ` · Exported on sheet "${transactionSheetName}"` : ''}.
        </p>
      </div>

      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 bg-slate-50/70">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              Invoice-Level Matching ({items.length} transactions)
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              {counts.mismatches} mismatch / unlinked · {counts.matched} matched
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
            {(
              [
                ['all', `All (${items.length})`],
                ['mismatches', `Mismatches (${counts.mismatches})`],
                ['only_tally', `Only Tally (${counts.onlyTally})`],
                ['only_portal', `Only Portal (${counts.onlyPortal})`],
                ['matched', `Matched (${counts.matched})`],
              ] as const
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
                onClick={() => setFilter(key)}
                className={`px-3 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  filter === key ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {label}
              </button>
            ))}
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                <th className="py-2.5 px-3 whitespace-nowrap">Month</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Status</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Party / Legal Name</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Tally Doc</th>
                <th className="py-2.5 px-3 whitespace-nowrap">2B / 8A Doc</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Tally Taxable</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Tally Tax</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">2B Taxable</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">2B Tax</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">8A Taxable</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">8A Tax</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Taxable Δ</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Tax Δ</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Audit Note</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-xs">
              {filtered.map((item) => (
                <tr
                  key={item.id}
                  className={
                    item.status === 'matched'
                      ? 'hover:bg-slate-50/70'
                      : item.status === 'value_mismatch' || item.status === 'only_in_portal_2b'
                        ? 'bg-rose-50/30 hover:bg-rose-50/50'
                        : 'bg-amber-50/30 hover:bg-amber-50/50'
                  }
                >
                  <td className="py-2 px-3 font-medium text-slate-900 whitespace-nowrap">{item.monthLabel}</td>
                  <td className="py-2 px-3 whitespace-nowrap">{renderStatusBadge(item.status)}</td>
                  <td className="py-2 px-3 text-slate-800 max-w-[200px] truncate" title={item.partyName}>
                    {item.partyName}
                  </td>
                  <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">{item.tallyDocNo}</td>
                  <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">
                    {item.portal2bDocNo !== '—' ? item.portal2bDocNo : item.table8aDocNo}
                  </td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {item.tally ? formatInr(item.tally.taxableValue) : '—'}
                  </td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {item.tally ? formatInr(sumTax(item.tally)) : '—'}
                  </td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {item.portal2b ? formatInr(item.portal2b.taxableValue) : '—'}
                  </td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {item.portal2b ? formatInr(sumTax(item.portal2b)) : '—'}
                  </td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {item.table8a ? formatInr(item.table8a.taxableValue) : '—'}
                  </td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                    {item.table8a ? formatInr(sumTax(item.table8a)) : '—'}
                  </td>
                  <td
                    className={`py-2 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                      Math.abs(item.taxableDiff) > 1 ? 'text-rose-700' : 'text-emerald-700'
                    }`}
                  >
                    {formatInr(item.taxableDiff)}
                  </td>
                  <td
                    className={`py-2 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                      Math.abs(item.totalTaxDiff) > 1 ? 'text-rose-700' : 'text-emerald-700'
                    }`}
                  >
                    {formatInr(item.totalTaxDiff)}
                  </td>
                  <td className="py-2 px-3 text-slate-600 whitespace-nowrap">{item.note}</td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr className="border-t-2 border-slate-300 bg-slate-100/90 text-xs font-bold text-slate-900 h-10">
                <td className="py-2 px-3 whitespace-nowrap">GRAND TOTAL</td>
                <td className="py-2 px-3 whitespace-nowrap">{filtered.length} tx</td>
                <td className="py-2 px-3" colSpan={3} />
                <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                  {formatInr(grandTotals.tallyTaxable)}
                </td>
                <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                  {formatInr(grandTotals.tallyTax)}
                </td>
                <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                  {formatInr(grandTotals.p2bTaxable)}
                </td>
                <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                  {formatInr(grandTotals.p2bTax)}
                </td>
                <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                  {formatInr(grandTotals.t8aTaxable)}
                </td>
                <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                  {formatInr(grandTotals.t8aTax)}
                </td>
                <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                  {formatInr(grandTotals.taxableDiff)}
                </td>
                <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                  {formatInr(grandTotals.taxDiff)}
                </td>
                <td className="py-2 px-3 text-slate-600 whitespace-nowrap">Tally minus Portal</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    </section>
  );
};
