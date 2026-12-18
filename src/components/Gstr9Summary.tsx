import { AlertTriangle, CheckCircle2, Info } from 'lucide-react';
import React from 'react';
import type { Gstr9RecoLine, Gstr9SystemSummary, Table8aRegisterSummary, TaxBreakdown } from '../types/gst';
import { formatInr, sumTax } from '../utils/formatters';

interface Gstr9SummaryProps {
  gstr9System?: Gstr9SystemSummary | null;
  table8aRegister?: Table8aRegisterSummary | null;
  gstr9RecoLines?: Gstr9RecoLine[];
  gstr9SheetName?: string;
}

export const Gstr9Summary: React.FC<Gstr9SummaryProps> = ({
  gstr9System,
  table8aRegister,
  gstr9RecoLines = [],
  gstr9SheetName,
}) => {
  const hasAny = Boolean(gstr9System || table8aRegister || gstr9RecoLines.length > 0);
  if (!hasAny) return null;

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
    <section id="gstr9" className="space-y-4">
      <div className="flex flex-wrap items-baseline justify-between gap-2">
        <div>
          <h2 className="text-lg font-bold text-slate-900">GSTR-9 Annual Return & Table 8A Reconciliation</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Annual cross-check across GSTR-9 System Summary, Table 8A Register, GSTR-1, GSTR-3B, GSTR-2B, and Tally books
            {gstr9SheetName ? ` · Exported on sheet "${gstr9SheetName}"` : ''}.
          </p>
        </div>
      </div>

      {/* Table 8A Register Summary */}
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

      {/* GSTR-9 System Generated Table Summary */}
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

      {/* GSTR-9 Cross-Source Filing Reconciliation Checks */}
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
    </section>
  );
};
