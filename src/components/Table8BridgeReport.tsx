import React from 'react';
import type { Table8HeadAmounts, Table8ReconciliationReport } from '../types/gst';
import { formatInr } from '../utils/formatters';

interface Table8BridgeReportProps {
  report: Table8ReconciliationReport;
  sheetName?: string;
}

const HeadCells: React.FC<{ amounts: Table8HeadAmounts; emphasize?: boolean }> = ({
  amounts,
  emphasize,
}) => (
  <>
    <td className={`py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap ${emphasize ? 'font-semibold' : ''}`}>
      {formatInr(amounts.igst)}
    </td>
    <td className={`py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap ${emphasize ? 'font-semibold' : ''}`}>
      {formatInr(amounts.cgst)}
    </td>
    <td className={`py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap ${emphasize ? 'font-semibold' : ''}`}>
      {formatInr(amounts.sgst)}
    </td>
    <td className={`py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap ${emphasize ? 'font-semibold' : ''}`}>
      {formatInr(amounts.cess)}
    </td>
    <td className="py-2 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap">
      {formatInr(amounts.total)}
    </td>
  </>
);

export const Table8BridgeReport: React.FC<Table8BridgeReportProps> = ({
  report,
  sheetName,
}) => {
  const { compositeMatchStats } = report;

  return (
    <div className="space-y-5">
      {/* Header Card */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              1. Core GSTR-9 Table 8 Reconciliation Formula (8A to 8K)
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              {report.gstin ? `GSTIN ${report.gstin} · ` : ''}FY {report.financialYear} · Auto-computes 8D = 8A - (8B + 8C), Import IGST 8G–8J & Total Lapsed 8K = 8E + 8F + 8J
            </p>
          </div>
          <div className="flex items-center gap-2">
            <span
              className={`px-2 py-0.5 rounded text-[11px] font-semibold ${
                report.isReconciledZero
                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                  : 'bg-rose-50 text-rose-700 border border-rose-200'
              }`}
            >
              {report.isReconciledZero ? 'Bridge Unreconciled = ₹0.00' : 'Unreconciled Variance Detected'}
            </span>
            <span className="font-mono text-xs text-slate-600">
              Sheet: {sheetName || 'Table 8 Reco & Bridge'}
            </span>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                <th className="py-2.5 px-3 whitespace-nowrap">Table Row</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Description</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Source / Calculation</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">IGST</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">CGST</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">SGST</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Cess</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Total</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-xs">
              {report.coreFormulaRows.map((row) => {
                const rowClass =
                  row.highlight === 'total'
                    ? 'bg-rose-50/70 text-rose-950 font-semibold'
                    : row.highlight === 'alert'
                      ? 'bg-amber-50/80 text-amber-950 font-semibold'
                      : row.highlight === 'subtotal'
                        ? 'bg-slate-100/80 text-slate-900 font-semibold'
                        : 'hover:bg-slate-50/70 text-slate-800';
                return (
                  <tr key={row.tableRow} className={rowClass}>
                    <td className="py-2 px-3 font-mono font-semibold whitespace-nowrap">{row.tableRow}</td>
                    <td className="py-2 px-3 min-w-[220px]">{row.description}</td>
                    <td className="py-2 px-3 text-slate-600 min-w-[260px]">{row.sourceCalculation}</td>
                    <HeadCells amounts={row.amounts} emphasize={Boolean(row.highlight)} />
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {/* Section 2: Working Paper Bridge (Audit & Notice Defense) */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              2. Working Paper Bridge Format (Audit &amp; Notice Defense)
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Head-wise bridge reconciling Table 8D variance across Sec 17(5) / Rule 42-43, Wrong POS, Missed 8E, Prior-Year Reclaim 6H &amp; Goods in Transit.
            </p>
          </div>
          <span className="text-xs text-slate-500">
            Composite Key Matches: {compositeMatchStats.matchedInvoices} inv (₹{formatInr(compositeMatchStats.matchedTax)})
          </span>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                <th className="py-2.5 px-3 whitespace-nowrap">Reconciliation Particulars</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">IGST</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">CGST</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">SGST</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Cess</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Total</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Audit / Defense Note</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-xs">
              {report.workingPaperBridge.map((bRow) => {
                if (bRow.rowRole === 'section_header') {
                  return (
                    <tr key={bRow.key} className="bg-slate-200/60 text-slate-800 font-semibold">
                      <td colSpan={7} className="py-2 px-3">
                        {bRow.particulars}
                      </td>
                    </tr>
                  );
                }

                const cls =
                  bRow.rowRole === 'unreconciled'
                    ? report.isReconciledZero
                      ? 'bg-emerald-50 text-emerald-950 font-semibold'
                      : 'bg-rose-50 text-rose-950 font-semibold'
                    : bRow.rowRole === 'net_diff'
                      ? 'bg-slate-100 text-slate-900 font-semibold'
                      : bRow.rowRole === 'base'
                        ? 'bg-slate-50 text-slate-900 font-semibold'
                        : 'hover:bg-slate-50/70 text-slate-800';

                return (
                  <tr key={bRow.key} className={cls}>
                    <td className="py-2 px-3 min-w-[300px]">{bRow.particulars}</td>
                    <HeadCells
                      amounts={bRow.amounts}
                      emphasize={bRow.rowRole === 'base' || bRow.rowRole === 'net_diff' || bRow.rowRole === 'unreconciled'}
                    />
                    <td className="py-2 px-3 text-slate-600 min-w-[230px]">{bRow.note || '—'}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {/* Section 3: Step-by-Step Reconciliation Workflow */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              3. Step-by-Step Reconciliation Workflow (8A vs GSTR-2B vs Books &amp; 3B)
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Tracks Prior-FY &amp; Next-FY Spillovers, IMS Pending/Rejected exclusions, RCM/Import/ISD exclusions, Composite-Key matching, 6A1/6H &amp; CDNR netting.
            </p>
          </div>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                <th className="py-2.5 px-3 whitespace-nowrap">Workflow Step</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Particulars</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Status</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">IGST</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">CGST</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">SGST</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Total Tax</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Audit Guidance / Action</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-xs">
              {report.workflowChecks.map((chk) => (
                <tr key={chk.category} className="hover:bg-slate-50/70">
                  <td className="py-2 px-3 font-medium text-slate-900 whitespace-nowrap">{chk.category}</td>
                  <td className="py-2 px-3 text-slate-700 min-w-[230px]">{chk.particulars}</td>
                  <td className="py-2 px-3 whitespace-nowrap">
                    <span
                      className={`px-2 py-0.5 rounded text-[11px] font-medium ${
                        chk.status === 'ok'
                          ? 'bg-emerald-50 text-emerald-700'
                          : chk.status === 'attention'
                            ? 'bg-amber-50 text-amber-800'
                            : 'bg-slate-100 text-slate-600'
                      }`}
                    >
                      {chk.status.toUpperCase()}
                    </span>
                  </td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(chk.igst)}</td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(chk.cgst)}</td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(chk.sgst)}</td>
                  <td className="py-2 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap">{formatInr(chk.total)}</td>
                  <td className="py-2 px-3 text-slate-600 min-w-[260px]">{chk.auditGuidance}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Section 4: CA 8A-to-3B Net ITC Reconciliation Summary (Screenshot Schedule Format) */}
      {report.caSummaryRows && report.caSummaryRows.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                4. 8A Register to GSTR-3B Net ITC Reconciliation Summary (CA Schedule)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Step-down schedule from Gross 8A B2B Purchases → Less RCM / Amended / CDNR → Net Table 8A → Less Next-FY 8C → 3B 4(A)(5) &amp; Net after 4(B) Reversals.
              </p>
            </div>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                  <th className="py-2.5 px-3 whitespace-nowrap">Particulars</th>
                  <th className="py-2.5 px-3 text-right whitespace-nowrap">Taxable Value</th>
                  <th className="py-2.5 px-3 text-right whitespace-nowrap">IGST</th>
                  <th className="py-2.5 px-3 text-right whitespace-nowrap">CGST</th>
                  <th className="py-2.5 px-3 text-right whitespace-nowrap">SGST</th>
                  <th className="py-2.5 px-3 text-right whitespace-nowrap">Cess</th>
                  <th className="py-2.5 px-3 text-right whitespace-nowrap">Total Tax</th>
                  <th className="py-2.5 px-3 whitespace-nowrap">Remarks</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs">
                {report.caSummaryRows.map((ca) => {
                  const rowCls =
                    ca.rowRole === 'net8a'
                      ? 'bg-sky-100/80 text-sky-950 font-semibold'
                      : ca.rowRole === 'net2b'
                        ? 'bg-slate-100 text-slate-900 font-semibold'
                        : ca.rowRole === 'net3b'
                          ? 'bg-emerald-50 text-emerald-950 font-semibold'
                          : ca.rowRole === 'subtotal' || ca.rowRole === 'gross'
                            ? 'bg-slate-50/80 text-slate-900 font-medium'
                            : 'hover:bg-slate-50/70 text-slate-700';
                  return (
                    <tr key={ca.key} className={rowCls}>
                      <td className="py-2 px-3 min-w-[280px]">{ca.particulars}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(ca.taxableValue)}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(ca.igst)}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(ca.cgst)}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(ca.sgst)}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(ca.cess)}</td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap">{formatInr(ca.total)}</td>
                      <td className="py-2 px-3 text-slate-600 min-w-[230px]">{ca.note || '—'}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Section 5: Apr-Oct Next-FY Spillover Invoices (Table 8C Schedule) */}
      {report.nextFySpilloverItems && report.nextFySpilloverItems.length > 0 && (
        <div className="bg-white border border-amber-200 rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-amber-200 flex flex-wrap items-center justify-between gap-2 bg-amber-50/70">
            <div>
              <h3 className="text-sm font-semibold text-amber-950">
                5. Apr–Oct Next-FY GSTR-2B Spillover Invoices (Auto-Mapped to Table 8C)
              </h3>
              <p className="text-xs text-amber-800 mt-0.5">
                Current-FY supplier invoices filed late and reflected in Apr–Oct next-FY GSTR-2B (matches Table 8C deduction).
              </p>
            </div>
            <span className="font-mono text-xs text-amber-900 font-semibold">
              {report.nextFySpilloverItems.length} invoice(s)
            </span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-amber-200 text-xs font-medium text-amber-900 bg-white">
                  <th className="py-2 px-3 whitespace-nowrap">Supplier GSTIN</th>
                  <th className="py-2 px-3 whitespace-nowrap">Supplier Name</th>
                  <th className="py-2 px-3 whitespace-nowrap">Invoice / Note No.</th>
                  <th className="py-2 px-3 whitespace-nowrap">Invoice Date</th>
                  <th className="py-2 px-3 whitespace-nowrap">2B Period</th>
                  <th className="py-2 px-3 text-right whitespace-nowrap">Taxable</th>
                  <th className="py-2 px-3 text-right whitespace-nowrap">IGST</th>
                  <th className="py-2 px-3 text-right whitespace-nowrap">CGST</th>
                  <th className="py-2 px-3 text-right whitespace-nowrap">SGST</th>
                  <th className="py-2 px-3 text-right whitespace-nowrap">Total Tax</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-amber-100 text-xs bg-amber-50/30">
                {report.nextFySpilloverItems.map((sp, i) => (
                  <tr key={`${sp.gstin}-${sp.docNo}-${i}`}>
                    <td className="py-2 px-3 font-mono whitespace-nowrap">{sp.gstin || '—'}</td>
                    <td className="py-2 px-3 whitespace-nowrap">{sp.partyName || '—'}</td>
                    <td className="py-2 px-3 font-mono font-medium whitespace-nowrap">{sp.docNo || '—'}</td>
                    <td className="py-2 px-3 whitespace-nowrap">{sp.docDate || '—'}</td>
                    <td className="py-2 px-3 font-mono font-semibold text-amber-900 whitespace-nowrap">{sp.gstr2bPeriod}</td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(sp.taxableValue)}</td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(sp.igst)}</td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(sp.cgst)}</td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap">{formatInr(sp.sgst)}</td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums font-semibold whitespace-nowrap">{formatInr(sp.totalTax)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};
