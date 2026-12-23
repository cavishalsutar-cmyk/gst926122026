import { Check, Pencil } from 'lucide-react';
import React, { useState } from 'react';
import type { MonthlyGstRecord, TaxBreakdown } from '../types/gst';
import { formatInr, sumTotal } from '../utils/formatters';

type EditableField = {
  [K in keyof MonthlyGstRecord]-?: NonNullable<MonthlyGstRecord[K]> extends TaxBreakdown ? K : never;
}[keyof MonthlyGstRecord];

interface SummaryTablesProps {
  months: MonthlyGstRecord[];
  onUpdateRecord: (
    monthKey: string,
    field: EditableField,
    next: TaxBreakdown,
  ) => void;
  onExportEdited: () => void;
  isExporting: boolean;
}

type SectionTab = 'sales' | 'inward' | 'purchase_rcm';

interface BlockDefinition {
  key: EditableField;
  title: string;
  sourceRule: string;
  excelCoords: string;
  firstColLabel: string;
  lockTurnoverZero?: boolean;
  readOnlyComputed?: boolean;
}

const SALES_BLOCKS: BlockDefinition[] = [
  {
    key: 'salesGstr3b',
    title: 'Sales As per GSTR-3B',
    sourceRule: 'Table 3.1(a) Outward taxable supplies',
    excelCoords: 'Rows 7–18 · Cols C–F (Total G)',
    firstColLabel: 'Taxable Value',
  },
  {
    key: 'salesGstr1',
    title: 'Sales As per GSTR-1',
    sourceRule: 'Total Liability (Outward supplies other than Reverse charge)',
    excelCoords: 'Rows 7–18 · Cols J–M (Total N)',
    firstColLabel: 'Value',
  },
  {
    key: 'salesTally',
    title: 'Sales As per Tally (Net)',
    sourceRule: 'Sales Register minus Tally Credit Notes (excl. Grand Total)',
    excelCoords: 'Rows 7–18 · Cols Q–T (Total U)',
    firstColLabel: 'Sales',
  },
  {
    key: 'salesCreditNoteTally',
    title: 'Tally Credit Note Register (Less)',
    sourceRule: 'Outward Sales Returns deducted to arrive at Net Tally Sales',
    excelCoords: 'Netted in Rows 7–18 Cols Q–T',
    firstColLabel: 'Taxable Value',
  },
];

const INWARD_BLOCKS: BlockDefinition[] = [
  {
    key: 'inwardGstr2b',
    title: 'GSTR-2B Inward Supply',
    sourceRule: 'B2B sheet sum (skipping header rows 1–6)',
    excelCoords: 'Rows 25–36 · Cols C–F (Total G)',
    firstColLabel: 'Taxable Value',
  },
  {
    key: 'creditNote2b',
    title: 'Credit Note As per 2B Portal',
    sourceRule: 'B2B-CDNR sheet sum (0.00 if empty)',
    excelCoords: 'Rows 25–36 · Cols J–M (Total N)',
    firstColLabel: 'Taxable Value',
  },
  {
    key: 'inwardGstr3bItc',
    title: 'GSTR-3B Inward Supply ITC (Gross 4A5)',
    sourceRule: 'Turnover 0.00 · Table 4(A)(5) All other ITC',
    excelCoords: 'Rows 42–53 · Cols C–F (Total G)',
    firstColLabel: 'Turnover',
    lockTurnoverZero: true,
  },
  {
    key: 'itcReversed4b1',
    title: 'Less: GSTR-3B ITC Reversed 4(B)(1) [Rules 38, 42, 43 & Sec 17(5)]',
    sourceRule: 'Table 4(B)(1) permanent reversals (CGST Rules 38, 42, 43 & Sec 17(5))',
    excelCoords: 'Sheet: ITC Reversal & Net 3B ITC',
    firstColLabel: 'Turnover',
    lockTurnoverZero: true,
  },
  {
    key: 'itcReversed4b2',
    title: 'Less: GSTR-3B ITC Reversed 4(B)(2) [Others]',
    sourceRule: 'Table 4(B)(2) other reversals (e.g., Rule 37 / Rule 37A)',
    excelCoords: 'Sheet: ITC Reversal & Net 3B ITC',
    firstColLabel: 'Turnover',
    lockTurnoverZero: true,
  },
  {
    key: 'netItc3b',
    title: 'Net-Off GSTR-3B ITC Available [4(A)(5) minus 4(B)]',
    sourceRule: 'Auto-computed Net GSTR-3B ITC after Rules 38/42/43 & Sec 17(5) reversals',
    excelCoords: 'Sheet: ITC Reversal & Net 3B ITC · Cols G, L–N',
    firstColLabel: 'Turnover',
    lockTurnoverZero: true,
    readOnlyComputed: true,
  },
  {
    key: 'creditNote3bItc',
    title: 'Credit Note As per 3B Portal ITC',
    sourceRule: '0.00 unless credit notes separately disclosed',
    excelCoords: 'Rows 42–53 · Cols J–M (Total N)',
    firstColLabel: 'Taxable Value',
  },
];

const PURCHASE_RCM_BLOCKS: BlockDefinition[] = [
  {
    key: 'purchaseTally',
    title: 'Purchase As per Tally',
    sourceRule: 'Purchase Register monthly sum (excl. Grand Total)',
    excelCoords: 'Rows 60–71 · Cols C–F (Total G)',
    firstColLabel: 'Purchase',
  },
  {
    key: 'creditNoteTally',
    title: 'Credit / Debit Note As per Tally (Less)',
    sourceRule: 'Tally Debit Note / Purchase Return register (deducted from Purchase ITC)',
    excelCoords: 'Rows 60–71 · Cols J–M (Total N)',
    firstColLabel: 'Taxable Value',
  },
  {
    key: 'rcmDeclared3b',
    title: 'RCM Declared in GSTR-3B',
    sourceRule: 'Table 3.1(d) Inward supplies liable to reverse charge',
    excelCoords: 'Rows 77–88 · Cols C–F (Total G)',
    firstColLabel: 'Taxable Value',
  },
  {
    key: 'rcmClaimed3b',
    title: 'RCM Claimed in GSTR-3B',
    sourceRule: 'Table 4(A)(3) Inward supplies liable to reverse charge',
    excelCoords: 'Rows 77–88 · Cols J–M (Total N)',
    firstColLabel: 'Taxable Value',
  },
];

export const SummaryTables: React.FC<SummaryTablesProps> = ({
  months,
  onUpdateRecord,
  onExportEdited,
  isExporting,
}) => {
  const [activeTab, setActiveTab] = useState<SectionTab>('sales');
  const [isEditing, setIsEditing] = useState(false);

  const blocks =
    activeTab === 'sales'
      ? SALES_BLOCKS
      : activeTab === 'inward'
        ? INWARD_BLOCKS
        : PURCHASE_RCM_BLOCKS;

  const handleCellEdit = (
    monthKey: string,
    field: EditableField,
    current: TaxBreakdown | null,
    prop: keyof TaxBreakdown,
    rawVal: string,
  ) => {
    const num = Number.parseFloat(rawVal);
    const base: TaxBreakdown = current ?? { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 };
    onUpdateRecord(monthKey, field, {
      ...base,
      [prop]: Number.isFinite(num) ? num : 0,
    });
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-3">
        <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
          <button
            type="button"
            onClick={() => setActiveTab('sales')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              activeTab === 'sales'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Outward Sales (Rows 7–18)
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('inward')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              activeTab === 'inward'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            2B & 3B ITC (Rows 25–53)
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('purchase_rcm')}
            className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              activeTab === 'purchase_rcm'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Tally Purchase & RCM (Rows 60–88)
          </button>
        </div>

        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={() => setIsEditing((v) => !v)}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              isEditing
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
            }`}
          >
            {isEditing ? (
              <>
                <Check className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Done Editing</span>
              </>
            ) : (
              <>
                <Pencil className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Adjust Values</span>
              </>
            )}
          </button>
          <button
            type="button"
            onClick={onExportEdited}
            disabled={isExporting}
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-medium text-white bg-teal-700 hover:bg-teal-800 disabled:opacity-60 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <span>{isExporting ? 'Generating Excel...' : 'Rebuild & Download .xlsx'}</span>
          </button>
        </div>
      </div>

      <div className="space-y-6">
        {blocks.map((block) => (
          <div key={block.key} className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-baseline justify-between gap-2 bg-slate-50/70">
              <div>
                <h4 className="text-sm font-semibold text-slate-900">{block.title}</h4>
                <p className="text-xs text-slate-500 mt-0.5">{block.sourceRule}</p>
              </div>
              <span className="font-mono text-xs text-slate-600">{block.excelCoords}</span>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-white">
                    <th className="py-2.5 px-4 whitespace-nowrap">Month</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap">{block.firstColLabel}</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap">IGST</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap">CGST</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap">SGST</th>
                    <th className="py-2.5 px-4 text-right whitespace-nowrap bg-slate-50/60">
                      Formula Total
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-[13px]">
                  {months.map((m) => {
                    const val = m[block.key] ?? null;
                    const total = val ? sumTotal(val) : null;
                    return (
                      <tr key={`${block.key}-${m.monthKey}`} className="hover:bg-slate-50/70 h-10">
                        <td className="py-2 px-4 font-medium text-slate-900 whitespace-nowrap">
                          {m.monthLabel}
                        </td>
                        {(['taxableValue', 'igst', 'cgst', 'sgst'] as const).map((prop) => {
                          const cellNum = val ? val[prop] : null;
                          const locked = block.readOnlyComputed || (prop === 'taxableValue' && block.lockTurnoverZero);
                          return (
                            <td
                              key={prop}
                              className="py-1.5 px-4 text-right font-mono tabular-nums text-slate-800 whitespace-nowrap"
                            >
                              {isEditing && !locked ? (
                                <input
                                  type="number"
                                  step="0.01"
                                  value={cellNum ?? 0}
                                    onChange={(e) =>
                                      handleCellEdit(m.monthKey, block.key, val ?? null, prop, e.target.value)
                                    }
                                  className="w-28 text-right px-2 py-1 text-xs font-mono bg-white border border-slate-300 rounded focus:outline-none focus:border-teal-600"
                                />
                              ) : (
                                formatInr(cellNum)
                              )}
                            </td>
                          );
                        })}
                        <td className="py-2 px-4 text-right font-mono tabular-nums font-semibold text-slate-900 bg-slate-50/60 whitespace-nowrap">
                          {formatInr(total)}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
                <tfoot>
                  {(() => {
                    const totals = months.reduce(
                      (acc, m) => {
                        const v = m[block.key];
                        if (v) {
                          acc.taxableValue += v.taxableValue;
                          acc.igst += v.igst;
                          acc.cgst += v.cgst;
                          acc.sgst += v.sgst;
                        }
                        return acc;
                      },
                      { taxableValue: 0, igst: 0, cgst: 0, sgst: 0 },
                    );
                    const grandTotal = sumTotal(totals);
                    return (
                      <tr className="border-t-2 border-slate-300 bg-slate-100/90 text-[13px] font-bold text-slate-900 h-10">
                        <td className="py-2 px-4 whitespace-nowrap">GRAND TOTAL</td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                          {formatInr(totals.taxableValue)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                          {formatInr(totals.igst)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                          {formatInr(totals.cgst)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                          {formatInr(totals.sgst)}
                        </td>
                        <td className="py-2 px-4 text-right font-mono tabular-nums bg-slate-200/70 whitespace-nowrap">
                          {formatInr(grandTotal)}
                        </td>
                      </tr>
                    );
                  })()}
                </tfoot>
              </table>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
};
