import type { TaxBreakdown } from '../types/gst';

export function formatInr(value: number | null | undefined): string {
  if (value === null || value === undefined) return '—';
  return new Intl.NumberFormat('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(value);
}

export function sumTax(b: TaxBreakdown | null | undefined): number {
  if (!b) return 0;
  return Math.round((b.igst + b.cgst + b.sgst) * 100) / 100;
}

export function sumTotal(b: TaxBreakdown | null | undefined): number {
  if (!b) return 0;
  return Math.round((b.taxableValue + b.igst + b.cgst + b.sgst) * 100) / 100;
}

export function downloadBase64Excel(base64: string, fileName: string): void {
  const binaryString = window.atob(base64);
  const len = binaryString.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binaryString.charCodeAt(i);
  }
  const blob = new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
}
