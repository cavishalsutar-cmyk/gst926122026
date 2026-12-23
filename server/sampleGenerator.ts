import ExcelJS from 'exceljs';

function createMinimalPdfBuffer(lines: string[]): Buffer {
  const escaped = lines.map((line) =>
    line.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)'),
  );

  const streamLines = ['BT', '/F1 10 Tf', '50 760 Td', '14 TL'];
  escaped.forEach((line, idx) => {
    if (idx === 0) {
      streamLines.push(`(${line}) Tj`);
    } else {
      streamLines.push(`T* (${line}) Tj`);
    }
  });
  streamLines.push('ET');
  const streamContent = streamLines.join('\n');

  const objects: string[] = [
    '1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n',
    '2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n',
    '3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>\nendobj\n',
    `4 0 obj\n<< /Length ${Buffer.byteLength(streamContent, 'utf8')} >>\nstream\n${streamContent}\nendstream\nendobj\n`,
    '5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>\nendobj\n',
  ];

  let pdf = '%PDF-1.4\n';
  const offsets: number[] = [0];
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(pdf, 'utf8'));
    pdf += obj;
  }
  const xrefPos = Buffer.byteLength(pdf, 'utf8');
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objects.length; i++) {
    pdf += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;

  return Buffer.from(pdf, 'utf8');
}

export function generateSampleGstr3bPdf(): Buffer {
  return createMinimalPdfBuffer([
    'FORM GSTR-3B - MONTHLY RETURN',
    'Year: 2025-26    Period: April 2025 (042025)',
    'GSTIN: 27AABCU9603R1ZM    Legal Name: MERIDIAN PRECISION WORKS PVT LTD',
    '--------------------------------------------------------------------------',
    '3.1 Details of Outward Supplies and inward supplies liable to reverse charge',
    'Nature of Supplies                      | Taxable Value | IGST      | CGST      | SGST',
    '(a) Outward taxable supplies (other',
    '    than zero rated, nil and exempted)  | 4850000.00    | 324000.00 | 274500.00 | 274500.00',
    '(d) Inward supplies (liable to RCM)     | 125000.00     | 0.00      | 11250.00  | 11250.00',
    '--------------------------------------------------------------------------',
    '4. Eligible ITC',
    'Details                                 | IGST          | CGST      | SGST',
    '(A) ITC Available (whether in full or part)',
    '  (3) Inward supplies liable to RCM     | 0.00          | 11250.00  | 11250.00',
    '  (5) All other ITC                     | 198400.00     | 184500.00 | 184500.00',
    'B. ITC Reversed',
    '  (1) As per rules 38,42 & 43 of CGST Rules and section 17(5) | 1200.00 | 950.00 | 950.00',
    '  (2) Others                            | 0.00          | 0.00      | 0.00',
    'C. Net ITC available (A-B)              | 197200.00     | 194800.00 | 194800.00',
  ]);
}

export function generateSampleGstr1Pdf(): Buffer {
  return createMinimalPdfBuffer([
    'FORM GSTR-1 - DETAILS OF OUTWARD SUPPLIES',
    'Year: 2025-26    Period: April 2025 (042025)',
    'GSTIN: 27AABCU9603R1ZM    Legal Name: MERIDIAN PRECISION WORKS PVT LTD',
    '--------------------------------------------------------------------------',
    'Summary of Outward Supplies',
    'Description                               | Value         | IGST      | CGST      | SGST',
    '4A, 4B, 6B, 6C - B2B Invoices             | 4120000.00    | 298000.00 | 232200.00 | 232200.00',
    '7 - B2CS (Others)                         | 780000.00     | 26000.00  | 46800.00  | 46800.00',
    '--------------------------------------------------------------------------',
    'Total Liability (Outward supplies other',
    'than Reverse charge)                      | 4900000.00    | 324000.00 | 279000.00 | 279000.00',
  ]);
}

export async function generateSampleGstr2bExcel(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const readme = wb.addWorksheet('Read me');
  readme.addRow(['GSTR-2B Auto-Drafted ITC Statement']);
  readme.addRow(['Financial Year', '2025-26']);
  readme.addRow(['Return Period', 'April 2025']);

  const b2b = wb.addWorksheet('B2B');
  b2b.addRow(['GSTR-2B - B2B Invoices']);
  b2b.addRow(['Return Period', '042025']);
  b2b.addRow([]);
  b2b.addRow([]);
  b2b.addRow([
    'GSTIN of Supplier',
    'Trade/Legal Name',
    'Invoice Number',
    'Invoice Date',
    'Invoice Value (₹)',
    'Taxable Value (₹)',
    'Integrated Tax(₹)',
    'Central Tax(₹)',
    'State/UT Tax(₹)',
  ]);
  b2b.addRow(['', '', '', '', '', '', '', '', '']);
  // Data starts row 7
  b2b.addRow(['27AAACR5055K1Z7', 'Apex Steels Pvt Ltd', 'INV/25-26/014', '05-04-2025', 1416000, 1200000, 0, 108000, 108000]);
  b2b.addRow(['24AABCB1234D1Z1', 'Gujarat Polymers Ltd', 'GP/25/882', '12-04-2025', 1300360, 1102000, 198360, 0, 0]);
  b2b.addRow(['27AADCM9911E1Z4', 'Western Logistics LLP', 'WL-0419', '19-04-2025', 1003000, 850000, 0, 76500, 76500]);

  const cdnr = wb.addWorksheet('B2B-CDNR');
  cdnr.addRow(['GSTR-2B - B2B Credit/Debit Notes']);
  cdnr.addRow(['Return Period', '042025']);
  cdnr.addRow([]);
  cdnr.addRow([]);
  cdnr.addRow([
    'GSTIN of Supplier',
    'Trade/Legal Name',
    'Note Number',
    'Note Date',
    'Note Value (₹)',
    'Taxable Value (₹)',
    'Integrated Tax(₹)',
    'Central Tax(₹)',
    'State/UT Tax(₹)',
  ]);
  cdnr.addRow(['', '', '', '', '', '', '', '', '']);
  cdnr.addRow(['27AAACR5055K1Z7', 'Apex Steels Pvt Ltd', 'CN/25-26/002', '24-04-2025', 29500, 25000, 0, 2250, 2250]);

  const arr = await wb.xlsx.writeBuffer();
  return Buffer.from(arr);
}

export async function generateSampleTallySalesExcel(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('Sales Register');
  sheet.addRow(['MERIDIAN PRECISION WORKS PVT LTD']);
  sheet.addRow(['Sales Register : 1-Apr-2025 to 31-May-2025']);
  sheet.addRow([]);
  sheet.addRow(['Date', 'Particulars', 'Voucher Type', 'Voucher No.', 'Sales', 'IGST', 'CGST', 'SGST', 'Gross Total']);
  sheet.addRow(['03-04-2025', 'Bharat Heavy Fab Ltd', 'Sales', 'SL/25-26/001', 1800000, 324000, 0, 0, 2124000]);
  sheet.addRow(['14-04-2025', 'Pune Automotive Systems', 'Sales', 'SL/25-26/002', 2320000, 0, 208800, 208800, 2737600]);
  sheet.addRow(['26-04-2025', 'Retail Counter B2C', 'Sales', 'SL/25-26/003', 780000, 0, 70200, 70200, 920400]);
  sheet.addRow(['Grand Total', '', '', '', 4900000, 324000, 279000, 279000, 5782000]);

  const arr = await wb.xlsx.writeBuffer();
  return Buffer.from(arr);
}

export async function generateSampleTallyPurchaseExcel(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('Purchase Register');
  sheet.addRow(['MERIDIAN PRECISION WORKS PVT LTD']);
  sheet.addRow(['Purchase Register : 1-Apr-2025 to 31-May-2025']);
  sheet.addRow([]);
  sheet.addRow(['Date', 'Particulars', 'Voucher Type', 'Voucher No.', 'Purchase', 'IGST', 'CGST', 'SGST', 'Gross Total']);
  sheet.addRow(['05-04-2025', 'Apex Steels Pvt Ltd', 'Purchase', 'PUR/014', 1200000, 0, 108000, 108000, 1416000]);
  sheet.addRow(['12-04-2025', 'Gujarat Polymers Ltd', 'Purchase', 'PUR/019', 1102000, 198360, 0, 0, 1300360]);
  sheet.addRow(['19-04-2025', 'Western Logistics LLP', 'Purchase', 'PUR/027', 850000, 0, 76500, 76500, 1003000]);
  sheet.addRow(['28-04-2025', 'Unregistered Freight Carrier', 'Purchase', 'PUR/033', 125000, 0, 0, 0, 125000]);
  sheet.addRow(['Grand Total', '', '', '', 3277000, 198360, 184500, 184500, 3844360]);

  const arr = await wb.xlsx.writeBuffer();
  return Buffer.from(arr);
}

export async function generateSampleTable8aExcel(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const readme = wb.addWorksheet('Read me');
  readme.addRow(['GSTR-9 Table 8A Document Details']);
  readme.addRow(['Financial Year', '2025-26']);

  const b2b = wb.addWorksheet('B2B');
  b2b.addRow(['GSTR-9 Table 8A - B2B Inward Supplies']);
  b2b.addRow(['Financial Year', '2025-26']);
  b2b.addRow([]);
  b2b.addRow([]);
  b2b.addRow([
    'GSTIN of Supplier',
    'Trade/Legal Name',
    'Invoice Number',
    'Invoice Date',
    'Invoice Value (₹)',
    'Taxable Value (₹)',
    'Integrated Tax(₹)',
    'Central Tax(₹)',
    'State/UT Tax(₹)',
    'ITC Availability',
  ]);
  b2b.addRow(['', '', '', '', '', '', '', '', '', '']);
  b2b.addRow(['27AAACR5055K1Z7', 'Apex Steels Pvt Ltd', 'INV/25-26/014', '05-04-2025', 1416000, 1200000, 0, 108000, 108000, 'Eligible']);
  b2b.addRow(['24AABCB1234D1Z1', 'Gujarat Polymers Ltd', 'GP/25/882', '12-04-2025', 1300360, 1102000, 198360, 0, 0, 'Eligible']);
  b2b.addRow(['27AADCM9911E1Z4', 'Western Logistics LLP', 'WL-0419', '19-04-2025', 1003000, 850000, 0, 76500, 76500, 'Eligible']);
  b2b.addRow(['27AAACC1122K1Z9', 'Blocked Vehicle Dealer', 'VEH-09', '22-04-2025', 590000, 500000, 0, 45000, 45000, 'Ineligible']);

  const cdnr = wb.addWorksheet('CDNR');
  cdnr.addRow(['GSTR-9 Table 8A - Credit/Debit Notes']);
  cdnr.addRow(['Financial Year', '2025-26']);
  cdnr.addRow([]);
  cdnr.addRow([]);
  cdnr.addRow([
    'GSTIN of Supplier',
    'Trade/Legal Name',
    'Note Number',
    'Note Date',
    'Note Type',
    'Taxable Value (₹)',
    'Integrated Tax(₹)',
    'Central Tax(₹)',
    'State/UT Tax(₹)',
    'ITC Availability',
  ]);
  cdnr.addRow(['', '', '', '', '', '', '', '', '', '']);
  cdnr.addRow(['27AAACR5055K1Z7', 'Apex Steels Pvt Ltd', 'CN/25-26/002', '24-04-2025', 'Credit Note', 25000, 0, 2250, 2250, 'Eligible']);

  const arr = await wb.xlsx.writeBuffer();
  return Buffer.from(arr);
}

export function generateSampleGstr9SystemPdf(): Buffer {
  return createMinimalPdfBuffer([
    'FORM GSTR-9 - SYSTEM COMPUTED ANNUAL RETURN',
    'Financial Year: 2025-26',
    'GSTIN: 27AABCU9603R1ZM    Legal Name: MERIDIAN PRECISION WORKS PVT LTD',
    '--------------------------------------------------------------------------',
    'Pt. II Details of Outward and inward supplies declared during the FY',
    'Description                              | Taxable Value | IGST      | CGST      | SGST',
    '4N. Supplies and advances on which tax',
    '    is to be paid (A to G - H + I - J)   | 4900000.00    | 324000.00 | 279000.00 | 279000.00',
    '5M. Sub-total (5A to 5F) Exempt/Nil      | 0.00          | 0.00      | 0.00      | 0.00',
    '--------------------------------------------------------------------------',
    'Pt. III Details of ITC for the financial year',
    '6A. Total amount of input tax credit',
    '    availed through FORM GSTR-3B         | 198400.00     | 195750.00 | 195750.00',
    '6O. Total ITC availed (B to H)           | 198400.00     | 195750.00 | 195750.00',
    '8A. ITC as per GSTR-2A / GSTR-2B         | 198360.00     | 182250.00 | 182250.00',
    '--------------------------------------------------------------------------',
    'Pt. IV Details of tax paid as declared in returns filed during FY',
    '9. Tax Payable                           | 324000.00     | 285750.00 | 285750.00',
    '9. Paid through ITC                      | 198400.00     | 195750.00 | 195750.00',
    '9. Paid through Cash                     | 125600.00     | 90000.00  | 90000.00',
  ]);
}
