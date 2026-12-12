import { existsSync, mkdirSync, readdirSync, unlinkSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import * as XLSX from '../server/node_modules/xlsx/xlsx.mjs';

const SAMPLES_DIR = resolve(process.cwd(), 'samples');
mkdirSync(SAMPLES_DIR, { recursive: true });
for (const entry of readdirSync(SAMPLES_DIR)) {
  if (entry.startsWith('~$')) continue;
  try {
    unlinkSync(resolve(SAMPLES_DIR, entry));
  } catch {
    // Ignore locked files currently open in Excel
  }
}

const GSTIN = '27AAAAA0000A1Z5';
const MONTHS = [
  { name: 'Apr-2025', short: 'Apr', fp: '042025', dt: '15-04-2025' },
  { name: 'May-2025', short: 'May', fp: '052025', dt: '15-05-2025' },
  { name: 'Jun-2025', short: 'Jun', fp: '062025', dt: '15-06-2025' },
  { name: 'Jul-2025', short: 'Jul', fp: '072025', dt: '15-07-2025' },
  { name: 'Aug-2025', short: 'Aug', fp: '082025', dt: '15-08-2025' },
  { name: 'Sep-2025', short: 'Sep', fp: '092025', dt: '15-09-2025' },
  { name: 'Oct-2025', short: 'Oct', fp: '102025', dt: '15-10-2025' },
  { name: 'Nov-2025', short: 'Nov', fp: '112025', dt: '15-11-2025' },
  { name: 'Dec-2025', short: 'Dec', fp: '122025', dt: '15-12-2025' },
  { name: 'Jan-2026', short: 'Jan', fp: '012026', dt: '15-01-2026' },
  { name: 'Feb-2026', short: 'Feb', fp: '022026', dt: '15-02-2026' },
  { name: 'Mar-2026', short: 'Mar', fp: '032026', dt: '15-03-2026' },
];

// Realistic 12-month dataset (9% CGST + 9% SGST = 18% GST)
const data = [
  { gross1: 200000, dn1: 5000, cn1: 15000, booksSales: 190000, itc3b: 18000, itc2b: 18000, itc17_5: 0, itcBooks: 18000, rcm: 0 },
  { gross1: 210000, dn1: 18000, cn1: 6000, booksSales: 222000, itc3b: 19000, itc2b: 19000, itc17_5: 0, itcBooks: 19000, rcm: 0 },
  { gross1: 180000, dn1: 0, cn1: 0, booksSales: 179999.2, itc3b: 16000, itc2b: 16000, itc17_5: 0, itcBooks: 16000, rcm: 0 },
  { gross1: 250000, dn1: 0, cn1: 0, booksSales: 245000, itc3b: 22000, itc2b: 22000, itc17_5: 0, itcBooks: 22000, rcm: 1800 },
  { gross1: 230000, dn1: 2000, cn1: 10000, booksSales: 222000, itc3b: 20000, itc2b: 20000, itc17_5: 0, itcBooks: 20000, rcm: 0 },
  { gross1: 240000, dn1: 0, cn1: 0, booksSales: 240000, itc3b: 21000, itc2b: 21000, itc17_5: 0, itcBooks: 21000, rcm: 0 },
  { gross1: 260000, dn1: 0, cn1: 0, booksSales: 260000, itc3b: 24200, itc2b: 23000, itc17_5: 2500, itcBooks: 23000, rcm: 0 },
  { gross1: 270000, dn1: 8000, cn1: 3000, booksSales: 275000, itc3b: 25000, itc2b: 25000, itc17_5: 0, itcBooks: 25000, rcm: 0 },
  { gross1: 280000, dn1: 0, cn1: 0, booksSales: 280000, itc3b: 26000, itc2b: 26000, itc17_5: 0, itcBooks: 26000, rcm: 0 },
  { gross1: 290000, dn1: 0, cn1: 0, booksSales: 290000, itc3b: 27000, itc2b: 27000, itc17_5: 0, itcBooks: 27000, rcm: 0 },
  { gross1: 300000, dn1: 0, cn1: 0, booksSales: 300000, itc3b: 28000, itc2b: 28000, itc17_5: 0, itcBooks: 28000, rcm: 0 },
  { gross1: 310000, dn1: 0, cn1: 0, booksSales: 310000, itc3b: 29000, itc2b: 29000, itc17_5: 0, itcBooks: 29000, rcm: 0 },
];

function writeXlsx(fileName, sheets) {
  const wb = XLSX.utils.book_new();
  for (const { name, rows, merges } of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    if (merges) ws['!merges'] = merges;
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  try {
    writeFileSync(resolve(SAMPLES_DIR, fileName), buf);
  } catch (err) {
    if (err.code === 'EBUSY' && existsSync(resolve(SAMPLES_DIR, fileName))) {
      console.warn(`Skipped locked file (already exists): ${fileName}`);
    } else {
      throw err;
    }
  }
}

// 1-36: 12 monthly GSTR-1 .xlsx, 12 monthly GSTR-3B .xlsx, 12 monthly GSTR-2B .xlsx
MONTHS.forEach((m, i) => {
  const d = data[i];
  const halfGross = d.gross1 / 2;
  const cgstGross = Math.round(d.gross1 * 0.09);
  const sgstGross = Math.round(d.gross1 * 0.09);

  // 1. Monthly GSTR-1 Excel (b2b, b2cs, cdnr, cdnur)
  const b2bRows = [
    [`Goods and Services Tax - GSTR-1 | GSTIN: ${GSTIN} | Period: ${m.name}`, null, null, null, null, null, null, null],
    ['GSTIN/UIN of Recipient', 'Invoice Number', 'Invoice date', 'Taxable Value', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess'],
    ['27BBBBB1111B1Z9', `INV-${m.fp}-01`, m.dt, halfGross, 0, Math.round(cgstGross / 2), Math.round(sgstGross / 2), 0],
  ];
  const b2csRows = [
    ['Type', 'Place Of Supply', 'Rate', 'Taxable Value', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess'],
    ['OE', '27-Maharashtra', 18, halfGross, 0, cgstGross - Math.round(cgstGross / 2), sgstGross - Math.round(sgstGross / 2), 0],
  ];
  const cdnrRows = [
    ['GSTIN/UIN of Recipient', 'Note Number', 'Note Date', 'Note Type', 'Taxable Value', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess'],
  ];
  const cdnurRows = [
    ['UR Type', 'Note Number', 'Note Date', 'Note Type', 'Taxable Value', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess'],
  ];

  if (d.dn1 > 0) {
    cdnrRows.push(['27BBBBB1111B1Z9', `DN-${m.fp}-1`, m.dt, 'D', d.dn1, 0, Math.round(d.dn1 * 0.09), Math.round(d.dn1 * 0.09), 0]);
  }
  if (d.cn1 > 0) {
    if (d.cn1 >= 6000) {
      const half = d.cn1 / 2;
      cdnrRows.push(['27BBBBB1111B1Z9', `CN-${m.fp}-1`, m.dt, 'C', half, 0, Math.round(half * 0.09), Math.round(half * 0.09), 0]);
      cdnurRows.push(['B2CL', `CNU-${m.fp}-1`, m.dt, 'C', half, 0, Math.round(half * 0.09), Math.round(half * 0.09), 0]);
    } else {
      cdnrRows.push(['27BBBBB1111B1Z9', `CN-${m.fp}-1`, m.dt, 'C', d.cn1, 0, Math.round(d.cn1 * 0.09), Math.round(d.cn1 * 0.09), 0]);
    }
  }

  writeXlsx(`GSTR1_${GSTIN}_${m.fp}.xlsx`, [
    { name: 'b2b', rows: b2bRows, merges: [{ s: { r: 0, c: 0 }, e: { r: 0, c: 7 } }] },
    { name: 'b2cs', rows: b2csRows },
    { name: 'cdnr', rows: cdnrRows },
    { name: 'cdnur', rows: cdnurRows },
  ]);

  // 2. Monthly GSTR-3B Excel (Tables 3.1, 4, 6.1 with IGST/CGST/SGST/Cess)
  const net1 = d.gross1 + d.dn1 - d.cn1;
  const dutyCgst = Math.round(net1 * 0.09);
  const dutySgst = Math.round(net1 * 0.09);
  const itcCgst = d.itc3b / 2;
  const itcSgst = d.itc3b / 2;
  const cashCgst = Math.max(0, dutyCgst - itcCgst);
  const cashSgst = Math.max(0, dutySgst - itcSgst);

  writeXlsx(`GSTR3B_${GSTIN}_${m.fp}.xlsx`, [
    {
      name: 'GSTR-3B',
      rows: [
        [`Form GSTR-3B | GSTIN: ${GSTIN} | Period: ${m.name}`, null, null, null, null, null, null],
        ['Period', 'Particulars', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Cess'],
        [m.name, '3.1(a) Outward taxable supplies (other than zero rated, nil rated and exempted)', net1, 0, dutyCgst, dutySgst, 0],
        [m.name, '3.1(c) Other outward supplies (Nil rated, exempted)', 0, 0, 0, 0, 0],
        [m.name, '3.1(d) Inward supplies (liable to reverse charge)', d.rcm > 0 ? Math.round(d.rcm / 0.18) : 0, d.rcm, 0, 0, 0],
        [m.name, '4(C) Net ITC Available', 0, 0, itcCgst, itcSgst, 0],
        [m.name, '6.1 Paid through ITC', 0, 0, itcCgst, itcSgst, 0],
        [m.name, '6.1 Paid through Cash', 0, 0, cashCgst, cashSgst, 0],
      ],
      merges: [{ s: { r: 0, c: 0 }, e: { r: 0, c: 6 } }],
    },
  ]);

  // 3. Monthly GSTR-2B Excel (B2B with ITC Availability & Sec 17(5) exclusion)
  const b2b2bRows = [
    [`Form GSTR-2B | GSTIN: ${GSTIN} | Period: ${m.name}`, null, null, null, null, null, null],
    ['GSTIN of Supplier', 'Invoice Date', 'ITC Availability', 'IGST', 'CGST', 'SGST', 'Cess'],
    ['27CCCCC2222C1Z1', m.dt, 'Yes', 0, d.itc2b / 2, d.itc2b / 2, 0],
  ];
  if (d.itc17_5 > 0) {
    b2b2bRows.push(['27DDDDD3333D1Z2', m.dt, 'Ineligible - Sec 17(5)', d.itc17_5, 0, 0, 0]);
  }

  writeXlsx(`GSTR2B_${GSTIN}_${m.fp}.xlsx`, [
    { name: 'B2B_2B', rows: b2b2bRows, merges: [{ s: { r: 0, c: 0 }, e: { r: 0, c: 6 } }] },
  ]);
});

// 37. Electronic Credit Ledger
writeXlsx('Electronic_Credit_Ledger_2025-26.xlsx', [
  {
    name: 'Credit Ledger',
    rows: [
      [`Electronic Credit Ledger | GSTIN: ${GSTIN} | FY 2025-26`, null, null, null, null, null],
      ['Date', 'Description', 'IGST', 'CGST', 'SGST', 'Cess'],
      ['01/04/2025', 'Opening Balance', 10000, 7500, 7500, 0],
      ['30/04/2025', 'ITC Credited', 0, 9000, 9000, 0],
    ],
  },
]);

// 38. Electronic Cash Ledger
{
  const rows = [
    [`Electronic Cash Ledger | GSTIN: ${GSTIN} | FY 2025-26`, null, null, null, null, null],
    ['Date', 'Dr/Cr', 'IGST', 'CGST', 'SGST', 'Cess'],
  ];
  MONTHS.forEach((m, i) => {
    const d = data[i];
    const net1 = d.gross1 + d.dn1 - d.cn1;
    const dutyCgst = Math.round(net1 * 0.09);
    const dutySgst = Math.round(net1 * 0.09);
    const cashCgst = Math.max(0, dutyCgst - d.itc3b / 2);
    const cashSgst = Math.max(0, dutySgst - d.itc3b / 2);
    rows.push([m.name, 'Cr', 0, cashCgst, cashSgst, 0]);
  });
  writeXlsx('Electronic_Cash_Ledger_2025-26.xlsx', [{ name: 'Cash Ledger', rows }]);
}

// 39. Client_Books_2025-26.xlsx (CLIENT_BOOKS_FORMAT.xlsx layout)
{
  const rows = [
    ['Client Books Template', null, null, null, null, null, null],
    ['Client Name', 'Anish Synthetic Traders', null, 'GSTIN', GSTIN, 'FY Start Year', 2025],
    [null],
    ['Month', 'Net Sales as per Books', 'Output Duty / Tax on Sales', 'ITC Credit as per Books', 'Tax Paid Through Bank', 'RCM as per Books', 'Total Tax as per Books'],
  ];

  let totalBooksSales = 0;
  MONTHS.forEach((m, i) => {
    const d = data[i];
    totalBooksSales += d.booksSales;
    const net1 = d.gross1 + d.dn1 - d.cn1;
    const duty3b = Math.round(net1 * 0.09) * 2;
    const paidCash = Math.max(0, duty3b - d.itc3b);
    const booksDuty = Math.round(d.booksSales * 0.18);
    rows.push([m.short, d.booksSales, booksDuty, d.itcBooks, paidCash, d.rcm, booksDuty + d.rcm]);
  });

  rows.push(['Total', totalBooksSales]);
  rows.push([null]);
  rows.push([null]);
  rows.push(['Opening & Turnover']);
  rows.push(['Opening ITC Credit (1st Apr)', 25000]);
  rows.push(['Sales', totalBooksSales]);
  rows.push(['Sales Trading', 0]);
  rows.push(['Sale Return', 0]);
  rows.push(['Rate Diff', 0]);
  rows.push(['Interest on Sales', 500]);

  writeXlsx('Client_Books_2025-26.xlsx', [{ name: 'Client_Books', rows }]);
}

console.log('Generated 39 monthly GST Portal & Client Books .xlsx files in:', SAMPLES_DIR);
