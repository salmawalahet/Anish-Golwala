import { basename } from 'node:path';
import * as XLSX from 'xlsx';
import { FY_MONTHS } from '../schemas/monthlySchema.js';
import { detectHeaderRow, inspectBuffer } from './fileInspector.js';
import { extractGstin, parseMonthFromValue } from './portalParser.js';

function toNumber(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  const cleaned = String(val).replace(/,/g, '').trim();
  if (!cleaned) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

const BOOKS_SYNONYMS = {
  month: [/^month$/i, /^period$/i],
  salesBooks: [/net\s*sales\s*as\s*per\s*books/i, /^sales(\s*books)?$/i, /^taxable\s*sales$/i],
  dutyBooks: [/output\s*duty/i, /duty\s*as\s*per\s*books/i, /output\s*tax/i],
  itcBooks: [/itc\s*(credit\s*)?as\s*per\s*books/i, /credit\s*as\s*per\s*books/i],
  paidThroughBankBooks: [/paid\s*through\s*bank/i, /bank\s*paid/i],
  rcmBooks: [/rcm\s*as\s*per\s*books/i, /^rcm$/i],
  taxBooks: [/total\s*tax\s*as\s*per\s*books/i, /^tax\s*as\s*per\s*books$/i],
};

function findBestHeader(headers, patterns) {
  for (const pat of patterns) {
    const match = headers.find((h) => pat.test(String(h || '').trim()));
    if (match) return match;
  }
  return null;
}

/**
 * Parses Client Books (.xlsx / .xls / .csv), auto-recognizing CLIENT_BOOKS_FORMAT.xlsx
 * or using header matching with needsMapping fallback.
 */
export function parseBooksFile(buffer, fileName = 'books.xlsx', options = {}) {
  const inspection = inspectBuffer(buffer, fileName);
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: false, dateNF: 'dd-mmm-yyyy' });

  const months = FY_MONTHS.map((month) => ({
    month,
    salesBooks: null,
    dutyBooks: null,
    itcBooks: null,
    paidThroughBankBooks: null,
    rcmBooks: null,
    taxBooks: null,
  }));
  const monthIdxMap = Object.fromEntries(FY_MONTHS.map((m, i) => [m, i]));

  let openingCreditBooks = null;
  const turnoverBooks = {
    sales: null,
    trading: null,
    saleReturn: null,
    rateDiff: null,
    interestOnSales: null,
  };

  let fyStartYear = options.fyStartYear ?? inspection.fyStartYear ?? null;
  let gstin = extractGstin([
    fileName,
    ...(inspection.sheets?.[0]?.skippedBannerRows || []),
  ]);

  // Fast path: CLIENT_BOOKS_FORMAT.xlsx ("Client_Books" sheet)
  if (workbook.SheetNames.includes('Client_Books')) {
    const ws = workbook.Sheets['Client_Books'];
    const cellVal = (addr) => (ws[addr] ? ws[addr].v : null);
    const fyCell = toNumber(cellVal('G2'));
    if (fyCell && fyCell >= 2017) fyStartYear = fyCell;
    const gstinCell = cellVal('E2');
    if (gstinCell) gstin = extractGstin([gstinCell]) || gstin;

    for (let i = 0; i < 12; i++) {
      const r = 5 + i;
      months[i].salesBooks = toNumber(cellVal(`B${r}`));
      months[i].dutyBooks = toNumber(cellVal(`C${r}`));
      months[i].itcBooks = toNumber(cellVal(`D${r}`));
      months[i].paidThroughBankBooks = toNumber(cellVal(`E${r}`));
      months[i].rcmBooks = toNumber(cellVal(`F${r}`));
      months[i].taxBooks = toNumber(cellVal(`G${r}`));
    }

    openingCreditBooks = toNumber(cellVal('B21'));
    turnoverBooks.sales = toNumber(cellVal('B22'));
    turnoverBooks.trading = toNumber(cellVal('B23'));
    turnoverBooks.saleReturn = toNumber(cellVal('B24'));
    turnoverBooks.rateDiff = toNumber(cellVal('B25'));
    turnoverBooks.interestOnSales = toNumber(cellVal('B26'));

    return {
      needsMapping: false,
      fileType: 'Books',
      fileName: basename(fileName),
      gstin,
      fyStartYear,
      months,
      openingCreditBooks,
      turnoverBooks,
    };
  }

  // Generic Books spreadsheet path
  const sheetMeta = inspection.sheets[0];
  if (!sheetMeta || sheetMeta.headers.length === 0) {
    return {
      needsMapping: true,
      fileType: 'Books',
      fileName: basename(fileName),
      gstin,
      fyStartYear,
      sheetsNeedingMapping: [],
    };
  }

  const userMapping = options.mapping?.[sheetMeta.name] || options.mapping || {};
  const resolved = {};
  for (const [field, patterns] of Object.entries(BOOKS_SYNONYMS)) {
    resolved[field] = userMapping[field] || findBestHeader(sheetMeta.headers, patterns);
  }

  if (!resolved.salesBooks && !resolved.dutyBooks && !resolved.itcBooks) {
    return {
      needsMapping: true,
      fileType: 'Books',
      fileName: basename(fileName),
      gstin,
      fyStartYear,
      sheetsNeedingMapping: [
        {
          sheetName: sheetMeta.name,
          missingFields: [{ field: 'salesBooks', required: true }],
          ambiguousFields: [],
          availableHeaders: sheetMeta.headers,
          sampleRows: sheetMeta.sampleRows,
        },
      ],
    };
  }

  const ws = workbook.Sheets[sheetMeta.name];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: false });
  const headerIdx = sheetMeta.headerRowIndex ?? detectHeaderRow(rows, ws['!merges'] || []);
  const colIdx = Object.fromEntries(
    Object.entries(resolved).map(([f, h]) => [f, h ? sheetMeta.headers.indexOf(h) : -1])
  );

  for (const row of rows.slice(headerIdx + 1)) {
    if (!row || row.every((c) => c === null || c === undefined || String(c).trim() === '')) continue;
    const m = colIdx.month >= 0 ? parseMonthFromValue(row[colIdx.month]) : null;
    if (!m) continue;
    const target = months[monthIdxMap[m]];
    if (colIdx.salesBooks >= 0) target.salesBooks = toNumber(row[colIdx.salesBooks]);
    if (colIdx.dutyBooks >= 0) target.dutyBooks = toNumber(row[colIdx.dutyBooks]);
    if (colIdx.itcBooks >= 0) target.itcBooks = toNumber(row[colIdx.itcBooks]);
    if (colIdx.paidThroughBankBooks >= 0) {
      target.paidThroughBankBooks = toNumber(row[colIdx.paidThroughBankBooks]);
    }
    if (colIdx.rcmBooks >= 0) target.rcmBooks = toNumber(row[colIdx.rcmBooks]);
    if (colIdx.taxBooks >= 0) target.taxBooks = toNumber(row[colIdx.taxBooks]);
  }

  return {
    needsMapping: false,
    fileType: 'Books',
    fileName: basename(fileName),
    gstin,
    fyStartYear,
    months,
    openingCreditBooks,
    turnoverBooks,
  };
}
