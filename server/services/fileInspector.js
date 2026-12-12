import { readFile } from 'node:fs/promises';
import { extname, basename } from 'node:path';
import * as XLSX from 'xlsx';
import { FY_MONTHS } from '../schemas/monthlySchema.js';

export const SUPPORTED_EXTENSIONS = new Set(['.xls', '.xlsx', '.csv', '.json']);

export const FILE_TYPES = {
  GSTR1: 'GSTR-1',
  GSTR3B: '3B',
  GSTR2A: '2A',
  GSTR2B: '2B',
  CREDIT_LEDGER: 'credit ledger',
  CASH_LEDGER: 'cash ledger',
  BOOKS: 'Books',
  UNKNOWN: 'Unknown',
};

export class UnsupportedFileError extends Error {
  constructor(message, extension) {
    super(message);
    this.name = 'UnsupportedFileError';
    this.statusCode = 415;
    this.extension = extension;
  }
}

const HEADER_KEYWORDS = [
  'gstin',
  'uin',
  'invoice',
  'note',
  'date',
  'month',
  'period',
  'return',
  'taxable',
  'value',
  'sales',
  'duty',
  'tax',
  'igst',
  'cgst',
  'sgst',
  'cess',
  'itc',
  'credit',
  'debit',
  'cash',
  'bank',
  'rcm',
  'reverse charge',
  'turnover',
  'particulars',
  'description',
  'rate',
  'total',
  'balance',
  'challan',
  'cpin',
  'cin',
  'ledger',
  'opening',
  'closing',
  'receiver',
  'supplier',
  'trade',
  'pos',
  'hsn',
];

const MONTH_NAME_MAP = {
  apr: 'Apr',
  april: 'Apr',
  may: 'May',
  jun: 'Jun',
  june: 'Jun',
  jul: 'Jul',
  july: 'Jul',
  aug: 'Aug',
  august: 'Aug',
  sep: 'Sep',
  sept: 'Sep',
  september: 'Sep',
  oct: 'Oct',
  october: 'Oct',
  nov: 'Nov',
  november: 'Nov',
  dec: 'Dec',
  december: 'Dec',
  jan: 'Jan',
  january: 'Jan',
  feb: 'Feb',
  february: 'Feb',
  mar: 'Mar',
  march: 'Mar',
};

const MONTH_NUMBER_TO_FY = {
  1: 'Jan',
  2: 'Feb',
  3: 'Mar',
  4: 'Apr',
  5: 'May',
  6: 'Jun',
  7: 'Jul',
  8: 'Aug',
  9: 'Sep',
  10: 'Oct',
  11: 'Nov',
  12: 'Dec',
};

function normalizeCellText(val) {
  if (val === null || val === undefined) return '';
  return String(val).replace(/\s+/g, ' ').trim();
}

function isNumericLike(val) {
  if (typeof val === 'number') return true;
  const s = normalizeCellText(val).replace(/,/g, '');
  if (!s) return false;
  return /^[+-]?\d+(\.\d+)?$/.test(s);
}

/**
 * Checks whether a row is covered by a wide horizontal merge (typical banner/title row).
 */
function isWideMergedBanner(rowIndex, nonEmptyCount, merges = []) {
  if (nonEmptyCount > 2) return false;
  return merges.some(
    (m) =>
      m.s.r <= rowIndex &&
      m.e.r >= rowIndex &&
      m.e.c - m.s.c >= 2
  );
}

/**
 * Finds the most likely header row index in a 2D array of sheet rows,
 * skipping blank rows, banner rows, and merged titles.
 */
export function detectHeaderRow(rows, merges = []) {
  const maxScan = Math.min(rows.length, 30);
  let bestIndex = -1;
  let bestScore = -1;

  for (let r = 0; r < maxScan; r++) {
    const row = rows[r] || [];
    const cells = row.map(normalizeCellText);
    const nonEmpty = cells.filter(Boolean);

    if (nonEmpty.length < 2) continue;
    if (isWideMergedBanner(r, nonEmpty.length, merges)) continue;

    const stringCells = nonEmpty.filter((c) => !isNumericLike(c));
    if (stringCells.length < 2) continue;

    // Score based on string count, keyword hits, and uniqueness
    let keywordHits = 0;
    for (const cell of stringCells) {
      const lower = cell.toLowerCase();
      if (HEADER_KEYWORDS.some((kw) => lower.includes(kw))) {
        keywordHits += 1;
      }
    }

    const uniqueRatio = new Set(stringCells.map((c) => c.toLowerCase())).size / stringCells.length;
    const score =
      stringCells.length * 2 +
      keywordHits * 5 +
      uniqueRatio * 3 -
      (nonEmpty.length - stringCells.length) * 1.5;

    if (score > bestScore) {
      bestScore = score;
      bestIndex = r;
    }
  }

  // Fallback: first row with >= 2 non-empty cells if scoring found nothing
  if (bestIndex === -1) {
    for (let r = 0; r < rows.length; r++) {
      const nonEmpty = (rows[r] || []).map(normalizeCellText).filter(Boolean);
      if (nonEmpty.length >= 2) {
        bestIndex = r;
        break;
      }
    }
  }

  return bestIndex;
}

/**
 * Extracts unique, clean header names from the detected header row.
 */
function buildHeaders(headerRow = []) {
  const seen = new Map();
  const raw = headerRow.map(normalizeCellText);

  // Trim trailing empty cells
  let lastNonEmpty = raw.length - 1;
  while (lastNonEmpty >= 0 && !raw[lastNonEmpty]) {
    lastNonEmpty--;
  }

  const headers = [];
  for (let i = 0; i <= lastNonEmpty; i++) {
    const base = raw[i] || `Column_${i + 1}`;
    const count = seen.get(base) || 0;
    seen.set(base, count + 1);
    headers.push(count === 0 ? base : `${base}_${count + 1}`);
  }
  return headers;
}

function rowToObject(row, headers) {
  const obj = {};
  for (let i = 0; i < headers.length; i++) {
    const val = row[i];
    obj[headers[i]] = val === undefined ? null : val;
  }
  return obj;
}

function isRowEmpty(row) {
  return !row || row.every((cell) => normalizeCellText(cell) === '');
}

/**
 * Extracts FY (e.g. "2025-26") and fyStartYear (e.g. 2025) from arbitrary text tokens.
 */
export function detectFyAndMonths(textTokens = []) {
  const monthSet = new Set();
  const fyCounts = new Map();

  const recordFy = (startYear) => {
    if (startYear >= 2017 && startYear <= 2099) {
      fyCounts.set(startYear, (fyCounts.get(startYear) || 0) + 1);
    }
  };

  for (const rawToken of textTokens) {
    const token = normalizeCellText(rawToken);
    if (!token) continue;

    // 1. Explicit FY pattern: "2025-26" or "2025-2026" or "FY 25-26"
    const fyFullMatch = token.match(/\b(20\d{2})\s*[-/]\s*(20\d{2}|\d{2})\b/);
    if (fyFullMatch) {
      const y1 = Number(fyFullMatch[1]);
      const y2Raw = fyFullMatch[2];
      const y2 = y2Raw.length === 2 ? Math.floor(y1 / 100) * 100 + Number(y2Raw) : Number(y2Raw);
      if (y2 === y1 + 1) {
        recordFy(y1);
      }
    }

    // Short FY pattern like "25-26" with FY context
    const fyShortMatch = token.match(/\b(?:fy|f\.y\.?|year)\s*[:\-]?\s*(\d{2})\s*[-/]\s*(\d{2})\b/i);
    if (fyShortMatch) {
      const y1 = 2000 + Number(fyShortMatch[1]);
      const y2 = 2000 + Number(fyShortMatch[2]);
      if (y2 === y1 + 1) {
        recordFy(y1);
      }
    }

    // 2. GST return period MMYYYY (e.g. "042025", "012026")
    const fpMatch = token.match(/\b(0[1-9]|1[0-2])(20\d{2})\b/);
    if (fpMatch) {
      const m = Number(fpMatch[1]);
      const y = Number(fpMatch[2]);
      monthSet.add(MONTH_NUMBER_TO_FY[m]);
      recordFy(m >= 4 ? y : y - 1);
    }

    // 3. Date formats: DD/MM/YYYY, DD-MM-YYYY, YYYY-MM-DD
    const dmyMatch = token.match(/\b(\d{1,2})[/-](\d{1,2})[/-](20\d{2})\b/);
    if (dmyMatch) {
      const m = Number(dmyMatch[2]);
      const y = Number(dmyMatch[3]);
      if (m >= 1 && m <= 12) {
        monthSet.add(MONTH_NUMBER_TO_FY[m]);
        recordFy(m >= 4 ? y : y - 1);
      }
    }

    const ymdMatch = token.match(/\b(20\d{2})[/-](\d{1,2})[/-](\d{1,2})\b/);
    if (ymdMatch) {
      const y = Number(ymdMatch[1]);
      const m = Number(ymdMatch[2]);
      if (m >= 1 && m <= 12) {
        monthSet.add(MONTH_NUMBER_TO_FY[m]);
        recordFy(m >= 4 ? y : y - 1);
      }
    }

    // 4. Month name + optional year: "Apr-2025", "Apr 25", "aug2025", "April"
    const monthNameRegex =
      /(?:^|[\s\-_/,])(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)(?:[\s\-_/,]*(20\d{2}|\d{2}))?(?=$|[\s\-_/,.\d])/gi;
    let match;
    while ((match = monthNameRegex.exec(token)) !== null) {
      const fyMonth = MONTH_NAME_MAP[match[1].toLowerCase()];
      if (fyMonth) {
        monthSet.add(fyMonth);
        if (match[2]) {
          const yr = match[2].length === 2 ? 2000 + Number(match[2]) : Number(match[2]);
          const monthNum = Object.entries(MONTH_NUMBER_TO_FY).find(([, v]) => v === fyMonth)?.[0];
          if (monthNum) {
            recordFy(Number(monthNum) >= 4 ? yr : yr - 1);
          }
        }
      }
    }
  }

  // Pick most frequent FY start year
  let fyStartYear = null;
  let maxCount = 0;
  for (const [yr, count] of fyCounts.entries()) {
    if (count > maxCount) {
      maxCount = count;
      fyStartYear = yr;
    }
  }

  const fy =
    fyStartYear !== null
      ? `${fyStartYear}-${String((fyStartYear + 1) % 100).padStart(2, '0')}`
      : null;

  const months = FY_MONTHS.filter((m) => monthSet.has(m));

  return { fy, fyStartYear, months };
}

/**
 * Heuristically guesses GST/Books file type from filename, sheet names, headers, and banner text.
 */
export function guessFileType({ fileName = '', sheetNames = [], headers = [], bannerTexts = [], jsonKeys = [] }) {
  const corpus = [
    fileName,
    ...sheetNames,
    ...headers,
    ...bannerTexts,
    ...jsonKeys,
  ]
    .join(' ')
    .toLowerCase();

  const scores = {
    [FILE_TYPES.GSTR1]: 0,
    [FILE_TYPES.GSTR3B]: 0,
    [FILE_TYPES.GSTR2A]: 0,
    [FILE_TYPES.GSTR2B]: 0,
    [FILE_TYPES.CREDIT_LEDGER]: 0,
    [FILE_TYPES.CASH_LEDGER]: 0,
    [FILE_TYPES.BOOKS]: 0,
  };

  const reasons = [];

  if (/gstr[\s\-_]*1(?![a-z0-9])/i.test(corpus) || /\b(cdnr|cdnur|b2cs|b2cl|hsn)\b/.test(corpus)) {
    scores[FILE_TYPES.GSTR1] += 10;
    reasons.push('Matched GSTR-1 / CDNR / B2CS markers');
  }
  if (/gstr[\s\-_]*3b(?![a-z0-9])|\b3b(?![a-z0-9])/i.test(corpus) || /\b(sup_details|itc_elg|3\.1|table 6\.1)\b/.test(corpus)) {
    scores[FILE_TYPES.GSTR3B] += 10;
    reasons.push('Matched GSTR-3B / Table 3.1 / 6.1 markers');
  }
  if (/gstr[\s\-_]*2a(?![a-z0-9])|\b2a(?![a-z0-9])/i.test(corpus)) {
    scores[FILE_TYPES.GSTR2A] += 10;
    reasons.push('Matched GSTR-2A markers');
  }
  if (/gstr[\s\-_]*2b(?![a-z0-9])|\b2b(?![a-z0-9])/i.test(corpus) || /\b(itcsumm|docdata|itc available)\b/.test(corpus)) {
    scores[FILE_TYPES.GSTR2B] += 10;
    reasons.push('Matched GSTR-2B markers');
  }
  if (/electronic credit ledger|credit ledger|itc ledger/.test(corpus)) {
    scores[FILE_TYPES.CREDIT_LEDGER] += 12;
    reasons.push('Matched Electronic Credit Ledger markers');
  }
  if (/electronic cash ledger|cash ledger|\b(cpin|cin|challan)\b/.test(corpus)) {
    scores[FILE_TYPES.CASH_LEDGER] += 12;
    reasons.push('Matched Electronic Cash Ledger / Challan markers');
  }
  if (
    /client_books|books|tally|sale return|rate diff|interest on sales|paid through bank|net sales as per books/.test(
      corpus
    )
  ) {
    scores[FILE_TYPES.BOOKS] += 10;
    reasons.push('Matched Client Books markers');
  }

  let bestType = FILE_TYPES.UNKNOWN;
  let bestScore = 0;
  for (const [type, score] of Object.entries(scores)) {
    if (score > bestScore) {
      bestScore = score;
      bestType = type;
    }
  }

  const confidence = bestScore >= 10 ? 'high' : bestScore > 0 ? 'medium' : 'low';
  return {
    type: bestType,
    confidence,
    reasons,
  };
}

function inspectSpreadsheetBuffer(buffer, fileName, extension) {
  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    cellDates: false,
    dateNF: 'dd-mmm-yyyy',
  });
  const sheets = [];
  const allTokens = [fileName];
  const allHeaders = [];
  const allBanners = [];

  for (const sheetName of workbook.SheetNames) {
    allTokens.push(sheetName);
    const worksheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      defval: null,
      raw: false,
    });

    const merges = worksheet['!merges'] || [];
    const headerRowIndex = detectHeaderRow(rows, merges);

    const skippedBannerRows = [];
    if (headerRowIndex > 0) {
      for (let r = 0; r < headerRowIndex; r++) {
        const text = (rows[r] || []).map(normalizeCellText).filter(Boolean).join(' | ');
        if (text) {
          skippedBannerRows.push(text);
          allBanners.push(text);
          allTokens.push(text);
        }
      }
    }

    const headers = headerRowIndex >= 0 ? buildHeaders(rows[headerRowIndex]) : [];
    allHeaders.push(...headers);

    const dataRows =
      headerRowIndex >= 0
        ? rows.slice(headerRowIndex + 1).filter((r) => !isRowEmpty(r))
        : [];

    const sampleRows = dataRows.slice(0, 10).map((r) => rowToObject(r, headers));

    // Collect tokens from sample rows (first 30 rows) for FY/month detection
    for (const r of dataRows.slice(0, 30)) {
      for (const cell of r) {
        if (cell !== null && cell !== undefined) {
          allTokens.push(String(cell));
        }
      }
    }

    sheets.push({
      name: sheetName,
      rowCount: rows.length,
      headerRowIndex: headerRowIndex >= 0 ? headerRowIndex : null,
      headerRowNumber: headerRowIndex >= 0 ? headerRowIndex + 1 : null,
      headers,
      sampleRows,
      skippedBannerRows,
    });
  }

  const { fy, fyStartYear, months } = detectFyAndMonths(allTokens);
  const fileTypeGuess = guessFileType({
    fileName,
    sheetNames: workbook.SheetNames,
    headers: allHeaders,
    bannerTexts: allBanners,
  });

  const primarySheet = sheets[0] || { headers: [], sampleRows: [] };

  return {
    fileName,
    extension,
    fileTypeGuess,
    fy,
    fyStartYear,
    months,
    sheets,
    headers: primarySheet.headers,
    sampleRows: primarySheet.sampleRows,
  };
}

function inspectJsonBuffer(buffer, fileName) {
  const parsed = JSON.parse(buffer.toString('utf8'));
  const sheets = [];
  const jsonKeys = [];
  const allTokens = [fileName];

  const extractJsonSection = (name, records) => {
    const arr = Array.isArray(records) ? records : [records];
    const flatObjects = arr.filter((item) => item && typeof item === 'object' && !Array.isArray(item));
    const headerSet = new Set();
    for (const obj of flatObjects.slice(0, 20)) {
      for (const key of Object.keys(obj)) {
        headerSet.add(key);
        jsonKeys.push(key);
      }
    }
    const headers = [...headerSet];
    const sampleRows = flatObjects.slice(0, 10).map((obj) => {
      const row = {};
      for (const h of headers) {
        const v = obj[h];
        row[h] = v === undefined ? null : typeof v === 'object' && v !== null ? JSON.stringify(v) : v;
      }
      return row;
    });

    sheets.push({
      name,
      rowCount: flatObjects.length,
      headerRowIndex: null,
      headerRowNumber: null,
      headers,
      sampleRows,
      skippedBannerRows: [],
    });
  };

  if (Array.isArray(parsed)) {
    extractJsonSection('root', parsed);
  } else if (parsed && typeof parsed === 'object') {
    for (const [key, val] of Object.entries(parsed)) {
      jsonKeys.push(key);
      if (typeof val === 'string' || typeof val === 'number') {
        allTokens.push(`${key}: ${val}`);
      } else if (Array.isArray(val) && val.length > 0) {
        extractJsonSection(key, val);
      } else if (val && typeof val === 'object') {
        // Nested GST portal objects like data.docdata or sup_details
        for (const [subKey, subVal] of Object.entries(val)) {
          jsonKeys.push(subKey);
          if (typeof subVal === 'string' || typeof subVal === 'number') {
            allTokens.push(`${subKey}: ${subVal}`);
          } else if (Array.isArray(subVal) && subVal.length > 0) {
            extractJsonSection(`${key}.${subKey}`, subVal);
          }
        }
        if (sheets.length === 0) {
          extractJsonSection(key, val);
        }
      }
    }
    if (sheets.length === 0) {
      extractJsonSection('root', parsed);
    }
  }

  // Collect string values from sampleRows for FY/month detection
  for (const sheet of sheets) {
    for (const row of sheet.sampleRows) {
      for (const val of Object.values(row)) {
        if (val !== null && val !== undefined) allTokens.push(String(val));
      }
    }
  }

  const { fy, fyStartYear, months } = detectFyAndMonths(allTokens);
  const fileTypeGuess = guessFileType({
    fileName,
    sheetNames: sheets.map((s) => s.name),
    headers: sheets.flatMap((s) => s.headers),
    jsonKeys,
  });

  const primarySheet = sheets[0] || { headers: [], sampleRows: [] };

  return {
    fileName,
    extension: '.json',
    fileTypeGuess,
    fy,
    fyStartYear,
    months,
    sheets,
    headers: primarySheet.headers,
    sampleRows: primarySheet.sampleRows,
  };
}

/**
 * Inspects an uploaded file buffer (.xls, .xlsx, .csv, .json).
 * Throws UnsupportedFileError for unsupported extensions such as .pdf.
 */
export function inspectBuffer(buffer, fileName = 'upload') {
  const extension = extname(fileName).toLowerCase();

  if (!SUPPORTED_EXTENSIONS.has(extension)) {
    throw new UnsupportedFileError(
      `Unsupported file format '${extension || 'unknown'}'. Supported formats: .xls, .xlsx, .csv, .json. PDF and binary documents cannot be parsed directly.`,
      extension
    );
  }

  if (extension === '.json') {
    return inspectJsonBuffer(buffer, basename(fileName));
  }

  return inspectSpreadsheetBuffer(buffer, basename(fileName), extension);
}

/**
 * Inspects a file on disk by path.
 */
export async function inspectFile(filePath) {
  const buffer = await readFile(filePath);
  return inspectBuffer(buffer, basename(filePath));
}
