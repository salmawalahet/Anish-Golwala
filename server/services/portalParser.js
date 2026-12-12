import { basename, extname } from 'node:path';
import * as XLSX from 'xlsx';
import { FY_MONTHS } from '../schemas/monthlySchema.js';
import {
  detectFyAndMonths,
  detectHeaderRow,
  inspectBuffer,
} from './fileInspector.js';

const MONTH_NAME_MAP = {
  jan: 'Jan',
  january: 'Jan',
  feb: 'Feb',
  february: 'Feb',
  mar: 'Mar',
  march: 'Mar',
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
};

const MONTH_NUM_TO_FY = {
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

const GSTIN_REGEX = /\b\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z]\b/i;

export function extractGstin(tokens = []) {
  for (const token of tokens) {
    if (token === null || token === undefined) continue;
    const match = String(token).match(GSTIN_REGEX);
    if (match) return match[0].toUpperCase();
  }
  return null;
}

function extractGstinFromInspection(inspection, fileName) {
  const tokens = [fileName];
  for (const sheet of inspection.sheets || []) {
    tokens.push(...(sheet.skippedBannerRows || []));
    for (const row of sheet.sampleRows || []) {
      tokens.push(...Object.values(row));
    }
  }
  return extractGstin(tokens);
}

function emptySplit(initial = null) {
  return {
    igst: initial,
    cgst: initial,
    sgst: initial,
    cess: initial,
    total: initial,
  };
}

function emptyNoteBucket(initial = null) {
  return {
    taxableValue: initial,
    igst: initial,
    cgst: initial,
    sgst: initial,
    cess: initial,
    totalTax: initial,
  };
}

function createEmptyMonthGstr1(month) {
  return {
    month,
    uploaded: false,
    alreadyNetOfNotes: false,
    grossSales: null,
    outputTax: emptySplit(null),
    debitNotes: {
      ...emptyNoteBucket(null),
      cdnr: emptyNoteBucket(null),
      cdnur: emptyNoteBucket(null),
    },
    creditNotes: {
      ...emptyNoteBucket(null),
      cdnr: emptyNoteBucket(null),
      cdnur: emptyNoteBucket(null),
    },
    netNotes: null, // D = DN - CN (signed)
    netSales: null, // E = C + D (or direct net if alreadyNetOfNotes)
    netDuty: emptySplit(null), // outputTax + DN tax - CN tax
  };
}

function initMonthZeroes(entry) {
  if (entry.uploaded) return;
  entry.uploaded = true;
  entry.grossSales = 0;
  entry.outputTax = emptySplit(0);
  entry.debitNotes = {
    ...emptyNoteBucket(0),
    cdnr: emptyNoteBucket(0),
    cdnur: emptyNoteBucket(0),
  };
  entry.creditNotes = {
    ...emptyNoteBucket(0),
    cdnr: emptyNoteBucket(0),
    cdnur: emptyNoteBucket(0),
  };
  entry.netNotes = 0;
  entry.netSales = 0;
  entry.netDuty = emptySplit(0);
}

function toNumber(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const cleaned = String(val).replace(/,/g, '').trim();
  if (!cleaned) return 0;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : 0;
}

function round2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

/**
 * Extracts FY month ('Apr'..'Mar') from a cell value (month name, date, or MMYYYY).
 */
export function parseMonthFromValue(val) {
  if (val === null || val === undefined) return null;
  const str = String(val).trim();
  if (!str) return null;

  // MMYYYY (e.g. 042025)
  const fpMatch = str.match(/^(0[1-9]|1[0-2])(20\d{2})$/);
  if (fpMatch) {
    return MONTH_NUM_TO_FY[Number(fpMatch[1])] || null;
  }

  // DD/MM/YYYY or DD-MM-YYYY or DD-MMM-YYYY
  const dmyMatch = str.match(/^\d{1,2}[/-](\d{1,2})[/-](20\d{2}|\d{2})$/);
  if (dmyMatch) {
    const m = Number(dmyMatch[1]);
    return MONTH_NUM_TO_FY[m] || null;
  }

  // YYYY-MM-DD
  const ymdMatch = str.match(/^(20\d{2})[/-](\d{1,2})[/-]\d{1,2}$/);
  if (ymdMatch) {
    const m = Number(ymdMatch[2]);
    return MONTH_NUM_TO_FY[m] || null;
  }

  // Month name (e.g. "Apr", "Apr-2025", "01-Aug-2025", "April")
  const nameMatch = str.match(
    /(?:^|[\s\-_/,.\d])(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)(?:$|[\s\-_/,.\d])/i
  );
  if (nameMatch) {
    return MONTH_NAME_MAP[nameMatch[1].toLowerCase()] || null;
  }

  return null;
}

function addTaxSplit(target, { igst = 0, cgst = 0, sgst = 0, cess = 0 }) {
  target.igst = round2((target.igst ?? 0) + igst);
  target.cgst = round2((target.cgst ?? 0) + cgst);
  target.sgst = round2((target.sgst ?? 0) + sgst);
  target.cess = round2((target.cess ?? 0) + cess);
  target.total = round2(target.igst + target.cgst + target.sgst + target.cess);
}

function addNoteBucket(bucket, { taxableValue = 0, igst = 0, cgst = 0, sgst = 0, cess = 0 }) {
  bucket.taxableValue = round2((bucket.taxableValue ?? 0) + taxableValue);
  bucket.igst = round2((bucket.igst ?? 0) + igst);
  bucket.cgst = round2((bucket.cgst ?? 0) + cgst);
  bucket.sgst = round2((bucket.sgst ?? 0) + sgst);
  bucket.cess = round2((bucket.cess ?? 0) + cess);
  bucket.totalTax = round2(bucket.igst + bucket.cgst + bucket.sgst + bucket.cess);
}

function finalizeMonthGstr1(entry) {
  if (!entry.uploaded) return entry;

  const dn = entry.debitNotes;
  const cn = entry.creditNotes;

  dn.taxableValue = round2((dn.cdnr.taxableValue ?? 0) + (dn.cdnur.taxableValue ?? 0));
  dn.igst = round2((dn.cdnr.igst ?? 0) + (dn.cdnur.igst ?? 0));
  dn.cgst = round2((dn.cdnr.cgst ?? 0) + (dn.cdnur.cgst ?? 0));
  dn.sgst = round2((dn.cdnr.sgst ?? 0) + (dn.cdnur.sgst ?? 0));
  dn.cess = round2((dn.cdnr.cess ?? 0) + (dn.cdnur.cess ?? 0));
  dn.totalTax = round2(dn.igst + dn.cgst + dn.sgst + dn.cess);

  cn.taxableValue = round2((cn.cdnr.taxableValue ?? 0) + (cn.cdnur.taxableValue ?? 0));
  cn.igst = round2((cn.cdnr.igst ?? 0) + (cn.cdnur.igst ?? 0));
  cn.cgst = round2((cn.cdnr.cgst ?? 0) + (cn.cdnur.cgst ?? 0));
  cn.sgst = round2((cn.cdnr.sgst ?? 0) + (cn.cdnur.sgst ?? 0));
  cn.cess = round2((cn.cdnr.cess ?? 0) + (cn.cdnur.cess ?? 0));
  cn.totalTax = round2(cn.igst + cn.cgst + cn.sgst + cn.cess);

  // Uniform signed rule (Section 5B): D = DN - CN
  entry.netNotes = round2(dn.taxableValue - cn.taxableValue);

  if (entry.alreadyNetOfNotes) {
    // Source total is already net of notes -> do NOT apply notes twice
    if (entry.netSales === null) {
      entry.netSales = round2(entry.grossSales ?? 0);
    }
    if (entry.grossSales === null || entry.grossSales === 0 || entry.grossSales === entry.netSales) {
      entry.grossSales = round2(entry.netSales - entry.netNotes);
    }
    entry.netDuty = { ...entry.outputTax };
  } else {
    entry.netSales = round2((entry.grossSales ?? 0) + entry.netNotes);
    entry.netDuty = {
      igst: round2((entry.outputTax.igst ?? 0) + dn.igst - cn.igst),
      cgst: round2((entry.outputTax.cgst ?? 0) + dn.cgst - cn.cgst),
      sgst: round2((entry.outputTax.sgst ?? 0) + dn.sgst - cn.sgst),
      cess: round2((entry.outputTax.cess ?? 0) + dn.cess - cn.cess),
      total: 0,
    };
    entry.netDuty.total = round2(
      entry.netDuty.igst + entry.netDuty.cgst + entry.netDuty.sgst + entry.netDuty.cess
    );
  }

  return entry;
}

/**
 * Column synonym matcher for Excel/CSV GSTR-1 sheets.
 * Mirrors the needsMapping contract used by booksParser.
 */
const GSTR1_FIELD_SYNONYMS = {
  month: [
    /^month$/i,
    /^period$/i,
    /return\s*period/i,
    /tax\s*period/i,
    /invoice\s*date/i,
    /note\s*date/i,
    /^date$/i,
  ],
  taxableValue: [
    /^taxable\s*value$/i,
    /^taxable\s*amount$/i,
    /^gross\s*sales$/i,
    /^sales(\s*as\s*per\s*gstr[\s\-_]*1)?$/i,
    /^net\s*sales(\s*as\s*per\s*gstr[\s\-_]*1)?$/i,
    /taxable\s*val/i,
  ],
  igst: [/^igst(\s*amount|\s*tax)?$/i, /integrated\s*tax/i],
  cgst: [/^cgst(\s*amount|\s*tax)?$/i, /central\s*tax/i],
  sgst: [/^sgst(\s*amount|\s*tax)?$/i, /state(\/ut)?\s*tax/i, /utgst/i],
  cess: [/^cess(\s*amount)?$/i],
  noteType: [/^note\s*type$/i, /^document\s*type$/i, /^doc\s*type$/i, /^ntty$/i, /^type$/i],
  debitNote: [/debit\s*note/i, /\bdn\b/i],
  creditNote: [/credit\s*note/i, /\bcn\b/i],
  debitNoteTax: [/debit\s*note\s*(tax|duty)/i, /\bdn\s*(tax|duty)\b/i],
  creditNoteTax: [/credit\s*note\s*(tax|duty)/i, /\bcn\s*(tax|duty)\b/i],
};

function findHeaderCandidates(headers, patterns) {
  const matches = [];
  for (const h of headers) {
    const clean = String(h || '').trim();
    if (!clean) continue;
    for (let priority = 0; priority < patterns.length; priority++) {
      if (patterns[priority].test(clean)) {
        matches.push({ header: clean, priority });
        break;
      }
    }
  }
  if (matches.length === 0) return [];
  const bestPriority = Math.min(...matches.map((m) => m.priority));
  return matches.filter((m) => m.priority === bestPriority).map((m) => m.header);
}

function resolveSheetColumns(headers, userMapping = {}, requiredFields = ['taxableValue']) {
  const resolved = {};
  const missingFields = [];
  const ambiguousFields = [];

  for (const field of Object.keys(GSTR1_FIELD_SYNONYMS)) {
    if (userMapping[field]) {
      resolved[field] = userMapping[field];
      continue;
    }

    const candidates = findHeaderCandidates(headers, GSTR1_FIELD_SYNONYMS[field]);
    if (candidates.length === 1) {
      resolved[field] = candidates[0];
    } else if (candidates.length > 1) {
      if (requiredFields.includes(field)) {
        ambiguousFields.push({ field, candidates });
      } else {
        resolved[field] = candidates[0];
      }
    } else if (requiredFields.includes(field)) {
      missingFields.push({ field, required: true });
    }
  }

  return { resolved, missingFields, ambiguousFields };
}

function classifyGstr1Sheet(sheetName) {
  const lower = String(sheetName || '').toLowerCase();
  if (/\bcdnur\b|unregistered.*note/.test(lower)) return 'cdnur';
  if (/\bcdnr\b|registered.*note|credit.*debit.*note|debit.*credit.*note/.test(lower)) return 'cdnr';
  if (/\bb2b\b|\bb2cl\b|\bb2cs\b|\bexp\b|outward|sales|gstr[\s\-_]*1|summary|sheet1/.test(lower)) {
    return 'sales';
  }
  if (/\bhsn\b|\bdocs\b|\bdoc\b|\bat\b|\batadj\b|\bexemp\b/.test(lower)) {
    return 'ignore';
  }
  return 'sales';
}

function isAlreadyNetHeader(headerName = '') {
  return /net\s*sales|net\s*taxable|net\s*of\s*notes|after\s*notes|net\s*duty/i.test(headerName);
}

function parseNoteKind(rawVal) {
  const s = String(rawVal || '').trim().toLowerCase();
  if (!s) return null;
  if (s === 'c' || s === 'cr' || s.startsWith('credit')) return 'CN';
  if (s === 'd' || s === 'dr' || s.startsWith('debit')) return 'DN';
  return null;
}

function parseGstr1Json(buffer, fileName, options = {}) {
  const data = JSON.parse(buffer.toString('utf8'));
  const monthsMap = Object.fromEntries(FY_MONTHS.map((m) => [m, createEmptyMonthGstr1(m)]));

  const fpMonth = parseMonthFromValue(data.fp || data.ret_period) || options.defaultMonth || null;
  const { fyStartYear: detectedFyStart } = detectFyAndMonths([
    fileName,
    String(data.fp || ''),
    String(data.ret_period || ''),
  ]);
  const fyStartYear = options.fyStartYear ?? detectedFyStart ?? null;

  const resolveItemMonth = (dateStr) => parseMonthFromValue(dateStr) || fpMonth;

  const extractItemTaxes = (itm) => {
    const det = itm?.itm_det || itm || {};
    return {
      taxableValue: toNumber(det.txval),
      igst: toNumber(det.iamt),
      cgst: toNumber(det.camt),
      sgst: toNumber(det.samt),
      cess: toNumber(det.csamt),
    };
  };

  // Gross sales sections (before notes): b2b, b2cl, b2cs, exp
  const processInvoiceList = (groups = [], defaultDateKey = 'idt') => {
    for (const grp of groups) {
      const invoices = grp.inv || [grp];
      for (const inv of invoices) {
        const m = resolveItemMonth(inv[defaultDateKey]);
        if (!m) continue;
        const entry = monthsMap[m];
        initMonthZeroes(entry);

        const items = inv.itms || [inv];
        for (const itm of items) {
          const vals = extractItemTaxes(itm);
          entry.grossSales = round2((entry.grossSales ?? 0) + vals.taxableValue);
          addTaxSplit(entry.outputTax, vals);
        }
      }
    }
  };

  if (Array.isArray(data.b2b)) processInvoiceList(data.b2b);
  if (Array.isArray(data.b2cl)) processInvoiceList(data.b2cl);
  if (Array.isArray(data.exp)) processInvoiceList(data.exp);
  if (Array.isArray(data.b2cs)) {
    for (const row of data.b2cs) {
      const m = fpMonth;
      if (!m) continue;
      const entry = monthsMap[m];
      initMonthZeroes(entry);
      const items = row.itms || [row];
      for (const itm of items) {
        const vals = extractItemTaxes(itm);
        entry.grossSales = round2((entry.grossSales ?? 0) + vals.taxableValue);
        addTaxSplit(entry.outputTax, vals);
      }
    }
  }

  // Notes sections: cdnr and cdnur
  const processNoteList = (groups = [], sourceKey) => {
    for (const grp of groups) {
      const notes = grp.nt || [grp];
      for (const nt of notes) {
        const kind = parseNoteKind(nt.ntty);
        const m = resolveItemMonth(nt.nt_dt);
        if (!kind || !m) continue;

        const entry = monthsMap[m];
        initMonthZeroes(entry);
        const targetGroup = kind === 'DN' ? entry.debitNotes : entry.creditNotes;

        const items = nt.itms || [nt];
        for (const itm of items) {
          const vals = extractItemTaxes(itm);
          addNoteBucket(targetGroup[sourceKey], vals);
        }
      }
    }
  };

  if (Array.isArray(data.cdnr)) processNoteList(data.cdnr, 'cdnr');
  if (Array.isArray(data.cdnur)) processNoteList(data.cdnur, 'cdnur');

  const months = FY_MONTHS.map((m) => finalizeMonthGstr1(monthsMap[m]));
  const gstin = extractGstin([data.gstin, fileName]);

  return {
    needsMapping: false,
    fileType: 'GSTR-1',
    fileName,
    gstin,
    fyStartYear,
    months,
  };
}

function parseGstr1Spreadsheet(buffer, fileName, options = {}) {
  const inspection = inspectBuffer(buffer, fileName);
  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    cellDates: false,
    dateNF: 'dd-mmm-yyyy',
  });

  const monthsMap = Object.fromEntries(FY_MONTHS.map((m) => [m, createEmptyMonthGstr1(m)]));
  const fyStartYear = options.fyStartYear ?? inspection.fyStartYear ?? null;
  const fallbackMonth =
    options.defaultMonth ??
    (inspection.months.length === 1 ? inspection.months[0] : null);

  const mappingIssues = [];

  for (const sheetMeta of inspection.sheets) {
    const kind = classifyGstr1Sheet(sheetMeta.name);
    if (kind === 'ignore' || sheetMeta.headers.length === 0) continue;

    const sheetMapping =
      options.mapping?.[sheetMeta.name] || options.mapping || {};
    const requiredFields =
      kind === 'cdnr' || kind === 'cdnur'
        ? ['taxableValue', 'noteType']
        : ['taxableValue'];

    const { resolved, missingFields, ambiguousFields } = resolveSheetColumns(
      sheetMeta.headers,
      sheetMapping,
      requiredFields
    );

    if (missingFields.length > 0 || ambiguousFields.length > 0) {
      mappingIssues.push({
        sheetName: sheetMeta.name,
        sheetKind: kind,
        missingFields,
        ambiguousFields,
        availableHeaders: sheetMeta.headers,
        sampleRows: sheetMeta.sampleRows,
      });
      continue;
    }

    const worksheet = workbook.Sheets[sheetMeta.name];
    const rows = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      defval: null,
      raw: false,
    });
    const headerIdx = sheetMeta.headerRowIndex ?? detectHeaderRow(rows, worksheet['!merges'] || []);
    const headers = sheetMeta.headers;
    const dataRows = rows.slice(headerIdx + 1);

    const colIdx = {};
    for (const [field, headerName] of Object.entries(resolved)) {
      colIdx[field] = headers.indexOf(headerName);
    }

    const alreadyNet = isAlreadyNetHeader(resolved.taxableValue);

    for (const row of dataRows) {
      if (!row || row.every((c) => c === null || c === undefined || String(c).trim() === '')) {
        continue;
      }

      const rawMonth = colIdx.month >= 0 ? row[colIdx.month] : null;
      const month = parseMonthFromValue(rawMonth) || fallbackMonth;
      if (!month) continue;

      const entry = monthsMap[month];
      initMonthZeroes(entry);

      const taxableVal = toNumber(row[colIdx.taxableValue]);
      const igst = colIdx.igst >= 0 ? toNumber(row[colIdx.igst]) : 0;
      const cgst = colIdx.cgst >= 0 ? toNumber(row[colIdx.cgst]) : 0;
      const sgst = colIdx.sgst >= 0 ? toNumber(row[colIdx.sgst]) : 0;
      const cess = colIdx.cess >= 0 ? toNumber(row[colIdx.cess]) : 0;

      if (kind === 'cdnr' || kind === 'cdnur') {
        const noteKind = parseNoteKind(row[colIdx.noteType]);
        if (!noteKind) continue;
        const targetGroup = noteKind === 'DN' ? entry.debitNotes : entry.creditNotes;
        addNoteBucket(targetGroup[kind], {
          taxableValue: Math.abs(taxableVal),
          igst: Math.abs(igst),
          cgst: Math.abs(cgst),
          sgst: Math.abs(sgst),
          cess: Math.abs(cess),
        });
      } else {
        if (alreadyNet) {
          entry.alreadyNetOfNotes = true;
          entry.netSales = round2((entry.netSales ?? 0) + taxableVal);
        } else {
          entry.grossSales = round2((entry.grossSales ?? 0) + taxableVal);
        }
        addTaxSplit(entry.outputTax, { igst, cgst, sgst, cess });

        // Support single-sheet summary with explicit DN/CN columns
        if (colIdx.debitNote >= 0) {
          const dnVal = Math.abs(toNumber(row[colIdx.debitNote]));
          const dnTax = colIdx.debitNoteTax >= 0 ? Math.abs(toNumber(row[colIdx.debitNoteTax])) : 0;
          addNoteBucket(entry.debitNotes.cdnr, { taxableValue: dnVal, igst: dnTax });
        }
        if (colIdx.creditNote >= 0) {
          const cnVal = Math.abs(toNumber(row[colIdx.creditNote]));
          const cnTax = colIdx.creditNoteTax >= 0 ? Math.abs(toNumber(row[colIdx.creditNoteTax])) : 0;
          addNoteBucket(entry.creditNotes.cdnr, { taxableValue: cnVal, igst: cnTax });
        }
      }
    }
  }

  if (mappingIssues.length > 0) {
    return {
      needsMapping: true,
      fileType: 'GSTR-1',
      fileName,
      fyStartYear,
      sheetsNeedingMapping: mappingIssues,
    };
  }

  const months = FY_MONTHS.map((m) => finalizeMonthGstr1(monthsMap[m]));
  const gstin = extractGstinFromInspection(inspection, fileName);

  return {
    needsMapping: false,
    fileType: 'GSTR-1',
    fileName,
    gstin,
    fyStartYear,
    months,
  };
}

/**
 * Parses a GSTR-1 file (.json, .xlsx, .xls, .csv) into normalized 12-month data
 * with separate gross sales, output tax, CDNR/CDNUR Debit & Credit Notes,
 * signed D = DN - CN, and net duty = outputTax + DN tax - CN tax.
 */
export function parseGstr1(buffer, fileName = 'gstr1.xlsx', options = {}) {
  const ext = extname(fileName).toLowerCase();
  if (ext === '.json') {
    return parseGstr1Json(buffer, basename(fileName), options);
  }
  return parseGstr1Spreadsheet(buffer, basename(fileName), options);
}

// ============================================================================
// GSTR-3B Parser (Tables 3.1, 4, and 6.1)
// ============================================================================

function createEmptyMonthGstr3b(month) {
  return {
    month,
    uploaded: false,
    salesGstr3b: null,                 // B5:B16 (Table 3.1a + 3.1b taxable)
    exemptAndInterest3b: null,         // B62 (Table 3.1c + 3.1e)
    dutyGstr3b: emptySplit(null),        // J5:J16 (Table 3.1a + 3.1b tax)
    rcmGstr3b: emptySplit(null),         // M22:M33 (Table 3.1d tax)
    itcGstr3b: emptySplit(null),         // B22:B33 (Table 4C Net ITC = 4A - 4B)
    paidThroughCredit: emptySplit(null), // G22:G33 (Table 6.1)
    paidThroughCash: emptySplit(null),   // H22:H33 (Table 6.1)
    taxGstr3b: null,                   // O22:O33
  };
}

function initMonthGstr3bZeroes(entry) {
  if (entry.uploaded) return;
  entry.uploaded = true;
  entry.salesGstr3b = 0;
  entry.exemptAndInterest3b = 0;
  entry.dutyGstr3b = emptySplit(0);
  entry.rcmGstr3b = emptySplit(0);
  entry.itcGstr3b = emptySplit(0);
  entry.paidThroughCredit = emptySplit(0);
  entry.paidThroughCash = emptySplit(0);
  entry.taxGstr3b = 0;
}

function parseGstr3bJson(buffer, fileName, options = {}) {
  const data = JSON.parse(buffer.toString('utf8'));
  const monthsMap = Object.fromEntries(FY_MONTHS.map((m) => [m, createEmptyMonthGstr3b(m)]));
  const fpMonth = parseMonthFromValue(data.ret_period || data.fp) || options.defaultMonth || null;
  const { fyStartYear: detectedFyStart } = detectFyAndMonths([
    fileName,
    String(data.ret_period || ''),
    String(data.fp || ''),
  ]);
  const fyStartYear = options.fyStartYear ?? detectedFyStart ?? null;
  const gstin = extractGstin([data.gstin, fileName]);

  if (fpMonth) {
    const entry = monthsMap[fpMonth];
    initMonthGstr3bZeroes(entry);

    // Table 3.1
    const sup = data.sup_details || {};
    const t31a = sup.osup_det || {};
    const t31b = sup.osup_zero || {};
    const t31c = sup.osup_nil_exmp || {};
    const t31d = sup.isup_rev || {};
    const t31e = sup.nongst_sup || {};

    entry.salesGstr3b = round2(toNumber(t31a.txval) + toNumber(t31b.txval));
    entry.exemptAndInterest3b = round2(toNumber(t31c.txval) + toNumber(t31e.txval));

    addTaxSplit(entry.dutyGstr3b, {
      igst: toNumber(t31a.iamt) + toNumber(t31b.iamt),
      cgst: toNumber(t31a.camt) + toNumber(t31b.camt),
      sgst: toNumber(t31a.samt) + toNumber(t31b.samt),
      cess: toNumber(t31a.csamt) + toNumber(t31b.csamt),
    });

    addTaxSplit(entry.rcmGstr3b, {
      igst: toNumber(t31d.iamt),
      cgst: toNumber(t31d.camt),
      sgst: toNumber(t31d.samt),
      cess: toNumber(t31d.csamt),
    });

    // Table 4: ITC (prefer itc_net; fallback to sum(itc_avl) - sum(itc_rev))
    const itcElg = data.itc_elg || {};
    if (itcElg.itc_net && typeof itcElg.itc_net === 'object') {
      addTaxSplit(entry.itcGstr3b, {
        igst: toNumber(itcElg.itc_net.iamt),
        cgst: toNumber(itcElg.itc_net.camt),
        sgst: toNumber(itcElg.itc_net.samt),
        cess: toNumber(itcElg.itc_net.csamt),
      });
    } else {
      const avl = Array.isArray(itcElg.itc_avl) ? itcElg.itc_avl : [];
      const rev = Array.isArray(itcElg.itc_rev) ? itcElg.itc_rev : [];
      const sumItc = (arr) =>
        arr.reduce(
          (acc, r) => ({
            igst: acc.igst + toNumber(r.iamt),
            cgst: acc.cgst + toNumber(r.camt),
            sgst: acc.sgst + toNumber(r.samt),
            cess: acc.cess + toNumber(r.csamt),
          }),
          { igst: 0, cgst: 0, sgst: 0, cess: 0 }
        );
      const a = sumItc(avl);
      const r = sumItc(rev);
      addTaxSplit(entry.itcGstr3b, {
        igst: round2(a.igst - r.igst),
        cgst: round2(a.cgst - r.cgst),
        sgst: round2(a.sgst - r.sgst),
        cess: round2(a.cess - r.cess),
      });
    }

    // Table 6.1: Payment of Tax
    const txPmt = data.tx_pmt || {};
    const pdCashList = Array.isArray(txPmt.pdcash) ? txPmt.pdcash : [];
    for (const c of pdCashList) {
      addTaxSplit(entry.paidThroughCash, {
        igst: toNumber(c.ipd),
        cgst: toNumber(c.cpd),
        sgst: toNumber(c.spd),
        cess: toNumber(c.cspd),
      });
    }
    const pdItc = txPmt.pditc || {};
    if (pdItc && typeof pdItc === 'object') {
      addTaxSplit(entry.paidThroughCredit, {
        igst: toNumber(pdItc.i_pdi) + toNumber(pdItc.i_pdc) + toNumber(pdItc.i_pds),
        cgst: toNumber(pdItc.c_pdi) + toNumber(pdItc.c_pdc),
        sgst: toNumber(pdItc.s_pdi) + toNumber(pdItc.s_pds),
        cess: toNumber(pdItc.cs_pdcs),
      });
    }

    const paidTotal = round2(entry.paidThroughCredit.total + entry.paidThroughCash.total);
    entry.taxGstr3b =
      paidTotal > 0 ? paidTotal : round2(entry.dutyGstr3b.total + entry.rcmGstr3b.total);
  }

  return {
    needsMapping: false,
    fileType: '3B',
    fileName,
    gstin,
    fyStartYear,
    months: FY_MONTHS.map((m) => monthsMap[m]),
  };
}

const GSTR3B_TABLE_SYNONYMS = {
  month: [/^month$/i, /^period$/i, /return\s*period/i, /tax\s*period/i],
  section: [/^table$/i, /^section$/i, /^particulars$/i, /^description$/i, /nature\s*of\s*supplies/i],
  taxableValue: [/^taxable\s*value$/i, /^taxable\s*amount$/i, /^sales(\s*as\s*per\s*gstr[\s\-_]*3b)?$/i],
  igst: [/^igst(\s*amount|\s*tax)?$/i, /integrated\s*tax/i],
  cgst: [/^cgst(\s*amount|\s*tax)?$/i, /central\s*tax/i],
  sgst: [/^sgst(\s*amount|\s*tax)?$/i, /state(\/ut)?\s*tax/i, /utgst/i],
  cess: [/^cess(\s*amount)?$/i],
  paidThroughCredit: [/paid\s*through\s*(credit|itc)/i],
  paidThroughCash: [/paid\s*through\s*cash/i],
  itcTotal: [/credit\s*as\s*per\s*gstr[\s\-_]*3b/i, /net\s*itc/i],
  rcmTotal: [/rcm\s*as\s*per\s*3b/i],
  dutyTotal: [/duty\s*as\s*per\s*gstr[\s\-_]*3b/i],
  taxTotal: [/tax\s*as\s*per\s*3b/i],
};

function resolveGenericColumns(headers, synonymsMap, userMapping = {}, requiredFields = []) {
  const resolved = {};
  const missingFields = [];
  const ambiguousFields = [];

  for (const [field, patterns] of Object.entries(synonymsMap)) {
    if (userMapping[field]) {
      resolved[field] = userMapping[field];
      continue;
    }
    const candidates = findHeaderCandidates(headers, patterns);
    if (candidates.length === 1) {
      resolved[field] = candidates[0];
    } else if (candidates.length > 1) {
      if (requiredFields.includes(field)) {
        ambiguousFields.push({ field, candidates });
      } else {
        resolved[field] = candidates[0];
      }
    } else if (requiredFields.includes(field)) {
      missingFields.push({ field, required: true });
    }
  }

  return { resolved, missingFields, ambiguousFields };
}

function parseGstr3bSpreadsheet(buffer, fileName, options = {}) {
  const inspection = inspectBuffer(buffer, fileName);
  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    cellDates: false,
    dateNF: 'dd-mmm-yyyy',
  });

  const monthsMap = Object.fromEntries(FY_MONTHS.map((m) => [m, createEmptyMonthGstr3b(m)]));
  const fyStartYear = options.fyStartYear ?? inspection.fyStartYear ?? null;
  const gstin = extractGstinFromInspection(inspection, fileName);
  const fallbackMonth =
    options.defaultMonth ?? (inspection.months.length === 1 ? inspection.months[0] : null);

  const mappingIssues = [];

  for (const sheetMeta of inspection.sheets) {
    if (sheetMeta.headers.length === 0) continue;
    const sheetMapping = options.mapping?.[sheetMeta.name] || options.mapping || {};

    const { resolved } = resolveGenericColumns(sheetMeta.headers, GSTR3B_TABLE_SYNONYMS, sheetMapping, []);
    const isRowSectionLayout = Boolean(resolved.section);

    if (!isRowSectionLayout && !resolved.taxableValue && !resolved.dutyTotal && !resolved.itcTotal) {
      mappingIssues.push({
        sheetName: sheetMeta.name,
        missingFields: [{ field: 'taxableValue', required: true }],
        ambiguousFields: [],
        availableHeaders: sheetMeta.headers,
        sampleRows: sheetMeta.sampleRows,
      });
      continue;
    }

    const worksheet = workbook.Sheets[sheetMeta.name];
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null, raw: false });
    const headerIdx = sheetMeta.headerRowIndex ?? detectHeaderRow(rows, worksheet['!merges'] || []);
    const headers = sheetMeta.headers;
    const colIdx = {};
    for (const [f, h] of Object.entries(resolved)) {
      colIdx[f] = headers.indexOf(h);
    }

    for (const row of rows.slice(headerIdx + 1)) {
      if (!row || row.every((c) => c === null || c === undefined || String(c).trim() === '')) continue;

      const rawMonth = colIdx.month >= 0 ? row[colIdx.month] : null;
      const month = parseMonthFromValue(rawMonth) || fallbackMonth;
      if (!month) continue;

      const entry = monthsMap[month];
      initMonthGstr3bZeroes(entry);

      const igst = colIdx.igst >= 0 ? toNumber(row[colIdx.igst]) : 0;
      const cgst = colIdx.cgst >= 0 ? toNumber(row[colIdx.cgst]) : 0;
      const sgst = colIdx.sgst >= 0 ? toNumber(row[colIdx.sgst]) : 0;
      const cess = colIdx.cess >= 0 ? toNumber(row[colIdx.cess]) : 0;
      const txVal = colIdx.taxableValue >= 0 ? toNumber(row[colIdx.taxableValue]) : 0;

      if (isRowSectionLayout) {
        const desc = String(row[colIdx.section] || '').toLowerCase();
        if (/3\.1\s*\(?[ab]\)?|outward taxable/.test(desc)) {
          entry.salesGstr3b = round2((entry.salesGstr3b ?? 0) + txVal);
          addTaxSplit(entry.dutyGstr3b, { igst, cgst, sgst, cess });
        } else if (/3\.1\s*\(?[ce]\)?|exempt|nil rated|non-gst/.test(desc)) {
          entry.exemptAndInterest3b = round2((entry.exemptAndInterest3b ?? 0) + txVal);
        } else if (/3\.1\s*\(?d\)?|reverse charge|\brcm\b/.test(desc)) {
          addTaxSplit(entry.rcmGstr3b, { igst, cgst, sgst, cess });
        } else if (/4\s*\(?c\)?|net itc/.test(desc)) {
          addTaxSplit(entry.itcGstr3b, { igst, cgst, sgst, cess });
        } else if (/4\s*\(?a\)?|itc available/.test(desc)) {
          addTaxSplit(entry.itcGstr3b, { igst, cgst, sgst, cess });
        } else if (/4\s*\(?b\)?|itc reversed/.test(desc)) {
          addTaxSplit(entry.itcGstr3b, { igst: -igst, cgst: -cgst, sgst: -sgst, cess: -cess });
        } else if (/paid through (itc|credit)/.test(desc)) {
          addTaxSplit(entry.paidThroughCredit, { igst, cgst, sgst, cess });
        } else if (/paid through cash/.test(desc)) {
          addTaxSplit(entry.paidThroughCash, { igst, cgst, sgst, cess });
        }
      } else {
        entry.salesGstr3b = round2((entry.salesGstr3b ?? 0) + txVal);
        const hasHeadCols =
          colIdx.igst >= 0 || colIdx.cgst >= 0 || colIdx.sgst >= 0 || colIdx.cess >= 0;
        const setHeadsNull = (split) => {
          split.igst = null;
          split.cgst = null;
          split.sgst = null;
          split.cess = null;
        };

        if (colIdx.dutyTotal >= 0) {
          entry.dutyGstr3b.total = round2((entry.dutyGstr3b.total ?? 0) + toNumber(row[colIdx.dutyTotal]));
          if (!hasHeadCols) setHeadsNull(entry.dutyGstr3b);
        } else {
          addTaxSplit(entry.dutyGstr3b, { igst, cgst, sgst, cess });
        }
        if (colIdx.itcTotal >= 0) {
          entry.itcGstr3b.total = round2((entry.itcGstr3b.total ?? 0) + toNumber(row[colIdx.itcTotal]));
          if (!hasHeadCols) setHeadsNull(entry.itcGstr3b);
        }
        if (colIdx.paidThroughCredit >= 0) {
          entry.paidThroughCredit.total = round2(
            (entry.paidThroughCredit.total ?? 0) + toNumber(row[colIdx.paidThroughCredit])
          );
          if (!hasHeadCols) setHeadsNull(entry.paidThroughCredit);
        }
        if (colIdx.paidThroughCash >= 0) {
          entry.paidThroughCash.total = round2(
            (entry.paidThroughCash.total ?? 0) + toNumber(row[colIdx.paidThroughCash])
          );
          if (!hasHeadCols) setHeadsNull(entry.paidThroughCash);
        }
        if (colIdx.rcmTotal >= 0) {
          entry.rcmGstr3b.total = round2((entry.rcmGstr3b.total ?? 0) + toNumber(row[colIdx.rcmTotal]));
          if (!hasHeadCols) setHeadsNull(entry.rcmGstr3b);
        }
        if (colIdx.taxTotal >= 0) {
          entry.taxGstr3b = round2((entry.taxGstr3b ?? 0) + toNumber(row[colIdx.taxTotal]));
        }
      }

      const paidSum = round2((entry.paidThroughCredit.total ?? 0) + (entry.paidThroughCash.total ?? 0));
      if ((entry.taxGstr3b ?? 0) === 0 && paidSum > 0) {
        entry.taxGstr3b = paidSum;
      }
    }
  }

  if (mappingIssues.length > 0) {
    return {
      needsMapping: true,
      fileType: '3B',
      fileName,
      gstin,
      fyStartYear,
      sheetsNeedingMapping: mappingIssues,
    };
  }

  return {
    needsMapping: false,
    fileType: '3B',
    fileName,
    gstin,
    fyStartYear,
    months: FY_MONTHS.map((m) => monthsMap[m]),
  };
}

/**
 * Parses a GSTR-3B file (.json, .xlsx, .xls, .csv) extracting Tables 3.1, 4, and 6.1.
 */
export function parseGstr3b(buffer, fileName = 'gstr3b.xlsx', options = {}) {
  const ext = extname(fileName).toLowerCase();
  if (ext === '.json') {
    return parseGstr3bJson(buffer, basename(fileName), options);
  }
  return parseGstr3bSpreadsheet(buffer, basename(fileName), options);
}

// ============================================================================
// GSTR-2A / 2B Parser (Excludes Section 17(5) / Ineligible ITC)
// ============================================================================

function isIneligibleItcMarker(val) {
  const s = String(val || '').trim().toLowerCase();
  if (!s) return false;
  return (
    s === 'n' ||
    s === 'no' ||
    s.includes('ineligible') ||
    s.includes('17(5)') ||
    s.includes('17 (5)') ||
    s.includes('not available')
  );
}

function createEmptyMonthGstr2(month) {
  return {
    month,
    uploaded: false,
    itcGstr2a2b: emptySplit(null),       // C22:C33 (Eligible ITC)
    ineligibleItc17_5: emptySplit(null), // Excluded Section 17(5) ITC
  };
}

function initMonthGstr2Zeroes(entry) {
  if (entry.uploaded) return;
  entry.uploaded = true;
  entry.itcGstr2a2b = emptySplit(0);
  entry.ineligibleItc17_5 = emptySplit(0);
}

function parseGstr2a2bJson(buffer, fileName, options = {}, detectedType = '2B') {
  const raw = JSON.parse(buffer.toString('utf8'));
  const data = raw.data || raw;
  const monthsMap = Object.fromEntries(FY_MONTHS.map((m) => [m, createEmptyMonthGstr2(m)]));

  const fpMonth =
    parseMonthFromValue(data.rtnprd || data.fp || raw.fp) || options.defaultMonth || null;
  const { fyStartYear: detectedFyStart } = detectFyAndMonths([
    fileName,
    String(data.rtnprd || data.fp || raw.fp || ''),
  ]);
  const fyStartYear = options.fyStartYear ?? detectedFyStart ?? null;
  const gstin = extractGstin([data.gstin, raw.gstin, fileName]);

  if (data.itcsumm) {
    if (fpMonth) {
      const entry = monthsMap[fpMonth];
      initMonthGstr2Zeroes(entry);

      const avl = data.itcsumm.itcavl?.nonrevsup || data.itcsumm.itcavl || {};
      addTaxSplit(entry.itcGstr2a2b, {
        igst: toNumber(avl.igst),
        cgst: toNumber(avl.cgst),
        sgst: toNumber(avl.sgst),
        cess: toNumber(avl.cess),
      });

      const unavl = data.itcsumm.itcunavl?.nonrevsup || data.itcsumm.itcunavl || {};
      addTaxSplit(entry.ineligibleItc17_5, {
        igst: toNumber(unavl.igst),
        cgst: toNumber(unavl.cgst),
        sgst: toNumber(unavl.sgst),
        cess: toNumber(unavl.cess),
      });
    }
  } else {
    const docRoot = data.docdata || data;
    const processGroups = (groups = [], isNote = false) => {
      for (const grp of groups) {
        const docs = grp.inv || grp.nt || [grp];
        for (const doc of docs) {
          const m = parseMonthFromValue(doc.dt || doc.idt || doc.nt_dt) || fpMonth;
          if (!m) continue;
          const entry = monthsMap[m];
          initMonthGstr2Zeroes(entry);

          const sign = isNote && String(doc.ntty || '').toUpperCase() === 'C' ? -1 : 1;
          const items = doc.items || doc.itms || [doc];
          for (const itm of items) {
            const det = itm.itm_det || itm;
            const taxes = {
              igst: sign * toNumber(det.igst ?? det.iamt),
              cgst: sign * toNumber(det.cgst ?? det.camt),
              sgst: sign * toNumber(det.sgst ?? det.samt),
              cess: sign * toNumber(det.cess ?? det.csamt),
            };
            const ineligible =
              isIneligibleItcMarker(doc.itcavl) ||
              isIneligibleItcMarker(doc.itc_elg) ||
              isIneligibleItcMarker(doc.rsn) ||
              isIneligibleItcMarker(itm.itcavl);

            if (ineligible) {
              addTaxSplit(entry.ineligibleItc17_5, taxes);
            } else {
              addTaxSplit(entry.itcGstr2a2b, taxes);
            }
          }
        }
      }
    };

    if (Array.isArray(docRoot.b2b)) processGroups(docRoot.b2b, false);
    if (Array.isArray(docRoot.cdnr)) processGroups(docRoot.cdnr, true);
    if (Array.isArray(docRoot.cdn)) processGroups(docRoot.cdn, true);
  }

  return {
    needsMapping: false,
    fileType: detectedType,
    fileName,
    gstin,
    fyStartYear,
    months: FY_MONTHS.map((m) => monthsMap[m]),
  };
}

const GSTR2_FIELD_SYNONYMS = {
  month: [/^month$/i, /^period$/i, /return\s*period/i, /invoice\s*date/i, /^date$/i],
  igst: [/^igst(\s*amount|\s*tax)?$/i, /integrated\s*tax/i],
  cgst: [/^cgst(\s*amount|\s*tax)?$/i, /central\s*tax/i],
  sgst: [/^sgst(\s*amount|\s*tax)?$/i, /state(\/ut)?\s*tax/i, /utgst/i],
  cess: [/^cess(\s*amount)?$/i],
  eligibility: [/itc\s*avail/i, /itc\s*elig/i, /^eligible$/i, /^reason$/i, /17\s*\(?5\)?/i],
};

function parseGstr2a2bSpreadsheet(buffer, fileName, options = {}, detectedType = '2B') {
  const inspection = inspectBuffer(buffer, fileName);
  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    cellDates: false,
    dateNF: 'dd-mmm-yyyy',
  });

  const monthsMap = Object.fromEntries(FY_MONTHS.map((m) => [m, createEmptyMonthGstr2(m)]));
  const fyStartYear = options.fyStartYear ?? inspection.fyStartYear ?? null;
  const gstin = extractGstinFromInspection(inspection, fileName);
  const fallbackMonth =
    options.defaultMonth ?? (inspection.months.length === 1 ? inspection.months[0] : null);

  const mappingIssues = [];

  for (const sheetMeta of inspection.sheets) {
    if (sheetMeta.headers.length === 0) continue;
    const sheetMapping = options.mapping?.[sheetMeta.name] || options.mapping || {};

    const { resolved } = resolveGenericColumns(sheetMeta.headers, GSTR2_FIELD_SYNONYMS, sheetMapping, []);
    if (!resolved.igst && !resolved.cgst && !resolved.sgst) {
      mappingIssues.push({
        sheetName: sheetMeta.name,
        missingFields: [{ field: 'igst', required: true }],
        ambiguousFields: [],
        availableHeaders: sheetMeta.headers,
        sampleRows: sheetMeta.sampleRows,
      });
      continue;
    }

    const worksheet = workbook.Sheets[sheetMeta.name];
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null, raw: false });
    const headerIdx = sheetMeta.headerRowIndex ?? detectHeaderRow(rows, worksheet['!merges'] || []);
    const headers = sheetMeta.headers;

    const colIdx = {};
    for (const [f, h] of Object.entries(resolved)) {
      colIdx[f] = headers.indexOf(h);
    }

    for (const row of rows.slice(headerIdx + 1)) {
      if (!row || row.every((c) => c === null || c === undefined || String(c).trim() === '')) continue;

      const rawMonth = colIdx.month >= 0 ? row[colIdx.month] : null;
      const month = parseMonthFromValue(rawMonth) || fallbackMonth;
      if (!month) continue;

      const entry = monthsMap[month];
      initMonthGstr2Zeroes(entry);

      const taxes = {
        igst: colIdx.igst >= 0 ? toNumber(row[colIdx.igst]) : 0,
        cgst: colIdx.cgst >= 0 ? toNumber(row[colIdx.cgst]) : 0,
        sgst: colIdx.sgst >= 0 ? toNumber(row[colIdx.sgst]) : 0,
        cess: colIdx.cess >= 0 ? toNumber(row[colIdx.cess]) : 0,
      };

      const eligVal = colIdx.eligibility >= 0 ? row[colIdx.eligibility] : '';
      if (isIneligibleItcMarker(eligVal)) {
        addTaxSplit(entry.ineligibleItc17_5, taxes);
      } else {
        addTaxSplit(entry.itcGstr2a2b, taxes);
      }
    }
  }

  if (mappingIssues.length > 0) {
    return {
      needsMapping: true,
      fileType: detectedType,
      fileName,
      gstin,
      fyStartYear,
      sheetsNeedingMapping: mappingIssues,
    };
  }

  return {
    needsMapping: false,
    fileType: detectedType,
    fileName,
    gstin,
    fyStartYear,
    months: FY_MONTHS.map((m) => monthsMap[m]),
  };
}

/**
 * Parses GSTR-2A / 2B (.json, .xlsx, .xls, .csv), excluding Section 17(5) ineligible ITC.
 */
export function parseGstr2a2b(buffer, fileName = 'gstr2b.xlsx', options = {}) {
  const ext = extname(fileName).toLowerCase();
  const detectedType = options.fileType || (/2a/i.test(fileName) ? '2A' : '2B');
  if (ext === '.json') {
    return parseGstr2a2bJson(buffer, basename(fileName), options, detectedType);
  }
  return parseGstr2a2bSpreadsheet(buffer, basename(fileName), options, detectedType);
}

// ============================================================================
// Electronic Credit Ledger Parser (Opening Credit H40)
// ============================================================================

const LEDGER_FIELD_SYNONYMS = {
  date: [/^date$/i, /deposit\s*date/i, /tran.*date/i, /^month$/i, /^period$/i],
  description: [/^description$/i, /^particulars$/i, /nature/i, /transaction\s*type/i, /^dr\/cr$/i],
  igst: [/^igst/i, /integrated\s*tax/i],
  cgst: [/^cgst/i, /central\s*tax/i],
  sgst: [/^sgst/i, /state(\/ut)?\s*tax/i, /utgst/i],
  cess: [/^cess/i],
  total: [/^total$/i, /^balance$/i, /^amount$/i],
};

/**
 * Parses Electronic Credit Ledger (.xlsx, .xls, .csv, .json) for Opening Credit (H40).
 */
export function parseCreditLedger(buffer, fileName = 'credit_ledger.xlsx', options = {}) {
  const ext = extname(fileName).toLowerCase();
  if (ext === '.json') {
    const data = JSON.parse(buffer.toString('utf8'));
    const gstin = extractGstin([data.gstin, fileName]);
    const op = data.openingBalance || data.opening_balance || {};
    const heads = {
      igst: toNumber(op.igst ?? op.iamt),
      cgst: toNumber(op.cgst ?? op.camt),
      sgst: toNumber(op.sgst ?? op.samt),
      cess: toNumber(op.cess ?? op.csamt),
      total: 0,
    };
    heads.total = round2(heads.igst + heads.cgst + heads.sgst + heads.cess);
    return {
      needsMapping: false,
      fileType: 'credit ledger',
      fileName: basename(fileName),
      gstin,
      fyStartYear: options.fyStartYear ?? null,
      openingCredit: heads.total,
      openingCreditHeads: { igst: heads.igst, cgst: heads.cgst, sgst: heads.sgst, cess: heads.cess },
    };
  }

  const inspection = inspectBuffer(buffer, fileName);
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: false, dateNF: 'dd-mmm-yyyy' });
  const fyStartYear = options.fyStartYear ?? inspection.fyStartYear ?? null;
  const gstin = extractGstinFromInspection(inspection, fileName);

  const sheetMeta = inspection.sheets[0];
  if (!sheetMeta || sheetMeta.headers.length === 0) {
    return {
      needsMapping: true,
      fileType: 'credit ledger',
      fileName: basename(fileName),
      gstin,
      fyStartYear,
      sheetsNeedingMapping: [],
    };
  }

  const sheetMapping = options.mapping?.[sheetMeta.name] || options.mapping || {};
  const { resolved } = resolveGenericColumns(sheetMeta.headers, LEDGER_FIELD_SYNONYMS, sheetMapping, []);

  if (!resolved.igst && !resolved.cgst && !resolved.sgst && !resolved.total) {
    return {
      needsMapping: true,
      fileType: 'credit ledger',
      fileName: basename(fileName),
      gstin,
      fyStartYear,
      sheetsNeedingMapping: [
        {
          sheetName: sheetMeta.name,
          missingFields: [{ field: 'igst', required: true }],
          ambiguousFields: [],
          availableHeaders: sheetMeta.headers,
          sampleRows: sheetMeta.sampleRows,
        },
      ],
    };
  }

  const worksheet = workbook.Sheets[sheetMeta.name];
  const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null, raw: false });
  const headerIdx = sheetMeta.headerRowIndex ?? detectHeaderRow(rows, worksheet['!merges'] || []);
  const headers = sheetMeta.headers;
  const colIdx = Object.fromEntries(Object.entries(resolved).map(([f, h]) => [f, headers.indexOf(h)]));

  const openingHeads = { igst: 0, cgst: 0, sgst: 0, cess: 0 };
  let openingTotal = null;

  for (const row of rows.slice(headerIdx + 1)) {
    if (!row || row.every((c) => c === null || c === undefined || String(c).trim() === '')) continue;
    const desc = colIdx.description >= 0 ? String(row[colIdx.description] || '').toLowerCase() : '';
    if (desc.includes('opening') || openingTotal === null) {
      openingHeads.igst = colIdx.igst >= 0 ? toNumber(row[colIdx.igst]) : 0;
      openingHeads.cgst = colIdx.cgst >= 0 ? toNumber(row[colIdx.cgst]) : 0;
      openingHeads.sgst = colIdx.sgst >= 0 ? toNumber(row[colIdx.sgst]) : 0;
      openingHeads.cess = colIdx.cess >= 0 ? toNumber(row[colIdx.cess]) : 0;
      const headSum = round2(openingHeads.igst + openingHeads.cgst + openingHeads.sgst + openingHeads.cess);
      openingTotal =
        headSum > 0 || colIdx.igst >= 0
          ? headSum
          : colIdx.total >= 0
          ? toNumber(row[colIdx.total])
          : 0;
      if (desc.includes('opening')) break;
    }
  }

  return {
    needsMapping: false,
    fileType: 'credit ledger',
    fileName: basename(fileName),
    gstin,
    fyStartYear,
    openingCredit: openingTotal,
    openingCreditHeads: openingHeads,
  };
}

// ============================================================================
// Electronic Cash Ledger Parser (Deposits cross-check)
// ============================================================================

/**
 * Parses Electronic Cash Ledger (.xlsx, .xls, .csv, .json) for monthly cash deposits.
 */
export function parseCashLedger(buffer, fileName = 'cash_ledger.xlsx', options = {}) {
  const monthsMap = Object.fromEntries(
    FY_MONTHS.map((m) => [
      m,
      { month: m, uploaded: false, cashLedgerDeposits: emptySplit(null) },
    ])
  );

  const ext = extname(fileName).toLowerCase();
  if (ext === '.json') {
    const data = JSON.parse(buffer.toString('utf8'));
    const gstin = extractGstin([data.gstin, fileName]);
    const fyStartYear = options.fyStartYear ?? null;
    const entries = Array.isArray(data.tr) ? data.tr : Array.isArray(data) ? data : [];
    for (const item of entries) {
      const drCr = String(item.tr_typ || item.drcr || '').toLowerCase();
      if (drCr === 'dr' || drCr === 'debit') continue;
      const m = parseMonthFromValue(item.dt || item.dpt_dt) || options.defaultMonth;
      if (!m) continue;
      const entry = monthsMap[m];
      if (!entry.uploaded) {
        entry.uploaded = true;
        entry.cashLedgerDeposits = emptySplit(0);
      }
      addTaxSplit(entry.cashLedgerDeposits, {
        igst: toNumber(item.igst ?? item.iamt),
        cgst: toNumber(item.cgst ?? item.camt),
        sgst: toNumber(item.sgst ?? item.samt),
        cess: toNumber(item.cess ?? item.csamt),
      });
    }
    return {
      needsMapping: false,
      fileType: 'cash ledger',
      fileName: basename(fileName),
      gstin,
      fyStartYear,
      months: FY_MONTHS.map((m) => monthsMap[m]),
    };
  }

  const inspection = inspectBuffer(buffer, fileName);
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: false, dateNF: 'dd-mmm-yyyy' });
  const fyStartYear = options.fyStartYear ?? inspection.fyStartYear ?? null;
  const gstin = extractGstinFromInspection(inspection, fileName);
  const fallbackMonth =
    options.defaultMonth ?? (inspection.months.length === 1 ? inspection.months[0] : null);

  const sheetMeta = inspection.sheets[0];
  if (!sheetMeta || sheetMeta.headers.length === 0) {
    return {
      needsMapping: true,
      fileType: 'cash ledger',
      fileName: basename(fileName),
      gstin,
      fyStartYear,
      sheetsNeedingMapping: [],
    };
  }

  const sheetMapping = options.mapping?.[sheetMeta.name] || options.mapping || {};
  const { resolved } = resolveGenericColumns(sheetMeta.headers, LEDGER_FIELD_SYNONYMS, sheetMapping, []);
  if (!resolved.igst && !resolved.cgst && !resolved.sgst && !resolved.total) {
    return {
      needsMapping: true,
      fileType: 'cash ledger',
      fileName: basename(fileName),
      gstin,
      fyStartYear,
      sheetsNeedingMapping: [
        {
          sheetName: sheetMeta.name,
          missingFields: [{ field: 'igst', required: true }],
          ambiguousFields: [],
          availableHeaders: sheetMeta.headers,
          sampleRows: sheetMeta.sampleRows,
        },
      ],
    };
  }

  const worksheet = workbook.Sheets[sheetMeta.name];
  const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null, raw: false });
  const headerIdx = sheetMeta.headerRowIndex ?? detectHeaderRow(rows, worksheet['!merges'] || []);
  const headers = sheetMeta.headers;
  const colIdx = Object.fromEntries(Object.entries(resolved).map(([f, h]) => [f, headers.indexOf(h)]));

  for (const row of rows.slice(headerIdx + 1)) {
    if (!row || row.every((c) => c === null || c === undefined || String(c).trim() === '')) continue;

    const desc = colIdx.description >= 0 ? String(row[colIdx.description] || '').toLowerCase() : '';
    if (desc === 'dr' || desc === 'debit' || desc.includes('opening') || desc.includes('utilized')) {
      continue;
    }

    const rawDate = colIdx.date >= 0 ? row[colIdx.date] : null;
    const m = parseMonthFromValue(rawDate) || fallbackMonth;
    if (!m) continue;

    const entry = monthsMap[m];
    if (!entry.uploaded) {
      entry.uploaded = true;
      entry.cashLedgerDeposits = emptySplit(0);
    }

    addTaxSplit(entry.cashLedgerDeposits, {
      igst: colIdx.igst >= 0 ? toNumber(row[colIdx.igst]) : 0,
      cgst: colIdx.cgst >= 0 ? toNumber(row[colIdx.cgst]) : 0,
      sgst: colIdx.sgst >= 0 ? toNumber(row[colIdx.sgst]) : 0,
      cess: colIdx.cess >= 0 ? toNumber(row[colIdx.cess]) : 0,
    });
  }

  return {
    needsMapping: false,
    fileType: 'cash ledger',
    fileName: basename(fileName),
    gstin,
    fyStartYear,
    months: FY_MONTHS.map((m) => monthsMap[m]),
  };
}

// ============================================================================
// Multi-File FY Merger & Consistency Flagger
// ============================================================================

function mergeSplitInto(target, src) {
  if (!src) return;
  for (const k of ['igst', 'cgst', 'sgst', 'cess']) {
    if (src[k] !== null && src[k] !== undefined) {
      target[k] = round2((target[k] ?? 0) + src[k]);
    }
  }
}

/**
 * Parses and merges multiple Portal files (GSTR-1, 3B, 2A/2B, Credit Ledger, Cash Ledger)
 * into one 12-month FY payload. Flags duplicate months, missing months, GSTIN mismatches,
 * and FY mismatches.
 */
export function mergePortalFiles(files = [], options = {}) {
  const parsedResults = [];
  const needsMappingFiles = [];

  for (const item of files) {
    const fileName = item.fileName || 'upload';
    let fileType = item.fileType;
    if (!fileType) {
      const insp = inspectBuffer(item.buffer, fileName);
      fileType = insp.fileTypeGuess.type;
    }

    const parseOpts = {
      fyStartYear: item.fyStartYear,
      defaultMonth: item.defaultMonth,
      mapping: item.mapping,
      fileType,
    };

    let parsed;
    if (fileType === 'GSTR-1') {
      parsed = parseGstr1(item.buffer, fileName, parseOpts);
    } else if (fileType === '3B') {
      parsed = parseGstr3b(item.buffer, fileName, parseOpts);
    } else if (fileType === '2A' || fileType === '2B') {
      parsed = parseGstr2a2b(item.buffer, fileName, parseOpts);
    } else if (fileType === 'credit ledger') {
      parsed = parseCreditLedger(item.buffer, fileName, parseOpts);
    } else if (fileType === 'cash ledger') {
      parsed = parseCashLedger(item.buffer, fileName, parseOpts);
    } else {
      continue;
    }

    if (parsed.needsMapping) {
      needsMappingFiles.push(parsed);
    } else {
      parsedResults.push(parsed);
    }
  }

  const expectedGstin =
    options.gstin || parsedResults.find((r) => r.gstin)?.gstin || null;
  const expectedFyStartYear =
    options.fyStartYear || parsedResults.find((r) => r.fyStartYear)?.fyStartYear || null;

  const mismatchedGstinFiles = [];
  const mismatchedFyFiles = [];

  for (const res of parsedResults) {
    if (expectedGstin && res.gstin && res.gstin !== expectedGstin) {
      mismatchedGstinFiles.push({
        fileName: res.fileName,
        fileType: res.fileType,
        expectedGstin,
        actualGstin: res.gstin,
      });
    }
    if (expectedFyStartYear && res.fyStartYear && res.fyStartYear !== expectedFyStartYear) {
      mismatchedFyFiles.push({
        fileName: res.fileName,
        fileType: res.fileType,
        expectedFyStartYear,
        actualFyStartYear: res.fyStartYear,
      });
    }
  }

  const nullHeads = () => ({ igst: null, cgst: null, sgst: null, cess: null });
  const months = FY_MONTHS.map((month) => ({
    month,
    salesGstr3b: null,
    salesGstr1: null,
    debitNotesGstr1: null,
    creditNotesGstr1: null,
    netNotesGstr1: null,
    salesBooks: null,
    dutyGstr3b: null,
    dutyGstr1: null,
    dutyBooks: null,
    itcGstr3b: null,
    itcGstr2a2b: null,
    paidThroughCredit: null,
    paidThroughCash: null,
    paidThroughBankBooks: null,
    rcmGstr3b: null,
    rcmBooks: null,
    taxGstr3b: null,
    taxBooks: null,
    itcBooks: null,
    cashLedgerDeposits: null,
    taxHeads: {
      dutyGstr3b: nullHeads(),
      dutyGstr1: nullHeads(),
      dutyBooks: nullHeads(),
      itcGstr3b: nullHeads(),
      itcGstr2a2b: nullHeads(),
      itcBooks: nullHeads(),
      paidThroughCredit: nullHeads(),
      paidThroughCash: nullHeads(),
      paidThroughBankBooks: nullHeads(),
      cashLedgerDeposits: nullHeads(),
    },
  }));

  const monthIdxMap = Object.fromEntries(FY_MONTHS.map((m, i) => [m, i]));
  const seenMonthSources = new Map();
  const uploadedTypes = new Set();

  const recordMonthSource = (groupKey, month, fileName) => {
    uploadedTypes.add(groupKey);
    const key = `${groupKey}:${month}`;
    if (!seenMonthSources.has(key)) seenMonthSources.set(key, []);
    seenMonthSources.get(key).push(fileName);
  };

  let openingPortal = null;
  let openingPortalHeads = nullHeads();
  let exemptAndInterest3b = null;

  for (const res of parsedResults) {
    if (res.fileType === 'credit ledger') {
      if (res.openingCredit !== null && res.openingCredit !== undefined) {
        openingPortal = res.openingCredit;
        openingPortalHeads = { ...res.openingCreditHeads };
      }
      continue;
    }

    const typeKey = res.fileType === '2A' || res.fileType === '2B' ? '2A/2B' : res.fileType;

    for (const mEntry of res.months || []) {
      if (!mEntry.uploaded) continue;
      recordMonthSource(typeKey, mEntry.month, res.fileName);
      const target = months[monthIdxMap[mEntry.month]];

      if (res.fileType === 'GSTR-1') {
        target.salesGstr1 = round2((target.salesGstr1 ?? 0) + (mEntry.grossSales ?? 0));
        target.debitNotesGstr1 = round2(
          (target.debitNotesGstr1 ?? 0) + (mEntry.debitNotes?.taxableValue ?? 0)
        );
        target.creditNotesGstr1 = round2(
          (target.creditNotesGstr1 ?? 0) + (mEntry.creditNotes?.taxableValue ?? 0)
        );
        target.netNotesGstr1 = round2((target.netNotesGstr1 ?? 0) + (mEntry.netNotes ?? 0));
        target.dutyGstr1 = round2((target.dutyGstr1 ?? 0) + (mEntry.netDuty?.total ?? 0));
        mergeSplitInto(target.taxHeads.dutyGstr1, mEntry.netDuty);
      } else if (res.fileType === '3B') {
        target.salesGstr3b = round2((target.salesGstr3b ?? 0) + (mEntry.salesGstr3b ?? 0));
        target.dutyGstr3b = round2((target.dutyGstr3b ?? 0) + (mEntry.dutyGstr3b?.total ?? 0));
        target.itcGstr3b = round2((target.itcGstr3b ?? 0) + (mEntry.itcGstr3b?.total ?? 0));
        target.paidThroughCredit = round2(
          (target.paidThroughCredit ?? 0) + (mEntry.paidThroughCredit?.total ?? 0)
        );
        target.paidThroughCash = round2(
          (target.paidThroughCash ?? 0) + (mEntry.paidThroughCash?.total ?? 0)
        );
        target.rcmGstr3b = round2((target.rcmGstr3b ?? 0) + (mEntry.rcmGstr3b?.total ?? 0));
        target.taxGstr3b = round2((target.taxGstr3b ?? 0) + (mEntry.taxGstr3b ?? 0));

        mergeSplitInto(target.taxHeads.dutyGstr3b, mEntry.dutyGstr3b);
        mergeSplitInto(target.taxHeads.itcGstr3b, mEntry.itcGstr3b);
        mergeSplitInto(target.taxHeads.paidThroughCredit, mEntry.paidThroughCredit);
        mergeSplitInto(target.taxHeads.paidThroughCash, mEntry.paidThroughCash);

        if (mEntry.exemptAndInterest3b !== null) {
          exemptAndInterest3b = round2((exemptAndInterest3b ?? 0) + mEntry.exemptAndInterest3b);
        }
      } else if (res.fileType === '2A' || res.fileType === '2B') {
        target.itcGstr2a2b = round2((target.itcGstr2a2b ?? 0) + (mEntry.itcGstr2a2b?.total ?? 0));
        mergeSplitInto(target.taxHeads.itcGstr2a2b, mEntry.itcGstr2a2b);
      } else if (res.fileType === 'cash ledger') {
        target.cashLedgerDeposits = round2(
          (target.cashLedgerDeposits ?? 0) + (mEntry.cashLedgerDeposits?.total ?? 0)
        );
        mergeSplitInto(target.taxHeads.cashLedgerDeposits, mEntry.cashLedgerDeposits);
      }
    }
  }

  const duplicateMonths = [];
  for (const [key, fileNames] of seenMonthSources.entries()) {
    if (fileNames.length > 1) {
      const [fileType, month] = key.split(':');
      duplicateMonths.push({ fileType, month, files: fileNames });
    }
  }

  const missingMonths = {};
  for (const typeKey of uploadedTypes) {
    const missing = FY_MONTHS.filter((m) => !seenMonthSources.has(`${typeKey}:${m}`));
    if (missing.length > 0) {
      missingMonths[typeKey] = missing;
    }
  }

  return {
    fyStartYear: expectedFyStartYear,
    gstin: expectedGstin,
    months,
    openingCredit: {
      portal: openingPortal,
      books: null,
      portalHeads: openingPortalHeads,
      booksHeads: nullHeads(),
    },
    turnover: {
      gst: {
        taxableSales3b: null,
        trading: null,
        saleReturn: null,
        rateDiff: null,
        exemptAndInterest3b,
      },
      books: {
        sales: null,
        trading: null,
        saleReturn: null,
        rateDiff: null,
        interestOnSales: null,
      },
    },
    needsMappingFiles,
    flags: {
      duplicateMonths,
      missingMonths,
      mismatchedGstinFiles,
      mismatchedFyFiles,
    },
  };
}
