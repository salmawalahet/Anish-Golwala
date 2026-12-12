import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import ExcelJS from 'exceljs';

const __dirname = dirname(fileURLToPath(import.meta.url));
export const DEFAULT_TEMPLATE_PATH = resolve(
  __dirname,
  '..',
  'template',
  'RECONCILIATION WORK SHEET 25-26-FIXED.xlsx'
);

function isFormulaCell(cell) {
  if (!cell) return false;
  if (cell.type === ExcelJS.ValueType.Formula) return true;
  if (cell.value && typeof cell.value === 'object' && ('formula' in cell.value || 'sharedFormula' in cell.value)) {
    return true;
  }
  return false;
}

/**
 * Safely writes an input value to a non-formula cell while preserving all styles,
 * borders, fills, number formats, and alignments.
 */
function setInputCell(ws, address, value) {
  const cell = ws.getCell(address);
  if (isFormulaCell(cell)) {
    throw new Error(`Refusing to overwrite formula cell ${address}`);
  }
  if (value !== undefined) {
    cell.value = value;
  }
}

function setFormulaResult(ws, address, result) {
  const cell = ws.getCell(address);
  if (!isFormulaCell(cell)) return;
  const formula = cell.value?.formula;
  if (!formula) return;
  cell.value = { formula, result };
}

function numOrZero(v) {
  return typeof v === 'number' && Number.isFinite(v) ? v : 0;
}

function round2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

function formatPartyHeader(fyPayload) {
  const name = fyPayload?.clientName ? String(fyPayload.clientName).trim() : '';
  const gstin = fyPayload?.gstin ? String(fyPayload.gstin).trim() : '';
  if (name && gstin) return `${name} (${gstin})`;
  if (name) return name;
  if (gstin) return gstin;
  return undefined;
}

/**
 * Loads RECONCILIATION WORK SHEET 25-26-FIXED.xlsx, writes only the Section 5
 * input cells on Sheet1 (plus P1 and B1), preserves all formulas and styles,
 * sets fullCalcOnLoad = true, and returns an xlsx Buffer.
 */
export async function generateReconciliationWorkbook(
  fyPayload,
  { templatePath = DEFAULT_TEMPLATE_PATH } = {}
) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(templatePath);

  workbook.calcProperties.fullCalcOnLoad = true;

  const ws = workbook.getWorksheet('Sheet1');
  if (!ws) {
    throw new Error('Template workbook is missing Sheet1');
  }

  // Header cells: P1 (FY Start Year) & B1 (Optional Name / GSTIN)
  if (fyPayload?.fyStartYear !== null && fyPayload?.fyStartYear !== undefined) {
    setInputCell(ws, 'P1', fyPayload.fyStartYear);
  }
  const partyText = formatPartyHeader(fyPayload);
  if (partyText !== undefined) {
    setInputCell(ws, 'B1', partyText);
  }

  // Monthly input rows (12 months: Apr..Mar)
  const months = fyPayload?.months || [];
  for (let i = 0; i < Math.min(months.length, 12); i++) {
    const m = months[i] || {};
    const rowSec1 = 5 + i;
    const rowSec2 = 22 + i;
    const rowSec3 = 39 + i;

    // Sec 1: Sales & Duty (B5:D16, G5:G16, J5:K16, M5:M16)
    // Note: E5:E16 (=C+D), F5:F16 (=B-E), H5:H16 (=E-G), L5:L16 (=J-K), N5:N16 (=J-M) are formulas
    setInputCell(ws, `B${rowSec1}`, m.salesGstr3b ?? null);
    setInputCell(ws, `C${rowSec1}`, m.salesGstr1 ?? null);
    setInputCell(ws, `D${rowSec1}`, m.netNotesGstr1 ?? null);
    setInputCell(ws, `G${rowSec1}`, m.salesBooks ?? null);
    setInputCell(ws, `J${rowSec1}`, m.dutyGstr3b ?? null);
    setInputCell(ws, `K${rowSec1}`, m.dutyGstr1 ?? null);
    setInputCell(ws, `M${rowSec1}`, m.dutyBooks ?? null);

    // Sec 2: ITC & Tax (B22:C33, G22:H33, J22:J33, M22:P33)
    // Note: D22:D33 (=B-C) are formulas
    setInputCell(ws, `B${rowSec2}`, m.itcGstr3b ?? null);
    setInputCell(ws, `C${rowSec2}`, m.itcGstr2a2b ?? null);
    setInputCell(ws, `G${rowSec2}`, m.paidThroughCredit ?? null);
    setInputCell(ws, `H${rowSec2}`, m.paidThroughCash ?? null);
    setInputCell(ws, `J${rowSec2}`, m.paidThroughBankBooks ?? null);
    setInputCell(ws, `M${rowSec2}`, m.rcmGstr3b ?? null);
    setInputCell(ws, `N${rowSec2}`, m.rcmBooks ?? null);
    setInputCell(ws, `O${rowSec2}`, m.taxGstr3b ?? null);
    setInputCell(ws, `P${rowSec2}`, m.taxBooks ?? null);

    // Sec 3: ITC 3B vs Books (C39:C50)
    // Note: B39:B50 (=B22..B33) and D39:D50 (=B-C) are formulas
    setInputCell(ws, `C${rowSec3}`, m.itcBooks ?? null);
  }

  // Sec 4: Annual Summary Opening Credit (H40, J40)
  setInputCell(ws, 'H40', fyPayload?.openingCredit?.portal ?? null);
  setInputCell(ws, 'J40', fyPayload?.openingCredit?.books ?? null);

  // Sec 5: Turnover Breakup
  // B58 stays the formula =B17 (NEVER overwrite B58)
  const gstTurnover = fyPayload?.turnover?.gst || {};
  const booksTurnover = fyPayload?.turnover?.books || {};

  setInputCell(ws, 'B59', gstTurnover.trading ?? null);
  setInputCell(ws, 'B60', gstTurnover.saleReturn ?? null);
  setInputCell(ws, 'B61', gstTurnover.rateDiff ?? null);
  setInputCell(ws, 'B62', gstTurnover.exemptAndInterest3b ?? null);

  setInputCell(ws, 'C58', booksTurnover.sales ?? null);
  setInputCell(ws, 'C59', booksTurnover.trading ?? null);
  setInputCell(ws, 'C60', booksTurnover.saleReturn ?? null);
  setInputCell(ws, 'C61', booksTurnover.rateDiff ?? null);
  setInputCell(ws, 'C62', booksTurnover.interestOnSales ?? null);

  // Update cached formula results (preserving every formula string untouched)
  // so Excel, WPS, LibreOffice, and Protected View display real values immediately.
  const fyStart = fyPayload?.fyStartYear;
  const sums = {
    B1: 0, C1: 0, D1: 0, E1: 0, F1: 0, G1: 0, H1: 0, J1: 0, K1: 0, L1: 0, M1: 0, N1: 0,
    B2: 0, C2: 0, D2: 0, G2: 0, H2: 0, J2: 0, M2: 0, N2: 0, O2: 0, P2: 0,
    B3: 0, C3: 0, D3: 0,
  };

  for (let i = 0; i < 12; i++) {
    const m = months[i] || {};
    const r1 = 5 + i;
    const r2 = 22 + i;
    const r3 = 39 + i;

    if (typeof fyStart === 'number' && Number.isFinite(fyStart)) {
      const monthDate = new Date(Date.UTC(fyStart, 3 + i, 1));
      setFormulaResult(ws, `A${r1}`, monthDate);
      setFormulaResult(ws, `A${r2}`, monthDate);
      setFormulaResult(ws, `A${r3}`, monthDate);
    }

    const b1 = numOrZero(m.salesGstr3b);
    const c1 = numOrZero(m.salesGstr1);
    const d1 = numOrZero(m.netNotesGstr1);
    const e1 = round2(c1 + d1);
    const f1 = round2(b1 - e1);
    const g1 = numOrZero(m.salesBooks);
    const h1 = round2(e1 - g1);
    const j1 = numOrZero(m.dutyGstr3b);
    const k1 = numOrZero(m.dutyGstr1);
    const l1 = round2(j1 - k1);
    const m1 = numOrZero(m.dutyBooks);
    const n1 = round2(j1 - m1);

    setFormulaResult(ws, `E${r1}`, e1);
    setFormulaResult(ws, `F${r1}`, f1);
    setFormulaResult(ws, `H${r1}`, h1);
    setFormulaResult(ws, `L${r1}`, l1);
    setFormulaResult(ws, `N${r1}`, n1);

    sums.B1 = round2(sums.B1 + b1);
    sums.C1 = round2(sums.C1 + c1);
    sums.D1 = round2(sums.D1 + d1);
    sums.E1 = round2(sums.E1 + e1);
    sums.F1 = round2(sums.F1 + f1);
    sums.G1 = round2(sums.G1 + g1);
    sums.H1 = round2(sums.H1 + h1);
    sums.J1 = round2(sums.J1 + j1);
    sums.K1 = round2(sums.K1 + k1);
    sums.L1 = round2(sums.L1 + l1);
    sums.M1 = round2(sums.M1 + m1);
    sums.N1 = round2(sums.N1 + n1);

    const b2 = numOrZero(m.itcGstr3b);
    const c2 = numOrZero(m.itcGstr2a2b);
    const d2 = round2(b2 - c2);
    const g2 = numOrZero(m.paidThroughCredit);
    const h2 = numOrZero(m.paidThroughCash);
    const j2 = numOrZero(m.paidThroughBankBooks);
    const m2 = numOrZero(m.rcmGstr3b);
    const n2 = numOrZero(m.rcmBooks);
    const o2 = numOrZero(m.taxGstr3b);
    const p2 = numOrZero(m.taxBooks);

    setFormulaResult(ws, `D${r2}`, d2);
    sums.B2 = round2(sums.B2 + b2);
    sums.C2 = round2(sums.C2 + c2);
    sums.D2 = round2(sums.D2 + d2);
    sums.G2 = round2(sums.G2 + g2);
    sums.H2 = round2(sums.H2 + h2);
    sums.J2 = round2(sums.J2 + j2);
    sums.M2 = round2(sums.M2 + m2);
    sums.N2 = round2(sums.N2 + n2);
    sums.O2 = round2(sums.O2 + o2);
    sums.P2 = round2(sums.P2 + p2);

    const b3 = b2;
    const c3 = numOrZero(m.itcBooks);
    const d3 = round2(b3 - c3);
    setFormulaResult(ws, `B${r3}`, b3);
    setFormulaResult(ws, `D${r3}`, d3);
    sums.B3 = round2(sums.B3 + b3);
    sums.C3 = round2(sums.C3 + c3);
    sums.D3 = round2(sums.D3 + d3);
  }

  for (const col of ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'J', 'K', 'L', 'M', 'N']) {
    setFormulaResult(ws, `${col}17`, sums[`${col}1`]);
  }
  for (const col of ['B', 'C', 'D', 'G', 'H', 'J', 'M', 'N', 'O', 'P']) {
    setFormulaResult(ws, `${col}34`, sums[`${col}2`]);
  }
  for (const col of ['B', 'C', 'D']) {
    setFormulaResult(ws, `${col}51`, sums[`${col}3`]);
  }

  // Block 4 Annual Summary cached results
  const h40 = numOrZero(fyPayload?.openingCredit?.portal);
  const j40 = numOrZero(fyPayload?.openingCredit?.books);
  const h41 = sums.B2;
  const j41 = sums.C3;
  const h42 = sums.J1;
  const j42 = sums.M1;
  const h43 = sums.H2;
  const j43 = sums.J2;
  const h44 = round2(h40 + h41 - h42 + h43);
  const j44 = round2(j40 + j41 - j42 + j43);

  setFormulaResult(ws, 'K40', round2(h40 - j40));
  setFormulaResult(ws, 'H41', h41);
  setFormulaResult(ws, 'J41', j41);
  setFormulaResult(ws, 'K41', round2(h41 - j41));
  setFormulaResult(ws, 'H42', h42);
  setFormulaResult(ws, 'J42', j42);
  setFormulaResult(ws, 'K42', round2(h42 - j42));
  setFormulaResult(ws, 'H43', h43);
  setFormulaResult(ws, 'J43', j43);
  setFormulaResult(ws, 'K43', round2(h43 - j43));
  setFormulaResult(ws, 'H44', h44);
  setFormulaResult(ws, 'J44', j44);
  setFormulaResult(ws, 'K44', round2(h44 - j44));

  setFormulaResult(ws, 'M40', j40);
  setFormulaResult(ws, 'M41', j41);
  setFormulaResult(ws, 'M42', round2(j42 - j43));
  setFormulaResult(ws, 'M43', j44);

  // Block 5 Turnover cached results (B58 stays =B17)
  const b58 = sums.B1;
  const b59 = numOrZero(gstTurnover.trading);
  const b60 = numOrZero(gstTurnover.saleReturn);
  const b61 = numOrZero(gstTurnover.rateDiff);
  const b62 = numOrZero(gstTurnover.exemptAndInterest3b);
  const c58 = numOrZero(booksTurnover.sales);
  const c59 = numOrZero(booksTurnover.trading);
  const c60 = numOrZero(booksTurnover.saleReturn);
  const c61 = numOrZero(booksTurnover.rateDiff);
  const c62 = numOrZero(booksTurnover.interestOnSales);

  setFormulaResult(ws, 'B58', b58);
  setFormulaResult(ws, 'D58', round2(b58 - c58));
  setFormulaResult(ws, 'D59', round2(b59 - c59));
  setFormulaResult(ws, 'D60', round2(b60 - c60));
  setFormulaResult(ws, 'D61', round2(b61 - c61));
  setFormulaResult(ws, 'D62', round2(b62 - c62));
  const b63 = round2(b58 + b59 + b60 + b61 + b62);
  const c63 = round2(c58 + c59 + c60 + c61 + c62);
  setFormulaResult(ws, 'B63', b63);
  setFormulaResult(ws, 'C63', c63);
  setFormulaResult(ws, 'D63', round2(b63 - c63));

  const arrayBuffer = await workbook.xlsx.writeBuffer();
  return Buffer.from(arrayBuffer);
}

/**
 * Writes the generated reconciliation .xlsx directly to a CA-specified output path.
 */
export async function writeReconciliationFile(fyPayload, outputPath, options = {}) {
  const buffer = await generateReconciliationWorkbook(fyPayload, options);
  await mkdir(dirname(outputPath), { recursive: true });
  await writeFile(outputPath, buffer);
  return outputPath;
}
