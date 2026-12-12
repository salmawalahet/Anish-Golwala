import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import { createEmptyFyPayload } from '../schemas/monthlySchema.js';
import {
  DEFAULT_TEMPLATE_PATH,
  generateReconciliationWorkbook,
} from './excelWriter.js';

function getFormula(cell) {
  if (!cell?.value || typeof cell.value !== 'object') return null;
  return cell.value.formula || null;
}

describe('excelWriter.js', () => {
  it('writes only Section 5 input cells + P1/B1 and preserves all formulas, styles, merges, widths, and number formats', async () => {
    const payload = createEmptyFyPayload(2026, {
      clientName: 'Anish Golwala',
      gstin: '27AAAAA0000A1Z5',
    });

    // Populate Apr (row 5 / 22 / 39) and May (row 6 / 23 / 40) with real 0s & negative D
    Object.assign(payload.months[0], {
      salesGstr3b: 180000,
      salesGstr1: 200000,
      netNotesGstr1: -20000,
      salesBooks: 180000,
      dutyGstr3b: 32400,
      dutyGstr1: 32400,
      dutyBooks: 32400,
      itcGstr3b: 15000,
      itcGstr2a2b: 15000,
      paidThroughCredit: 15000,
      paidThroughCash: 17400,
      paidThroughBankBooks: 17400,
      rcmGstr3b: 0,
      rcmBooks: 0,
      taxGstr3b: 32400,
      taxBooks: 32400,
      itcBooks: 15000,
    });

    Object.assign(payload.months[1], {
      salesGstr3b: 0,
      salesGstr1: 0,
      netNotesGstr1: 0,
      salesBooks: 0,
    });

    payload.openingCredit.portal = 12000;
    payload.openingCredit.books = 12000;

    payload.turnover.gst = {
      taxableSales3b: 180000,
      trading: 0,
      saleReturn: 0,
      rateDiff: 0,
      exemptAndInterest3b: 500,
    };
    payload.turnover.books = {
      sales: 180000,
      trading: 0,
      saleReturn: 0,
      rateDiff: 0,
      interestOnSales: 500,
    };

    const outputBuffer = await generateReconciliationWorkbook(payload);

    // Reopen template & generated output with ExcelJS
    const tplWb = new ExcelJS.Workbook();
    await tplWb.xlsx.readFile(DEFAULT_TEMPLATE_PATH);
    const tplWs = tplWb.getWorksheet('Sheet1');

    const outWb = new ExcelJS.Workbook();
    await outWb.xlsx.load(outputBuffer);
    const outWs = outWb.getWorksheet('Sheet1');

    // 1. fullCalcOnLoad must be enabled in xl/workbook.xml
    const xwb = XLSX.read(outputBuffer, { type: 'buffer' });
    expect(xwb.Workbook?.CalcPr?.fullCalcOnLoad).toBe('1');

    // 2. P1, B1, and input cells written accurately
    expect(outWs.getCell('P1').value).toBe(2026);
    expect(outWs.getCell('B1').value).toBe('Anish Golwala (27AAAAA0000A1Z5)');

    expect(outWs.getCell('B5').value).toBe(180000);
    expect(outWs.getCell('C5').value).toBe(200000);
    expect(outWs.getCell('D5').value).toBe(-20000);
    expect(outWs.getCell('G5').value).toBe(180000);
    expect(outWs.getCell('J5').value).toBe(32400);
    expect(outWs.getCell('K5').value).toBe(32400);
    expect(outWs.getCell('M5').value).toBe(32400);

    expect(outWs.getCell('B22').value).toBe(15000);
    expect(outWs.getCell('C22').value).toBe(15000);
    expect(outWs.getCell('G22').value).toBe(15000);
    expect(outWs.getCell('H22').value).toBe(17400);
    expect(outWs.getCell('J22').value).toBe(17400);
    expect(outWs.getCell('M22').value).toBe(0);
    expect(outWs.getCell('N22').value).toBe(0);
    expect(outWs.getCell('O22').value).toBe(32400);
    expect(outWs.getCell('P22').value).toBe(32400);
    expect(outWs.getCell('C39').value).toBe(15000);

    // Real 0 vs unuploaded null
    expect(outWs.getCell('B6').value).toBe(0);
    expect(outWs.getCell('B7').value).toBeNull();

    expect(outWs.getCell('H40').value).toBe(12000);
    expect(outWs.getCell('J40').value).toBe(12000);
    expect(outWs.getCell('B62').value).toBe(500);
    expect(outWs.getCell('C58').value).toBe(180000);
    expect(outWs.getCell('C62').value).toBe(500);

    // 3. B58 stays =B17 and EVERY formula cell in template is preserved untouched
    expect(getFormula(outWs.getCell('B58'))).toBe('B17');
    expect(outWs.getCell('E5').value.result).toBe(180000);
    expect(outWs.getCell('B17').value.result).toBe(180000);
    expect(outWs.getCell('B39').value.result).toBe(15000);
    expect(outWs.getCell('H44').value.result).toBe(12000);
    expect(outWs.getCell('B58').value.result).toBe(180000);
    expect(outWs.getCell('B63').value.result).toBe(180500);

    tplWs.eachRow({ includeEmpty: false }, (tplRow, rowNumber) => {
      tplRow.eachCell({ includeEmpty: false }, (tplCell, colNumber) => {
        const tplFormula = getFormula(tplCell);
        if (tplFormula) {
          const outCell = outWs.getRow(rowNumber).getCell(colNumber);
          expect(getFormula(outCell)).toBe(tplFormula);
        }
      });
    });

    // 4. Colors, borders, merges, column widths, and number formats preserved
    expect(outWs.getCell('G5').fill).toEqual(tplWs.getCell('G5').fill);
    expect(outWs.getCell('C39').fill).toEqual(tplWs.getCell('C39').fill);
    expect(outWs.getCell('A58').fill).toEqual(tplWs.getCell('A58').fill);
    expect(outWs.getCell('M34').border).toEqual(tplWs.getCell('M34').border);
    expect(outWs.getCell('B5').border).toEqual(tplWs.getCell('B5').border);
    expect(outWs.getCell('B5').numFmt).toBe(tplWs.getCell('B5').numFmt);
    expect(outWs.model.merges).toEqual(tplWs.model.merges);

    for (let c = 1; c <= 16; c++) {
      expect(outWs.getColumn(c).width).toBe(tplWs.getColumn(c).width);
    }
  });
});
