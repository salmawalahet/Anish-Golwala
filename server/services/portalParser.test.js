import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { fyReconciliationSchema } from '../schemas/monthlySchema.js';
import {
  mergePortalFiles,
  parseCashLedger,
  parseCreditLedger,
  parseGstr1,
  parseGstr2a2b,
  parseGstr3b,
} from './portalParser.js';

function makeMultiSheetBuffer(sheets) {
  const wb = XLSX.utils.book_new();
  for (const { name, rows } of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

describe('portalParser - GSTR-1', () => {
  it('handles CN > DN (negative D = DN - CN) across CDNR & CDNUR with IGST/CGST/SGST/Cess splits', () => {
    const buffer = makeMultiSheetBuffer([
      {
        name: 'b2b',
        rows: [
          ['GSTR-1 B2B Sales', null, null, null, null, null],
          ['Month', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Cess'],
          ['Apr-2025', 200000, 18000, 9000, 9000, 500],
        ],
      },
      {
        name: 'cdnr',
        rows: [
          ['Month', 'Note Type', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Cess'],
          ['Apr-2025', 'D', 10000, 1800, 0, 0, 0],
          ['Apr-2025', 'C', 25000, 0, 2250, 2250, 100],
        ],
      },
      {
        name: 'cdnur',
        rows: [
          ['Month', 'Note Type', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Cess'],
          ['Apr-2025', 'Credit Note', 5000, 900, 0, 0, 0],
        ],
      },
    ]);

    const res = parseGstr1(buffer, 'GSTR1_Apr2025.xlsx');
    expect(res.needsMapping).toBe(false);
    expect(res.fyStartYear).toBe(2025);

    const apr = res.months[0];
    expect(apr.month).toBe('Apr');
    expect(apr.grossSales).toBe(200000);
    expect(apr.outputTax).toEqual({
      igst: 18000,
      cgst: 9000,
      sgst: 9000,
      cess: 500,
      total: 36500,
    });

    // DN = 10,000 (CDNR), CN = 25,000 (CDNR) + 5,000 (CDNUR) = 30,000
    expect(apr.debitNotes.taxableValue).toBe(10000);
    expect(apr.creditNotes.taxableValue).toBe(30000);
    expect(apr.creditNotes.cdnr.taxableValue).toBe(25000);
    expect(apr.creditNotes.cdnur.taxableValue).toBe(5000);

    // D = DN - CN = 10,000 - 30,000 = -20,000
    expect(apr.netNotes).toBe(-20000);
    // E = C + D = 200,000 + (-20,000) = 180,000
    expect(apr.netSales).toBe(180000);

    // Net Duty = Output Tax + DN Tax - CN Tax
    expect(apr.netDuty).toEqual({
      igst: 18900, // 18000 + 1800 - 900
      cgst: 6750,  // 9000 + 0 - 2250
      sgst: 6750,  // 9000 + 0 - 2250
      cess: 400,   // 500 + 0 - 100
      total: 32800,
    });

    // Unuploaded months remain null
    expect(res.months[1].grossSales).toBeNull();
    expect(res.months[1].netNotes).toBeNull();
  });

  it('handles DN > CN (positive D = DN - CN) in GSTR-1 JSON', () => {
    const gstr1Json = {
      gstin: '27AAAAA0000A1Z5',
      fp: '052025',
      b2b: [
        {
          ctin: '27BBBBB0000B1Z5',
          inv: [
            {
              idt: '10-05-2025',
              itms: [
                { num: 1, itm_det: { txval: 100000, iamt: 0, camt: 9000, samt: 9000, csamt: 0 } },
              ],
            },
          ],
        },
      ],
      b2cs: [
        { sply_ty: 'INTER', txval: 50000, iamt: 9000, camt: 0, samt: 0, csamt: 0 },
      ],
      cdnr: [
        {
          ctin: '27BBBBB0000B1Z5',
          nt: [
            {
              ntty: 'D',
              nt_dt: '18-05-2025',
              itms: [{ itm_det: { txval: 20000, iamt: 0, camt: 1800, samt: 1800, csamt: 0 } }],
            },
            {
              ntty: 'C',
              nt_dt: '20-05-2025',
              itms: [{ itm_det: { txval: 5000, iamt: 0, camt: 450, samt: 450, csamt: 0 } }],
            },
          ],
        },
      ],
      cdnur: [
        {
          ntty: 'D',
          nt_dt: '22-05-2025',
          itms: [{ itm_det: { txval: 4000, iamt: 720, camt: 0, samt: 0, csamt: 0 } }],
        },
      ],
    };

    const res = parseGstr1(
      Buffer.from(JSON.stringify(gstr1Json), 'utf8'),
      'GSTR1_052025.json'
    );

    expect(res.needsMapping).toBe(false);
    expect(res.fyStartYear).toBe(2025);

    const may = res.months[1];
    expect(may.month).toBe('May');
    expect(may.grossSales).toBe(150000);
    expect(may.debitNotes.taxableValue).toBe(24000);
    expect(may.creditNotes.taxableValue).toBe(5000);
    // D = 24,000 - 5,000 = +19,000
    expect(may.netNotes).toBe(19000);
    // E = 150,000 + 19,000 = 169,000
    expect(may.netSales).toBe(169000);
    expect(may.netDuty).toEqual({
      igst: 9720,   // 9000 + 720 - 0
      cgst: 10350,  // 9000 + 1800 - 450
      sgst: 10350,  // 9000 + 1800 - 450
      cess: 0,
      total: 30420,
    });
  });

  it('does not apply notes twice when source total is already net of notes', () => {
    const buffer = makeMultiSheetBuffer([
      {
        name: 'Summary',
        rows: [
          ['Month', 'Net Sales as per GSTR-1', 'IGST', 'CGST', 'SGST'],
          ['Jun-2025', 90000, 16200, 0, 0],
        ],
      },
      {
        name: 'cdnr',
        rows: [
          ['Month', 'Note Type', 'Taxable Value', 'IGST'],
          ['Jun-2025', 'C', 10000, 1800],
        ],
      },
    ]);

    const res = parseGstr1(buffer, 'gstr1_net_jun2025.xlsx');
    const jun = res.months[2];

    expect(jun.alreadyNetOfNotes).toBe(true);
    expect(jun.netNotes).toBe(-10000);
    // Net sales must stay 90,000 (not 80,000!) and grossSales is back-computed as 100,000
    expect(jun.netSales).toBe(90000);
    expect(jun.grossSales).toBe(100000);
    // Net duty must stay 16,200 (not 14,400!)
    expect(jun.netDuty.igst).toBe(16200);
    expect(jun.netDuty.total).toBe(16200);
  });

  it('returns needsMapping: true when required columns are missing and resolves when mapping is provided', () => {
    const buffer = makeMultiSheetBuffer([
      {
        name: 'b2b',
        rows: [
          ['Period', 'Custom_Amt_Col', 'IGST'],
          ['Jul-2025', 75000, 13500],
        ],
      },
    ]);

    const firstPass = parseGstr1(buffer, 'gstr1_custom.xlsx');
    expect(firstPass.needsMapping).toBe(true);
    expect(firstPass.sheetsNeedingMapping).toHaveLength(1);
    expect(firstPass.sheetsNeedingMapping[0].missingFields).toEqual([
      { field: 'taxableValue', required: true },
    ]);
    expect(firstPass.sheetsNeedingMapping[0].availableHeaders).toEqual([
      'Period',
      'Custom_Amt_Col',
      'IGST',
    ]);

    const secondPass = parseGstr1(buffer, 'gstr1_custom.xlsx', {
      mapping: {
        b2b: { taxableValue: 'Custom_Amt_Col' },
      },
    });
    expect(secondPass.needsMapping).toBe(false);
    expect(secondPass.months[3].month).toBe('Jul');
    expect(secondPass.months[3].grossSales).toBe(75000);
    expect(secondPass.months[3].netSales).toBe(75000);
    expect(secondPass.months[3].netDuty.igst).toBe(13500);
  });
});

describe('portalParser - GSTR-3B, GSTR-2A/2B, Ledgers & FY Merge', () => {
  it('parses GSTR-3B JSON Tables 3.1, 4, and 6.1 with separate tax heads', () => {
    const gstr3bJson = {
      gstin: '27AAAAA0000A1Z5',
      ret_period: '042025',
      sup_details: {
        osup_det: { txval: 200000, iamt: 18000, camt: 9000, samt: 9000, csamt: 500 },
        osup_zero: { txval: 50000, iamt: 0, camt: 0, samt: 0, csamt: 0 },
        osup_nil_exmp: { txval: 10000 },
        isup_rev: { txval: 20000, iamt: 3600, camt: 0, samt: 0, csamt: 0 },
        nongst_sup: { txval: 2000 },
      },
      itc_elg: {
        itc_avl: [
          { ty: 'IMPG', iamt: 10000, camt: 5000, samt: 5000, csamt: 200 },
        ],
        itc_rev: [
          { ty: 'RUL', iamt: 1000, camt: 500, samt: 500, csamt: 0 },
        ],
      },
      tx_pmt: {
        pdcash: [{ ipd: 5000, cpd: 2000, spd: 2000, cspd: 300 }],
        pditc: {
          i_pdi: 9000,
          i_pdc: 0,
          i_pds: 0,
          c_pdi: 4000,
          c_pdc: 2500,
          s_pdi: 4000,
          s_pds: 2500,
          cs_pdcs: 200,
        },
      },
    };

    const res = parseGstr3b(
      Buffer.from(JSON.stringify(gstr3bJson), 'utf8'),
      'GSTR3B_042025.json'
    );

    expect(res.needsMapping).toBe(false);
    expect(res.gstin).toBe('27AAAAA0000A1Z5');
    expect(res.fyStartYear).toBe(2025);

    const apr = res.months[0];
    expect(apr.salesGstr3b).toBe(250000);
    expect(apr.exemptAndInterest3b).toBe(12000);
    expect(apr.dutyGstr3b).toEqual({
      igst: 18000,
      cgst: 9000,
      sgst: 9000,
      cess: 500,
      total: 36500,
    });
    expect(apr.rcmGstr3b.igst).toBe(3600);
    expect(apr.itcGstr3b).toEqual({
      igst: 9000,
      cgst: 4500,
      sgst: 4500,
      cess: 200,
      total: 18200,
    });
    expect(apr.paidThroughCredit.total).toBe(22200);
    expect(apr.paidThroughCash.total).toBe(9300);
    expect(apr.taxGstr3b).toBe(31500);
  });

  it('parses GSTR-2B/2A and excludes Section 17(5) ineligible ITC', () => {
    const buffer = makeMultiSheetBuffer([
      {
        name: 'B2B',
        rows: [
          ['Month', 'ITC Availability', 'IGST', 'CGST', 'SGST', 'Cess'],
          ['Apr-2025', 'Yes', 12000, 4000, 4000, 100],
          ['Apr-2025', 'Ineligible - Sec 17(5)', 5000, 1000, 1000, 0],
        ],
      },
    ]);

    const res = parseGstr2a2b(buffer, 'GSTR2B_Apr2025.xlsx');
    expect(res.needsMapping).toBe(false);

    const apr = res.months[0];
    expect(apr.itcGstr2a2b).toEqual({
      igst: 12000,
      cgst: 4000,
      sgst: 4000,
      cess: 100,
      total: 20100,
    });
    expect(apr.ineligibleItc17_5).toEqual({
      igst: 5000,
      cgst: 1000,
      sgst: 1000,
      cess: 0,
      total: 7000,
    });
  });

  it('parses Electronic Credit Ledger (H40 opening credit) and Cash Ledger deposits', () => {
    const creditBuf = makeMultiSheetBuffer([
      {
        name: 'Credit Ledger',
        rows: [
          ['GSTIN: 27AAAAA0000A1Z5', null, null, null, null],
          ['Date', 'Description', 'IGST', 'CGST', 'SGST', 'Cess'],
          ['01/04/2025', 'Opening Balance', 15000, 5000, 5000, 0],
          ['15/04/2025', 'ITC Credited', 9000, 4500, 4500, 200],
        ],
      },
    ]);

    const creditRes = parseCreditLedger(creditBuf, 'electronic_credit_ledger_25-26.xlsx');
    expect(creditRes.needsMapping).toBe(false);
    expect(creditRes.openingCredit).toBe(25000);
    expect(creditRes.openingCreditHeads).toEqual({
      igst: 15000,
      cgst: 5000,
      sgst: 5000,
      cess: 0,
    });

    const cashBuf = makeMultiSheetBuffer([
      {
        name: 'Cash Ledger',
        rows: [
          ['Date', 'Dr/Cr', 'IGST', 'CGST', 'SGST', 'Cess'],
          ['18/04/2025', 'Cr', 5000, 2000, 2000, 300],
          ['20/04/2025', 'Dr', 5000, 2000, 2000, 300],
        ],
      },
    ]);

    const cashRes = parseCashLedger(cashBuf, 'electronic_cash_ledger_Apr2025.xlsx');
    expect(cashRes.needsMapping).toBe(false);
    expect(cashRes.months[0].cashLedgerDeposits).toEqual({
      igst: 5000,
      cgst: 2000,
      sgst: 2000,
      cess: 300,
      total: 9300,
    });
  });

  it('merges multiple files into one FY and flags duplicate months, missing months, GSTIN & FY mismatches', () => {
    const gstr1Apr1 = Buffer.from(
      JSON.stringify({
        gstin: '27AAAAA0000A1Z5',
        fp: '042025',
        b2cs: [{ txval: 100000, iamt: 18000, camt: 0, samt: 0, csamt: 0 }],
      }),
      'utf8'
    );
    // Duplicate Apr GSTR-1 with mismatched GSTIN
    const gstr1Apr2 = Buffer.from(
      JSON.stringify({
        gstin: '29BBBBB1111B1Z9',
        fp: '042025',
        b2cs: [{ txval: 10000, iamt: 1800, camt: 0, samt: 0, csamt: 0 }],
      }),
      'utf8'
    );
    // GSTR-3B for wrong FY (2024-25)
    const gstr3bWrongFy = Buffer.from(
      JSON.stringify({
        gstin: '27AAAAA0000A1Z5',
        ret_period: '042024',
        sup_details: { osup_det: { txval: 50000, iamt: 9000, camt: 0, samt: 0, csamt: 0 } },
      }),
      'utf8'
    );
    const creditBuf = makeMultiSheetBuffer([
      {
        name: 'Credit Ledger',
        rows: [
          ['Description', 'IGST', 'CGST', 'SGST', 'Cess'],
          ['Opening Balance', 10000, 2000, 2000, 0],
        ],
      },
    ]);

    const merged = mergePortalFiles(
      [
        { buffer: gstr1Apr1, fileName: 'GSTR1_Apr2025.json', fileType: 'GSTR-1' },
        { buffer: gstr1Apr2, fileName: 'GSTR1_Apr2025_dup.json', fileType: 'GSTR-1' },
        { buffer: gstr3bWrongFy, fileName: 'GSTR3B_Apr2024.json', fileType: '3B' },
        { buffer: creditBuf, fileName: 'credit_ledger.xlsx', fileType: 'credit ledger' },
      ],
      { fyStartYear: 2025, gstin: '27AAAAA0000A1Z5' }
    );

    // Valid against monthlySchema.js
    const validated = fyReconciliationSchema.parse(merged);
    expect(validated.months).toHaveLength(12);
    expect(validated.openingCredit.portal).toBe(14000);

    // Flags
    expect(merged.flags.duplicateMonths).toEqual([
      {
        fileType: 'GSTR-1',
        month: 'Apr',
        files: ['GSTR1_Apr2025.json', 'GSTR1_Apr2025_dup.json'],
      },
    ]);
    expect(merged.flags.missingMonths['GSTR-1']).toHaveLength(11);
    expect(merged.flags.missingMonths['GSTR-1']).not.toContain('Apr');
    expect(merged.flags.mismatchedGstinFiles).toEqual([
      {
        fileName: 'GSTR1_Apr2025_dup.json',
        fileType: 'GSTR-1',
        expectedGstin: '27AAAAA0000A1Z5',
        actualGstin: '29BBBBB1111B1Z9',
      },
    ]);
    expect(merged.flags.mismatchedFyFiles).toEqual([
      {
        fileName: 'GSTR3B_Apr2024.json',
        fileType: '3B',
        expectedFyStartYear: 2025,
        actualFyStartYear: 2024,
      },
    ]);
  });

  it('keeps GSTR-3B tax-head splits as null (not 0) when spreadsheet has only total columns', () => {
    const buf = makeMultiSheetBuffer([
      {
        name: 'GSTR3B_Summary',
        rows: [
          ['Month', 'Sales as per GSTR-3B', 'Duty as per GSTR-3B', 'Credit as per GSTR-3B', 'Paid Through Credit', 'Paid Through Cash'],
          ['Apr-2025', 100000, 18000, 5000, 5000, 13000],
        ],
      },
    ]);
    const res = parseGstr3b(buf, 'GSTR3B_Summary.xlsx');
    const apr = res.months[0];
    expect(apr.dutyGstr3b.total).toBe(18000);
    expect(apr.dutyGstr3b.igst).toBeNull();
    expect(apr.dutyGstr3b.cgst).toBeNull();
    expect(apr.itcGstr3b.total).toBe(5000);
    expect(apr.itcGstr3b.igst).toBeNull();
    expect(apr.paidThroughCash.total).toBe(13000);
    expect(apr.paidThroughCash.cgst).toBeNull();
  });
});
