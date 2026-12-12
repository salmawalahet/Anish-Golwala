import { describe, expect, it } from 'vitest';
import { createEmptyFyPayload } from '../schemas/monthlySchema.js';
import {
  STATUS_MATCHED,
  STATUS_MISMATCH,
  STATUS_NOT_AVAILABLE,
  compareValues,
  reconcileFy,
} from './reconcile.js';

describe('reconcile.js', () => {
  it('treats missing data as "not available", never as a matched zero', () => {
    expect(compareValues(null, 0)).toEqual({
      left: null,
      right: 0,
      diff: null,
      flagged: false,
      status: STATUS_NOT_AVAILABLE,
    });
    expect(compareValues(100, null)).toEqual({
      left: 100,
      right: null,
      diff: null,
      flagged: false,
      status: STATUS_NOT_AVAILABLE,
    });
    expect(compareValues(null, null)).toEqual({
      left: null,
      right: null,
      diff: null,
      flagged: false,
      status: STATUS_NOT_AVAILABLE,
    });
    // Real 0 vs 0 is matched
    expect(compareValues(0, 0)).toEqual({
      left: 0,
      right: 0,
      diff: 0,
      flagged: false,
      status: STATUS_MATCHED,
    });

    const empty = createEmptyFyPayload(2025);
    const res = reconcileFy(empty);
    expect(res.block1.rows[0].diffSales3bVsGstr1.status).toBe(STATUS_NOT_AVAILABLE);
    expect(res.block1.totals.diffSales3bVsGstr1.status).toBe(STATUS_NOT_AVAILABLE);
    expect(res.block4.opening.status).toBe(STATUS_NOT_AVAILABLE);
    expect(res.block4.closing.status).toBe(STATUS_NOT_AVAILABLE);
    expect(res.block5.totals.status).toBe(STATUS_NOT_AVAILABLE);
    expect(res.headWise.cashLedgerCheck.depositsVs3bCashH34.status).toBe(STATUS_NOT_AVAILABLE);
    expect(res.flaggedVariances).toHaveLength(0);
  });

  it('computes all 5 blocks using exact template formulas and flags |diff| > 1', () => {
    const payload = createEmptyFyPayload(2025);

    // Populate Apr (index 0) with a ±1 match and a >1 mismatch
    Object.assign(payload.months[0], {
      salesGstr3b: 180000,
      salesGstr1: 200000,
      netNotesGstr1: -20000, // E = 200000 + (-20000) = 180000 -> F = 0
      salesBooks: 179999.2,  // H = 180000 - 179999.2 = 0.8 (<= 1, matched)
      dutyGstr3b: 32400,
      dutyGstr1: 32400,
      dutyBooks: 32405,      // N = 32400 - 32405 = -5 (|diff| > 1, flagged!)
      itcGstr3b: 15000,
      itcGstr2a2b: 14000,    // D22 = 15000 - 14000 = 1000 (flagged!)
      itcBooks: 15000,       // D39 = 0 (matched)
      paidThroughCredit: 15000,
      paidThroughCash: 17400,
      paidThroughBankBooks: 17400,
      cashLedgerDeposits: 17400,
    });

    payload.openingCredit.portal = 10000;
    payload.openingCredit.books = 10000;

    payload.turnover.books = {
      sales: 180000,
      trading: 0,
      saleReturn: 0,
      rateDiff: 0,
      interestOnSales: 500, // B62 is 0 -> D62 = -500 -> D63 = -500 (flagged!)
    };

    const res = reconcileFy(payload);

    // Block 1
    const apr1 = res.block1.rows[0];
    expect(apr1.netSalesGstr1).toBe(180000);
    expect(apr1.diffSales3bVsGstr1.status).toBe(STATUS_MATCHED);
    expect(apr1.diffSalesGstr1VsBooks.diff).toBe(0.8);
    expect(apr1.diffSalesGstr1VsBooks.flagged).toBe(false);
    expect(apr1.diffDuty3bVsBooks.diff).toBe(-5);
    expect(apr1.diffDuty3bVsBooks.status).toBe(STATUS_MISMATCH);

    // Block 2 & 3
    expect(res.block2.rows[0].diffItc3bVs2a2b.diff).toBe(1000);
    expect(res.block2.rows[0].diffItc3bVs2a2b.flagged).toBe(true);
    expect(res.block3.rows[0].diffItc3bVsBooks.status).toBe(STATUS_MATCHED);

    // Block 4: H44 = 10000 + 15000 - 32400 + 17400 = 10000
    // J44 = 10000 + 15000 - 32405 + 17400 = 9995
    expect(res.block4.closing.left).toBe(10000);
    expect(res.block4.closing.right).toBe(9995);
    expect(res.block4.closing.diff).toBe(5);
    expect(res.block4.closing.flagged).toBe(true);

    // Block 5: B63 = 180000, C63 = 180500, D63 = -500
    expect(res.block5.totals.left).toBe(180000);
    expect(res.block5.totals.right).toBe(180500);
    expect(res.block5.totals.diff).toBe(-500);
    expect(res.block5.totals.flagged).toBe(true);
  });

  it('catches head-wise IGST/CGST/SGST/Cess mismatches and checks Cash Ledger vs H34 & J34', () => {
    const payload = createEmptyFyPayload(2025);

    // Total duty matches (18000 == 18000), but 3B paid IGST while GSTR-1 reported CGST+SGST
    Object.assign(payload.months[0], {
      dutyGstr3b: 18000,
      dutyGstr1: 18000,
      paidThroughCash: 5000,
      paidThroughBankBooks: 4800,
      cashLedgerDeposits: 5000,
      taxHeads: {
        ...payload.months[0].taxHeads,
        dutyGstr3b: { igst: 18000, cgst: 0, sgst: 0, cess: 0 },
        dutyGstr1: { igst: 0, cgst: 9000, sgst: 9000, cess: 0 },
        paidThroughCash: { igst: 5000, cgst: 0, sgst: 0, cess: 0 },
        paidThroughBankBooks: { igst: 4800, cgst: 0, sgst: 0, cess: 0 },
        cashLedgerDeposits: { igst: 5000, cgst: 0, sgst: 0, cess: 0 },
      },
    });

    const res = reconcileFy(payload);

    // Total duty in Block 1 looks matched
    expect(res.block1.rows[0].diffDuty3bVsGstr1.status).toBe(STATUS_MATCHED);

    // Head-wise check catches the IGST vs CGST+SGST swap!
    const headCheck = res.headWise.annual.duty3bVsGstr1;
    expect(headCheck.status).toBe(STATUS_MISMATCH);
    expect(headCheck.heads.igst.diff).toBe(18000);
    expect(headCheck.heads.cgst.diff).toBe(-9000);
    expect(headCheck.heads.sgst.diff).toBe(-9000);

    // Cash Ledger check: matches 3B Cash (H34 = 5000), mismatches Books Bank (J34 = 4800)
    expect(res.headWise.cashLedgerCheck.depositsVs3bCashH34.status).toBe(STATUS_MATCHED);
    expect(res.headWise.cashLedgerCheck.depositsVsBooksBankJ34.diff).toBe(200);
    expect(res.headWise.cashLedgerCheck.depositsVsBooksBankJ34.status).toBe(STATUS_MISMATCH);
  });
});
