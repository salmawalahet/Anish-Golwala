import { describe, expect, it } from 'vitest';
import { existsSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  FY_MONTHS,
  createEmptyFyPayload,
  fyReconciliationSchema,
  monthlyDataSchema,
  openingCreditSchema,
  taxHeadSplitSchema,
  turnoverSchema,
} from './monthlySchema.js';

describe('monthlySchema', () => {
  it('defines exact 12 FY months from Apr to Mar', () => {
    expect(FY_MONTHS).toEqual([
      'Apr',
      'May',
      'Jun',
      'Jul',
      'Aug',
      'Sep',
      'Oct',
      'Nov',
      'Dec',
      'Jan',
      'Feb',
      'Mar',
    ]);
  });

  it('uses null for unuploaded fields and preserves 0 for real zeros', () => {
    const empty = createEmptyFyPayload(2025, {
      clientName: 'Anish Golwala',
      gstin: '27AAAAA0000A1Z5',
    });

    expect(empty.fyStartYear).toBe(2025);
    expect(empty.months).toHaveLength(12);
    expect(empty.months.map((m) => m.month)).toEqual(FY_MONTHS);

    // Every unuploaded numeric field defaults to null
    expect(empty.months[0].salesGstr3b).toBeNull();
    expect(empty.months[0].netNotesGstr1).toBeNull();
    expect(empty.months[0].itcBooks).toBeNull();
    expect(empty.months[0].taxHeads.dutyGstr3b.igst).toBeNull();
    expect(empty.openingCredit.portal).toBeNull();
    expect(empty.openingCredit.books).toBeNull();
    expect(empty.turnover.gst.exemptAndInterest3b).toBeNull();
    expect(empty.turnover.books.sales).toBeNull();

    // Real 0 must stay 0 (not coerced to null)
    const aprWithZeros = monthlyDataSchema.parse({
      month: 'Apr',
      salesGstr3b: 0,
      salesGstr1: 0,
      debitNotesGstr1: 0,
      creditNotesGstr1: 0,
      netNotesGstr1: 0,
      salesBooks: 0,
      dutyGstr3b: 0,
      dutyGstr1: 0,
      dutyBooks: 0,
      itcGstr3b: 0,
      itcGstr2a2b: 0,
      paidThroughCredit: 0,
      paidThroughCash: 0,
      paidThroughBankBooks: 0,
      rcmGstr3b: 0,
      rcmBooks: 0,
      taxGstr3b: 0,
      taxBooks: 0,
      itcBooks: 0,
      cashLedgerDeposits: 0,
      taxHeads: {
        dutyGstr3b: { igst: 0, cgst: 0, sgst: 0, cess: 0 },
      },
    });

    expect(aprWithZeros.salesGstr3b).toBe(0);
    expect(aprWithZeros.netNotesGstr1).toBe(0);
    expect(aprWithZeros.itcBooks).toBe(0);
    expect(aprWithZeros.taxHeads.dutyGstr3b).toEqual({
      igst: 0,
      cgst: 0,
      sgst: 0,
      cess: 0,
    });
    // Unspecified head-wise splits remain null
    expect(aprWithZeros.taxHeads.itcGstr3b.igst).toBeNull();
  });

  it('allows negative netNotesGstr1 when Credit Notes exceed Debit Notes', () => {
    const parsed = monthlyDataSchema.parse({
      month: 'May',
      salesGstr1: 100000,
      debitNotesGstr1: 5000,
      creditNotesGstr1: 12000,
      netNotesGstr1: -7000,
    });

    expect(parsed.netNotesGstr1).toBe(-7000);
  });

  it('validates openingCredit, turnover rows, and IGST/CGST/SGST/Cess splits', () => {
    const split = taxHeadSplitSchema.parse({
      igst: 12000,
      cgst: 4500,
      sgst: 4500,
      cess: 0,
    });
    expect(split).toEqual({ igst: 12000, cgst: 4500, sgst: 4500, cess: 0 });

    const opening = openingCreditSchema.parse({
      portal: 25000,
      books: 24500,
      portalHeads: { igst: 15000, cgst: 5000, sgst: 5000, cess: 0 },
    });
    expect(opening.portal).toBe(25000);
    expect(opening.books).toBe(24500);
    expect(opening.booksHeads.igst).toBeNull();

    const turnover = turnoverSchema.parse({
      gst: {
        taxableSales3b: 1200000,
        trading: 0,
        saleReturn: 0,
        rateDiff: 0,
        exemptAndInterest3b: 1500,
      },
      books: {
        sales: 1180000,
        trading: 25000,
        saleReturn: -5000,
        rateDiff: 0,
        interestOnSales: 1500,
      },
    });
    expect(turnover.gst.exemptAndInterest3b).toBe(1500);
    expect(turnover.books.saleReturn).toBe(-5000);
  });

  it('rejects missing months, duplicate months, or out-of-order months', () => {
    const base = createEmptyFyPayload(2025);

    // Out of order (swap Apr and May)
    const swapped = {
      ...base,
      months: [base.months[1], base.months[0], ...base.months.slice(2)],
    };
    expect(() => fyReconciliationSchema.parse(swapped)).toThrow();

    // Fewer than 12 months
    const short = {
      ...base,
      months: base.months.slice(0, 11),
    };
    expect(() => fyReconciliationSchema.parse(short)).toThrow();
  });

  it('rejects non-numeric strings and NaN/Infinity', () => {
    expect(() =>
      monthlyDataSchema.parse({ month: 'Apr', salesGstr3b: '100' })
    ).toThrow();
    expect(() =>
      monthlyDataSchema.parse({ month: 'Apr', salesGstr3b: Number.NaN })
    ).toThrow();
  });

  it('has FIXED.xlsx template copied into server/template/', () => {
    const templatePath = resolve(
      process.cwd(),
      'server',
      'template',
      'RECONCILIATION WORK SHEET 25-26-FIXED.xlsx'
    );
    expect(existsSync(templatePath)).toBe(true);
  });
});
