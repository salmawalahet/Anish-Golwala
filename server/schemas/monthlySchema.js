import { z } from 'zod';

/**
 * Financial Year month order (April to March), matching rows 5-16, 22-33, and 39-50 on Sheet1.
 */
export const FY_MONTHS = [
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
];

export const fyMonthEnum = z.enum(FY_MONTHS);

/**
 * Nullable finite number:
 * - `null` means "not uploaded / not available yet"
 * - `0` means a real zero value from an uploaded source
 */
export const nullableAmount = z.number().finite().nullable().default(null);

/**
 * Tax-head breakdown for Section 5C (IGST / CGST / SGST / Cess).
 */
export const taxHeadSplitSchema = z.object({
  igst: nullableAmount,
  cgst: nullableAmount,
  sgst: nullableAmount,
  cess: nullableAmount,
});

const emptyTaxHeadSplit = () => ({
  igst: null,
  cgst: null,
  sgst: null,
  cess: null,
});

/**
 * Head-wise breakdown per month for Output Duty, ITC, Tax Paid, and Cash Ledger.
 */
export const monthlyTaxHeadsSchema = z.object({
  dutyGstr3b: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  dutyGstr1: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  dutyBooks: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  itcGstr3b: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  itcGstr2a2b: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  itcBooks: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  paidThroughCredit: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  paidThroughCash: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  paidThroughBankBooks: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  cashLedgerDeposits: taxHeadSplitSchema.default(emptyTaxHeadSplit),
});

/**
 * Single month input schema covering every input cell in Section 5 (Sec 1, Sec 2, Sec 3)
 * plus Section 5B (DN/CN) and Section 5C (IGST/CGST/SGST/Cess splits & Cash Ledger).
 */
export const monthlyDataSchema = z.object({
  month: fyMonthEnum,

  // Sec 1: Sales & Duty (Rows 5-16)
  salesGstr3b: nullableAmount,          // B5:B16
  salesGstr1: nullableAmount,           // C5:C16
  debitNotesGstr1: nullableAmount,      // GSTR-1 Debit Notes (positive)
  creditNotesGstr1: nullableAmount,     // GSTR-1 Credit Notes (positive magnitude)
  netNotesGstr1: nullableAmount,        // D5:D16 = DN - CN (signed; negative when CN > DN)
  salesBooks: nullableAmount,           // G5:G16
  dutyGstr3b: nullableAmount,           // J5:J16 (GSTR-3B Table 3.1a+b tax)
  dutyGstr1: nullableAmount,            // K5:K16 (GSTR-1 Output Tax + DN Tax - CN Tax)
  dutyBooks: nullableAmount,            // M5:M16

  // Sec 2: ITC & Tax (Rows 22-33)
  itcGstr3b: nullableAmount,            // B22:B33 (GSTR-3B Table 4A/4C Net ITC)
  itcGstr2a2b: nullableAmount,          // C22:C33 (GSTR-2A/2B excluding Sec 17(5) ineligible)
  paidThroughCredit: nullableAmount,    // G22:G33 (GSTR-3B Table 6.1)
  paidThroughCash: nullableAmount,      // H22:H33 (GSTR-3B Table 6.1)
  paidThroughBankBooks: nullableAmount, // J22:J33 (Books -> maps to J43 = J34)
  rcmGstr3b: nullableAmount,            // M22:M33 (GSTR-3B Table 3.1d)
  rcmBooks: nullableAmount,             // N22:N33
  taxGstr3b: nullableAmount,            // O22:O33
  taxBooks: nullableAmount,             // P22:P33

  // Sec 3: ITC 3B vs Books (Rows 39-50)
  itcBooks: nullableAmount,             // C39:C50

  // Sec 5C: Electronic Cash Ledger & IGST/CGST/SGST/Cess splits
  cashLedgerDeposits: nullableAmount,
  taxHeads: monthlyTaxHeadsSchema.default(() => ({
    dutyGstr3b: emptyTaxHeadSplit(),
    dutyGstr1: emptyTaxHeadSplit(),
    dutyBooks: emptyTaxHeadSplit(),
    itcGstr3b: emptyTaxHeadSplit(),
    itcGstr2a2b: emptyTaxHeadSplit(),
    itcBooks: emptyTaxHeadSplit(),
    paidThroughCredit: emptyTaxHeadSplit(),
    paidThroughCash: emptyTaxHeadSplit(),
    paidThroughBankBooks: emptyTaxHeadSplit(),
    cashLedgerDeposits: emptyTaxHeadSplit(),
  })),
});

/**
 * Sec 4: Annual Summary — Opening Credit (H40, J40) with optional head-wise split.
 */
export const openingCreditSchema = z.object({
  portal: nullableAmount, // H40: Opening Credit (As per Site / Electronic Credit Ledger)
  books: nullableAmount,  // J40: Opening Credit (As per Books)
  portalHeads: taxHeadSplitSchema.default(emptyTaxHeadSplit),
  booksHeads: taxHeadSplitSchema.default(emptyTaxHeadSplit),
});

/**
 * Sec 5: Turnover Breakup (B58:B62 for GST 3B, C58:C62 for Books).
 */
export const turnoverSchema = z.object({
  gst: z
    .object({
      taxableSales3b: nullableAmount,      // B58 (= B17 formula or override)
      trading: nullableAmount,             // B59 (typically 0, netted in 3B)
      saleReturn: nullableAmount,          // B60 (typically 0, netted in 3B)
      rateDiff: nullableAmount,            // B61 (typically 0, netted in 3B)
      exemptAndInterest3b: nullableAmount, // B62 (3B Table 3.1(c)/(e) Exempt/Interest)
    })
    .default(() => ({
      taxableSales3b: null,
      trading: null,
      saleReturn: null,
      rateDiff: null,
      exemptAndInterest3b: null,
    })),
  books: z
    .object({
      sales: nullableAmount,           // C58
      trading: nullableAmount,         // C59
      saleReturn: nullableAmount,      // C60
      rateDiff: nullableAmount,        // C61
      interestOnSales: nullableAmount, // C62
    })
    .default(() => ({
      sales: null,
      trading: null,
      saleReturn: null,
      rateDiff: null,
      interestOnSales: null,
    })),
});

/**
 * Full 12-month Financial Year Reconciliation payload schema.
 * Enforces exact 12-month Apr..Mar ordering.
 */
export const fyReconciliationSchema = z.object({
  fyStartYear: z.number().int().min(2017).max(2100), // P1 (e.g. 2025 for 2025-26)
  clientName: z.string().trim().min(1).nullable().default(null), // B1
  gstin: z.string().trim().min(1).nullable().default(null),
  months: z
    .array(monthlyDataSchema)
    .length(12, 'Exactly 12 months (Apr to Mar) are required')
    .superRefine((months, ctx) => {
      months.forEach((entry, idx) => {
        const expected = FY_MONTHS[idx];
        if (entry.month !== expected) {
          ctx.addIssue({
            code: z.ZodIssueCode.custom,
            path: [idx, 'month'],
            message: `Expected month '${expected}' at index ${idx}, received '${entry.month}'`,
          });
        }
      });
    }),
  openingCredit: openingCreditSchema.default(() => ({
    portal: null,
    books: null,
    portalHeads: emptyTaxHeadSplit(),
    booksHeads: emptyTaxHeadSplit(),
  })),
  turnover: turnoverSchema.default(() => ({
    gst: {
      taxableSales3b: null,
      trading: null,
      saleReturn: null,
      rateDiff: null,
      exemptAndInterest3b: null,
    },
    books: {
      sales: null,
      trading: null,
      saleReturn: null,
      rateDiff: null,
      interestOnSales: null,
    },
  })),
});

/**
 * Creates a clean, schema-valid 12-month FY payload with `null` for all unuploaded fields.
 */
export function createEmptyFyPayload(fyStartYear, { clientName = null, gstin = null } = {}) {
  return fyReconciliationSchema.parse({
    fyStartYear,
    clientName,
    gstin,
    months: FY_MONTHS.map((month) => ({ month })),
  });
}
