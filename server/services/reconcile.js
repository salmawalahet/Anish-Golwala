import { FY_MONTHS } from '../schemas/monthlySchema.js';

export const DEFAULT_TOLERANCE = 1;
export const STATUS_NOT_AVAILABLE = 'not available';
export const STATUS_MATCHED = 'matched';
export const STATUS_MISMATCH = 'mismatch';

const TAX_HEADS = ['igst', 'cgst', 'sgst', 'cess'];

export function round2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

/**
 * Pure comparison helper.
 * Missing data (`null` or `undefined` on either side) is NEVER treated as a matched zero;
 * it returns `status: 'not available'` and `diff: null`.
 */
export function compareValues(left, right, tolerance = DEFAULT_TOLERANCE) {
  if (
    left === null ||
    left === undefined ||
    right === null ||
    right === undefined ||
    !Number.isFinite(left) ||
    !Number.isFinite(right)
  ) {
    return {
      left: left ?? null,
      right: right ?? null,
      diff: null,
      flagged: false,
      status: STATUS_NOT_AVAILABLE,
    };
  }

  const diff = round2(left - right);
  const flagged = Math.abs(diff) > tolerance;
  return {
    left: round2(left),
    right: round2(right),
    diff,
    flagged,
    status: flagged ? STATUS_MISMATCH : STATUS_MATCHED,
  };
}

/**
 * Sums an array of nullable numbers. Returns `null` if every item is `null`/`undefined`.
 */
export function sumNullable(values) {
  let hasAny = false;
  let total = 0;
  for (const v of values) {
    if (v !== null && v !== undefined && Number.isFinite(v)) {
      hasAny = true;
      total += v;
    }
  }
  return hasAny ? round2(total) : null;
}

function addNullable(a, b) {
  if (a === null || a === undefined || b === null || b === undefined) return null;
  return round2(a + b);
}

function compareHeadSplits(leftHeads = {}, rightHeads = {}, tolerance = DEFAULT_TOLERANCE) {
  const result = {};
  let anyFlagged = false;
  let allNotAvailable = true;

  for (const head of TAX_HEADS) {
    const cmp = compareValues(leftHeads?.[head] ?? null, rightHeads?.[head] ?? null, tolerance);
    result[head] = cmp;
    if (cmp.status !== STATUS_NOT_AVAILABLE) allNotAvailable = false;
    if (cmp.flagged) anyFlagged = true;
  }

  return {
    heads: result,
    flagged: anyFlagged,
    status: allNotAvailable ? STATUS_NOT_AVAILABLE : anyFlagged ? STATUS_MISMATCH : STATUS_MATCHED,
  };
}

function sumHeadSplits(months, selector) {
  const out = {};
  for (const head of TAX_HEADS) {
    out[head] = sumNullable(months.map((m) => selector(m)?.[head] ?? null));
  }
  return out;
}

/**
 * Block 1: Sales & Duty (Sheet1 Rows 5-16 + Row 17 Total).
 * E = C + D, F = B - E, H = E - G, L = J - K, N = J - M.
 */
export function reconcileBlock1SalesAndDuty(months, tolerance = DEFAULT_TOLERANCE) {
  const rows = months.map((m) => {
    const salesGstr3b = m.salesGstr3b ?? null;      // B
    const salesGstr1 = m.salesGstr1 ?? null;        // C
    const netNotesGstr1 = m.netNotesGstr1 ?? null;  // D = DN - CN
    const netSalesGstr1 =                           // E = C + D
      salesGstr1 !== null && netNotesGstr1 !== null
        ? round2(salesGstr1 + netNotesGstr1)
        : salesGstr1;
    const salesBooks = m.salesBooks ?? null;        // G

    const dutyGstr3b = m.dutyGstr3b ?? null;        // J
    const dutyGstr1 = m.dutyGstr1 ?? null;          // K
    const dutyBooks = m.dutyBooks ?? null;          // M

    return {
      month: m.month,
      salesGstr3b,
      salesGstr1,
      netNotesGstr1,
      netSalesGstr1,
      diffSales3bVsGstr1: compareValues(salesGstr3b, netSalesGstr1, tolerance),     // F = B - E
      salesBooks,
      diffSalesGstr1VsBooks: compareValues(netSalesGstr1, salesBooks, tolerance),  // H = E - G
      dutyGstr3b,
      dutyGstr1,
      diffDuty3bVsGstr1: compareValues(dutyGstr3b, dutyGstr1, tolerance),          // L = J - K
      dutyBooks,
      diffDuty3bVsBooks: compareValues(dutyGstr3b, dutyBooks, tolerance),          // N = J - M
    };
  });

  const totals = {
    salesGstr3b: sumNullable(rows.map((r) => r.salesGstr3b)),
    salesGstr1: sumNullable(rows.map((r) => r.salesGstr1)),
    netNotesGstr1: sumNullable(rows.map((r) => r.netNotesGstr1)),
    netSalesGstr1: sumNullable(rows.map((r) => r.netSalesGstr1)),
    salesBooks: sumNullable(rows.map((r) => r.salesBooks)),
    dutyGstr3b: sumNullable(rows.map((r) => r.dutyGstr3b)),
    dutyGstr1: sumNullable(rows.map((r) => r.dutyGstr1)),
    dutyBooks: sumNullable(rows.map((r) => r.dutyBooks)),
  };

  totals.diffSales3bVsGstr1 = compareValues(totals.salesGstr3b, totals.netSalesGstr1, tolerance);
  totals.diffSalesGstr1VsBooks = compareValues(totals.netSalesGstr1, totals.salesBooks, tolerance);
  totals.diffDuty3bVsGstr1 = compareValues(totals.dutyGstr3b, totals.dutyGstr1, tolerance);
  totals.diffDuty3bVsBooks = compareValues(totals.dutyGstr3b, totals.dutyBooks, tolerance);

  return { rows, totals };
}

/**
 * Block 2: ITC & Tax (Sheet1 Rows 22-33 + Row 34 Total).
 * D = B - C (itcGstr3b - itcGstr2a2b).
 */
export function reconcileBlock2ItcAndTax(months, tolerance = DEFAULT_TOLERANCE) {
  const rows = months.map((m) => {
    const itcGstr3b = m.itcGstr3b ?? null;                        // B
    const itcGstr2a2b = m.itcGstr2a2b ?? null;                    // C
    const paidThroughCredit = m.paidThroughCredit ?? null;        // G
    const paidThroughCash = m.paidThroughCash ?? null;            // H
    const paidThroughBankBooks = m.paidThroughBankBooks ?? null;  // J
    const rcmGstr3b = m.rcmGstr3b ?? null;                        // M
    const rcmBooks = m.rcmBooks ?? null;                          // N
    const taxGstr3b = m.taxGstr3b ?? null;                        // O
    const taxBooks = m.taxBooks ?? null;                          // P

    return {
      month: m.month,
      itcGstr3b,
      itcGstr2a2b,
      diffItc3bVs2a2b: compareValues(itcGstr3b, itcGstr2a2b, tolerance), // D = B - C
      paidThroughCredit,
      paidThroughCash,
      paidThroughBankBooks,
      rcmGstr3b,
      rcmBooks,
      diffRcm3bVsBooks: compareValues(rcmGstr3b, rcmBooks, tolerance),
      taxGstr3b,
      taxBooks,
      diffTax3bVsBooks: compareValues(taxGstr3b, taxBooks, tolerance),
    };
  });

  const totals = {
    itcGstr3b: sumNullable(rows.map((r) => r.itcGstr3b)),                         // B34
    itcGstr2a2b: sumNullable(rows.map((r) => r.itcGstr2a2b)),                     // C34
    paidThroughCredit: sumNullable(rows.map((r) => r.paidThroughCredit)),         // G34
    paidThroughCash: sumNullable(rows.map((r) => r.paidThroughCash)),             // H34
    paidThroughBankBooks: sumNullable(rows.map((r) => r.paidThroughBankBooks)),   // J34
    rcmGstr3b: sumNullable(rows.map((r) => r.rcmGstr3b)),                         // M34
    rcmBooks: sumNullable(rows.map((r) => r.rcmBooks)),                           // N34
    taxGstr3b: sumNullable(rows.map((r) => r.taxGstr3b)),                         // O34
    taxBooks: sumNullable(rows.map((r) => r.taxBooks)),                           // P34
  };

  totals.diffItc3bVs2a2b = compareValues(totals.itcGstr3b, totals.itcGstr2a2b, tolerance);
  totals.diffRcm3bVsBooks = compareValues(totals.rcmGstr3b, totals.rcmBooks, tolerance);
  totals.diffTax3bVsBooks = compareValues(totals.taxGstr3b, totals.taxBooks, tolerance);

  return { rows, totals };
}

/**
 * Block 3: ITC 3B vs Books (Sheet1 Rows 39-50 + Row 51 Total).
 * B39:B50 = B22:B33, D = B - C.
 */
export function reconcileBlock3ItcBooks(months, tolerance = DEFAULT_TOLERANCE) {
  const rows = months.map((m) => {
    const itcGstr3b = m.itcGstr3b ?? null; // B39:B50 = B22:B33
    const itcBooks = m.itcBooks ?? null;   // C39:C50
    return {
      month: m.month,
      itcGstr3b,
      itcBooks,
      diffItc3bVsBooks: compareValues(itcGstr3b, itcBooks, tolerance), // D = B - C
    };
  });

  const totals = {
    itcGstr3b: sumNullable(rows.map((r) => r.itcGstr3b)), // B51
    itcBooks: sumNullable(rows.map((r) => r.itcBooks)),   // C51
  };
  totals.diffItc3bVsBooks = compareValues(totals.itcGstr3b, totals.itcBooks, tolerance); // D51

  return { rows, totals };
}

/**
 * Block 4: Annual Summary (Sheet1 Rows 40-44, cols G-M).
 * Opening (H40/J40), Total Credit (B34/C51), Output Duty (J17/M17),
 * Cash/Bank (H34/J34), Closing = Opening + Credit - Duty + Cash.
 */
export function reconcileBlock4AnnualSummary(
  openingCredit = {},
  block1Totals,
  block2Totals,
  block3Totals,
  tolerance = DEFAULT_TOLERANCE
) {
  const portalOpening = openingCredit?.portal ?? null; // H40
  const booksOpening = openingCredit?.books ?? null;   // J40

  const portalCredit = block2Totals.itcGstr3b;         // H41 = B34
  const booksCredit = block3Totals.itcBooks;           // J41 = C51

  const portalDuty = block1Totals.dutyGstr3b;          // H42 = J17
  const booksDuty = block1Totals.dutyBooks;            // J42 = M17

  const portalCash = block2Totals.paidThroughCash;     // H43 = H34
  const booksCash = block2Totals.paidThroughBankBooks; // J43 = J34

  const computeClosing = (op, cr, du, ca) => {
    if ([op, cr, du, ca].some((v) => v === null || v === undefined)) return null;
    return round2(op + cr - du + ca);
  };

  const portalClosing = computeClosing(portalOpening, portalCredit, portalDuty, portalCash); // H44
  const booksClosing = computeClosing(booksOpening, booksCredit, booksDuty, booksCash);     // J44

  return {
    opening: compareValues(portalOpening, booksOpening, tolerance), // K40 = H40 - J40
    credit: compareValues(portalCredit, booksCredit, tolerance),    // K41 = H41 - J41
    duty: compareValues(portalDuty, booksDuty, tolerance),          // K42 = H42 - J42
    cash: compareValues(portalCash, booksCash, tolerance),          // K43 = H43 - J43
    closing: compareValues(portalClosing, booksClosing, tolerance), // K44 = H44 - J44
  };
}

/**
 * Block 5: Turnover Breakup (Sheet1 Rows 58-62 + Row 63 Total).
 * B58 = B17 (or gst.taxableSales3b), B59:B61 = 0 when GST 3B is uploaded, B62 = exemptAndInterest3b.
 */
export function reconcileBlock5Turnover(turnover = {}, block1Totals, tolerance = DEFAULT_TOLERANCE) {
  const gst = turnover?.gst || {};
  const books = turnover?.books || {};

  const b17 = block1Totals.salesGstr3b;
  const gstSales = gst.taxableSales3b ?? b17 ?? null;
  const hasGst = gstSales !== null;

  const rows = [
    {
      key: 'sales',
      label: 'SALES',
      gst: gstSales,                                       // B58 = B17
      books: books.sales ?? null,                          // C58
    },
    {
      key: 'trading',
      label: 'TRADING',
      gst: gst.trading ?? (hasGst ? 0 : null),             // B59
      books: books.trading ?? null,                        // C59
    },
    {
      key: 'saleReturn',
      label: 'SALE RETURN',
      gst: gst.saleReturn ?? (hasGst ? 0 : null),          // B60
      books: books.saleReturn ?? null,                     // C60
    },
    {
      key: 'rateDiff',
      label: 'RATE DIFF',
      gst: gst.rateDiff ?? (hasGst ? 0 : null),            // B61
      books: books.rateDiff ?? null,                       // C61
    },
    {
      key: 'interestOnSales',
      label: 'INTEREST ON SALES',
      gst: gst.exemptAndInterest3b ?? (hasGst ? 0 : null), // B62
      books: books.interestOnSales ?? null,                // C62
    },
  ].map((row) => ({
    ...row,
    ...compareValues(row.gst, row.books, tolerance),
  }));

  const gstTotal = sumNullable(rows.map((r) => r.gst));     // B63 = SUM(B58:B62)
  const booksTotal = sumNullable(rows.map((r) => r.books)); // C63 = SUM(C58:C62)

  return {
    rows,
    totals: compareValues(gstTotal, booksTotal, tolerance), // D63 = B63 - C63
  };
}

/**
 * Section 5C: Head-wise IGST/CGST/SGST/Cess check + Electronic Cash Ledger cross-check
 * against Books Bank (J34) and 3B Cash Utilized (H34).
 */
export function reconcileHeadWiseAndCashLedger(months, tolerance = DEFAULT_TOLERANCE) {
  const monthly = months.map((m) => {
    const th = m.taxHeads || {};
    return {
      month: m.month,
      duty3bVsGstr1: compareHeadSplits(th.dutyGstr3b, th.dutyGstr1, tolerance),
      duty3bVsBooks: compareHeadSplits(th.dutyGstr3b, th.dutyBooks, tolerance),
      itc3bVs2a2b: compareHeadSplits(th.itcGstr3b, th.itcGstr2a2b, tolerance),
      itc3bVsBooks: compareHeadSplits(th.itcGstr3b, th.itcBooks, tolerance),
      cashLedgerVs3bCash: compareHeadSplits(th.cashLedgerDeposits, th.paidThroughCash, tolerance),
      cashLedgerVsBooksBank: compareHeadSplits(th.cashLedgerDeposits, th.paidThroughBankBooks, tolerance),
    };
  });

  const annualHeads = {
    dutyGstr3b: sumHeadSplits(months, (m) => m.taxHeads?.dutyGstr3b),
    dutyGstr1: sumHeadSplits(months, (m) => m.taxHeads?.dutyGstr1),
    dutyBooks: sumHeadSplits(months, (m) => m.taxHeads?.dutyBooks),
    itcGstr3b: sumHeadSplits(months, (m) => m.taxHeads?.itcGstr3b),
    itcGstr2a2b: sumHeadSplits(months, (m) => m.taxHeads?.itcGstr2a2b),
    itcBooks: sumHeadSplits(months, (m) => m.taxHeads?.itcBooks),
    paidThroughCash: sumHeadSplits(months, (m) => m.taxHeads?.paidThroughCash),
    paidThroughBankBooks: sumHeadSplits(months, (m) => m.taxHeads?.paidThroughBankBooks),
    cashLedgerDeposits: sumHeadSplits(months, (m) => m.taxHeads?.cashLedgerDeposits),
  };

  const totalCashLedgerDeposits = sumNullable(months.map((m) => m.cashLedgerDeposits ?? null));
  const total3bCashUsed = sumNullable(months.map((m) => m.paidThroughCash ?? null));      // H34
  const totalBooksBank = sumNullable(months.map((m) => m.paidThroughBankBooks ?? null));  // J34

  return {
    monthly,
    annual: {
      duty3bVsGstr1: compareHeadSplits(annualHeads.dutyGstr3b, annualHeads.dutyGstr1, tolerance),
      duty3bVsBooks: compareHeadSplits(annualHeads.dutyGstr3b, annualHeads.dutyBooks, tolerance),
      itc3bVs2a2b: compareHeadSplits(annualHeads.itcGstr3b, annualHeads.itcGstr2a2b, tolerance),
      itc3bVsBooks: compareHeadSplits(annualHeads.itcGstr3b, annualHeads.itcBooks, tolerance),
    },
    cashLedgerCheck: {
      totalCashLedgerDeposits,
      total3bCashUsed,
      totalBooksBank,
      depositsVs3bCashH34: compareValues(totalCashLedgerDeposits, total3bCashUsed, tolerance),
      depositsVsBooksBankJ34: compareValues(totalCashLedgerDeposits, totalBooksBank, tolerance),
      headsDepositsVs3bCash: compareHeadSplits(
        annualHeads.cashLedgerDeposits,
        annualHeads.paidThroughCash,
        tolerance
      ),
      headsDepositsVsBooksBank: compareHeadSplits(
        annualHeads.cashLedgerDeposits,
        annualHeads.paidThroughBankBooks,
        tolerance
      ),
    },
  };
}

/**
 * Pure entry point: runs all 5 reconciliation blocks, head-wise IGST/CGST/SGST/Cess checks,
 * and Cash Ledger vs Books Bank (J34) & 3B Cash (H34) cross-checks.
 */
export function reconcileFy(fyPayload, { tolerance = DEFAULT_TOLERANCE } = {}) {
  const months = fyPayload?.months || [];
  if (months.length !== 12) {
    throw new Error(`Expected 12 months (Apr..Mar), received ${months.length}`);
  }

  const block1 = reconcileBlock1SalesAndDuty(months, tolerance);
  const block2 = reconcileBlock2ItcAndTax(months, tolerance);
  const block3 = reconcileBlock3ItcBooks(months, tolerance);
  const block4 = reconcileBlock4AnnualSummary(
    fyPayload.openingCredit,
    block1.totals,
    block2.totals,
    block3.totals,
    tolerance
  );
  const block5 = reconcileBlock5Turnover(fyPayload.turnover, block1.totals, tolerance);
  const headWise = reconcileHeadWiseAndCashLedger(months, tolerance);

  // Collect all flagged variances (|diff| > tolerance)
  const flaggedVariances = [];
  for (const r of block1.rows) {
    if (r.diffSales3bVsGstr1.flagged) flaggedVariances.push({ block: 1, month: r.month, check: 'Sales 3B vs GSTR-1', ...r.diffSales3bVsGstr1 });
    if (r.diffSalesGstr1VsBooks.flagged) flaggedVariances.push({ block: 1, month: r.month, check: 'Sales GSTR-1 vs Books', ...r.diffSalesGstr1VsBooks });
    if (r.diffDuty3bVsGstr1.flagged) flaggedVariances.push({ block: 1, month: r.month, check: 'Duty 3B vs GSTR-1', ...r.diffDuty3bVsGstr1 });
    if (r.diffDuty3bVsBooks.flagged) flaggedVariances.push({ block: 1, month: r.month, check: 'Duty 3B vs Books', ...r.diffDuty3bVsBooks });
  }
  for (const r of block2.rows) {
    if (r.diffItc3bVs2a2b.flagged) flaggedVariances.push({ block: 2, month: r.month, check: 'ITC 3B vs 2A/2B', ...r.diffItc3bVs2a2b });
  }
  for (const r of block3.rows) {
    if (r.diffItc3bVsBooks.flagged) flaggedVariances.push({ block: 3, month: r.month, check: 'ITC 3B vs Books', ...r.diffItc3bVsBooks });
  }
  for (const [key, label] of [
    ['opening', 'Opening Credit (H40 vs J40)'],
    ['credit', 'Total Credit (H41 vs J41)'],
    ['duty', 'Total Duty (H42 vs J42)'],
    ['cash', 'Total Cash/Bank (H43 vs J43)'],
    ['closing', 'Closing Credit (H44 vs J44)'],
  ]) {
    if (block4[key].flagged) flaggedVariances.push({ block: 4, month: 'Annual', check: label, ...block4[key] });
  }
  if (block5.totals.flagged) {
    flaggedVariances.push({ block: 5, month: 'Annual', check: 'Turnover Total (B63 vs C63)', ...block5.totals });
  }
  if (headWise.cashLedgerCheck.depositsVs3bCashH34.flagged) {
    flaggedVariances.push({ block: '5C', month: 'Annual', check: 'Cash Ledger Deposits vs 3B Cash (H34)', ...headWise.cashLedgerCheck.depositsVs3bCashH34 });
  }
  if (headWise.cashLedgerCheck.depositsVsBooksBankJ34.flagged) {
    flaggedVariances.push({ block: '5C', month: 'Annual', check: 'Cash Ledger Deposits vs Books Bank (J34)', ...headWise.cashLedgerCheck.depositsVsBooksBankJ34 });
  }

  return {
    fyStartYear: fyPayload.fyStartYear ?? null,
    gstin: fyPayload.gstin ?? null,
    tolerance,
    block1,
    block2,
    block3,
    block4,
    block5,
    headWise,
    flaggedVariances,
  };
}
