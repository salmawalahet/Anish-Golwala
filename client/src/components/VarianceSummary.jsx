import { useState } from 'react';

function fmt(val) {
  if (val === null || val === undefined) return 'Not available';
  return Number(val).toLocaleString('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function StatusBadge({ cmp }) {
  if (!cmp || cmp.status === 'not available') {
    return (
      <span className="inline-flex rounded-full bg-slate-100 px-2 py-0.5 text-xs font-medium text-slate-500">
        Not available
      </span>
    );
  }
  if (cmp.flagged) {
    return (
      <span className="inline-flex rounded-full bg-red-100 px-2 py-0.5 text-xs font-semibold text-red-800">
        {fmt(cmp.diff)}
      </span>
    );
  }
  return (
    <span className="inline-flex rounded-full bg-emerald-100 px-2 py-0.5 text-xs font-medium text-emerald-800">
      {cmp.diff === 0 ? 'Matched' : fmt(cmp.diff)}
    </span>
  );
}

export default function VarianceSummary({ summary, flags }) {
  const [activeTab, setActiveTab] = useState('blocks');
  if (!summary) return null;

  const { block1, block2, block3, block4, block5, headWise, flaggedVariances = [] } = summary;
  const hasFlags =
    flags?.duplicateFiles?.length > 0 ||
    flags?.duplicateMonths?.length > 0 ||
    Object.keys(flags?.missingMonths || {}).length > 0 ||
    flags?.mismatchedGstinFiles?.length > 0 ||
    flags?.mismatchedFyFiles?.length > 0;

  return (
    <section className="rounded-xl bg-white border border-slate-200 shadow-sm p-6 space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">
            2. Reconciliation &amp; Variance Summary
          </h2>
          <p className="text-sm text-slate-600">
            Differences greater than ±₹1 are highlighted in red. Missing months or unuploaded files show as &ldquo;Not available&rdquo;.
          </p>
        </div>

        <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-1">
          <button
            type="button"
            onClick={() => setActiveTab('blocks')}
            className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors ${
              activeTab === 'blocks'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            All 5 Blocks
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('headwise')}
            className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors ${
              activeTab === 'headwise'
                ? 'bg-white text-slate-900 shadow-sm'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Head-Wise (IGST / CGST / SGST / Cess)
          </button>
        </div>
      </div>

      {/* Consistency Flags */}
      {hasFlags && (
        <div className="rounded-lg border border-amber-200 bg-amber-50 p-4 text-xs text-amber-900 space-y-1.5">
          <div className="font-semibold text-sm">File &amp; Period Alerts</div>
          {flags.duplicateFiles?.map((name, i) => (
            <div key={`dupfile-${i}`}>
              • Duplicate file uploaded: <strong>{name}</strong>.
            </div>
          ))}
          {flags.mismatchedGstinFiles?.map((f, i) => (
            <div key={`gstin-${i}`}>
              • <strong>{f.fileName}</strong> has GSTIN <code>{f.actualGstin}</code>, expected <code>{f.expectedGstin}</code>.
            </div>
          ))}
          {flags.mismatchedFyFiles?.map((f, i) => (
            <div key={`fy-${i}`}>
              • <strong>{f.fileName}</strong> belongs to FY {f.actualFyStartYear}-{(f.actualFyStartYear + 1) % 100}, expected FY {f.expectedFyStartYear}-{(f.expectedFyStartYear + 1) % 100}.
            </div>
          ))}
          {flags.duplicateMonths?.map((d, i) => (
            <div key={`dup-${i}`}>
              • Duplicate <strong>{d.fileType}</strong> found for <strong>{d.month}</strong>: {d.files.join(', ')}.
            </div>
          ))}
          {Object.entries(flags.missingMonths || {}).map(([type, months]) => (
            <div key={`miss-${type}`}>
              • Missing months for <strong>{type}</strong>: {months.join(', ')}.
            </div>
          ))}
        </div>
      )}

      {/* KPI Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="rounded-lg border border-slate-200 p-4">
          <div className="text-xs text-slate-500">Flagged Variances (&gt; ₹1)</div>
          <div className={`mt-1 text-2xl font-bold ${flaggedVariances.length > 0 ? 'text-red-600' : 'text-emerald-600'}`}>
            {flaggedVariances.length}
          </div>
        </div>
        <div className="rounded-lg border border-slate-200 p-4">
          <div className="text-xs text-slate-500">Net Sales (GSTR-1 vs Books)</div>
          <div className="mt-1">
            <StatusBadge cmp={block1.totals.diffSalesGstr1VsBooks} />
          </div>
        </div>
        <div className="rounded-lg border border-slate-200 p-4">
          <div className="text-xs text-slate-500">ITC (3B vs 2A/2B)</div>
          <div className="mt-1">
            <StatusBadge cmp={block2.totals.diffItc3bVs2a2b} />
          </div>
        </div>
        <div className="rounded-lg border border-slate-200 p-4">
          <div className="text-xs text-slate-500">Closing Credit (Site vs Books)</div>
          <div className="mt-1">
            <StatusBadge cmp={block4.closing} />
          </div>
        </div>
      </div>

      {activeTab === 'blocks' ? (
        <div className="space-y-6">
          {/* Block 1: Sales & Duty */}
          <div className="space-y-2">
            <h3 className="text-sm font-semibold text-slate-800">
              Block 1: Sales &amp; Output Duty (3B vs GSTR-1 vs Books)
            </h3>
            <div className="overflow-x-auto rounded-lg border border-slate-200">
              <table className="min-w-full divide-y divide-slate-200 text-xs">
                <thead className="bg-slate-50 text-slate-600 font-semibold">
                  <tr>
                    <th className="px-3 py-2 text-left">Month</th>
                    <th className="px-3 py-2 text-right">3B Sales</th>
                    <th className="px-3 py-2 text-right">GSTR-1 Net Sales</th>
                    <th className="px-3 py-2 text-center">3B vs 1 Diff</th>
                    <th className="px-3 py-2 text-right">Books Sales</th>
                    <th className="px-3 py-2 text-center">1 vs Books Diff</th>
                    <th className="px-3 py-2 text-center">Duty 3B vs 1</th>
                    <th className="px-3 py-2 text-center">Duty 3B vs Books</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {block1.rows.map((r) => (
                    <tr key={r.month}>
                      <td className="px-3 py-2 font-medium text-slate-800">{r.month}</td>
                      <td className="px-3 py-2 text-right">{fmt(r.salesGstr3b)}</td>
                      <td className="px-3 py-2 text-right">{fmt(r.netSalesGstr1)}</td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={r.diffSales3bVsGstr1} /></td>
                      <td className="px-3 py-2 text-right">{fmt(r.salesBooks)}</td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={r.diffSalesGstr1VsBooks} /></td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={r.diffDuty3bVsGstr1} /></td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={r.diffDuty3bVsBooks} /></td>
                    </tr>
                  ))}
                </tbody>
                <tfoot className="bg-slate-50 font-semibold">
                  <tr>
                    <td className="px-3 py-2">Total</td>
                    <td className="px-3 py-2 text-right">{fmt(block1.totals.salesGstr3b)}</td>
                    <td className="px-3 py-2 text-right">{fmt(block1.totals.netSalesGstr1)}</td>
                    <td className="px-3 py-2 text-center"><StatusBadge cmp={block1.totals.diffSales3bVsGstr1} /></td>
                    <td className="px-3 py-2 text-right">{fmt(block1.totals.salesBooks)}</td>
                    <td className="px-3 py-2 text-center"><StatusBadge cmp={block1.totals.diffSalesGstr1VsBooks} /></td>
                    <td className="px-3 py-2 text-center"><StatusBadge cmp={block1.totals.diffDuty3bVsGstr1} /></td>
                    <td className="px-3 py-2 text-center"><StatusBadge cmp={block1.totals.diffDuty3bVsBooks} /></td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>

          {/* Block 2 & 3: ITC Summary */}
          <div className="space-y-2">
            <h3 className="text-sm font-semibold text-slate-800">
              Blocks 2 &amp; 3: ITC Reconciliation (3B vs 2A/2B vs Books)
            </h3>
            <div className="overflow-x-auto rounded-lg border border-slate-200">
              <table className="min-w-full divide-y divide-slate-200 text-xs">
                <thead className="bg-slate-50 text-slate-600 font-semibold">
                  <tr>
                    <th className="px-3 py-2 text-left">Month</th>
                    <th className="px-3 py-2 text-right">ITC 3B</th>
                    <th className="px-3 py-2 text-right">ITC 2A/2B</th>
                    <th className="px-3 py-2 text-center">3B vs 2A/2B</th>
                    <th className="px-3 py-2 text-right">ITC Books</th>
                    <th className="px-3 py-2 text-center">3B vs Books</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {block2.rows.map((r, i) => (
                    <tr key={r.month}>
                      <td className="px-3 py-2 font-medium text-slate-800">{r.month}</td>
                      <td className="px-3 py-2 text-right">{fmt(r.itcGstr3b)}</td>
                      <td className="px-3 py-2 text-right">{fmt(r.itcGstr2a2b)}</td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={r.diffItc3bVs2a2b} /></td>
                      <td className="px-3 py-2 text-right">{fmt(block3.rows[i].itcBooks)}</td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={block3.rows[i].diffItc3bVsBooks} /></td>
                    </tr>
                  ))}
                </tbody>
                <tfoot className="bg-slate-50 font-semibold">
                  <tr>
                    <td className="px-3 py-2">Total</td>
                    <td className="px-3 py-2 text-right">{fmt(block2.totals.itcGstr3b)}</td>
                    <td className="px-3 py-2 text-right">{fmt(block2.totals.itcGstr2a2b)}</td>
                    <td className="px-3 py-2 text-center"><StatusBadge cmp={block2.totals.diffItc3bVs2a2b} /></td>
                    <td className="px-3 py-2 text-right">{fmt(block3.totals.itcBooks)}</td>
                    <td className="px-3 py-2 text-center"><StatusBadge cmp={block3.totals.diffItc3bVsBooks} /></td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>

          {/* Block 4 & 5 side by side */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            <div className="space-y-2">
              <h3 className="text-sm font-semibold text-slate-800">
                Block 4: Annual Credit Summary
              </h3>
              <div className="overflow-x-auto rounded-lg border border-slate-200">
                <table className="min-w-full divide-y divide-slate-200 text-xs">
                  <thead className="bg-slate-50 text-slate-600 font-semibold">
                    <tr>
                      <th className="px-3 py-2 text-left">Item</th>
                      <th className="px-3 py-2 text-right">As per Site</th>
                      <th className="px-3 py-2 text-right">As per Books</th>
                      <th className="px-3 py-2 text-center">Diff</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {[
                      ['Opening Credit', block4.opening],
                      ['(+) ITC Claimed', block4.credit],
                      ['(-) Output Duty', block4.duty],
                      ['(+) Cash / Bank Paid', block4.cash],
                      ['Closing Credit', block4.closing],
                    ].map(([label, cmp]) => (
                      <tr key={label} className={label === 'Closing Credit' ? 'bg-slate-50 font-semibold' : ''}>
                        <td className="px-3 py-2">{label}</td>
                        <td className="px-3 py-2 text-right">{fmt(cmp.left)}</td>
                        <td className="px-3 py-2 text-right">{fmt(cmp.right)}</td>
                        <td className="px-3 py-2 text-center"><StatusBadge cmp={cmp} /></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="space-y-2">
              <h3 className="text-sm font-semibold text-slate-800">
                Block 5: Turnover Breakup
              </h3>
              <div className="overflow-x-auto rounded-lg border border-slate-200">
                <table className="min-w-full divide-y divide-slate-200 text-xs">
                  <thead className="bg-slate-50 text-slate-600 font-semibold">
                    <tr>
                      <th className="px-3 py-2 text-left">Particulars</th>
                      <th className="px-3 py-2 text-right">GST</th>
                      <th className="px-3 py-2 text-right">Books</th>
                      <th className="px-3 py-2 text-center">Diff</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {block5.rows.map((r) => (
                      <tr key={r.key}>
                        <td className="px-3 py-2">{r.label}</td>
                        <td className="px-3 py-2 text-right">{fmt(r.gst)}</td>
                        <td className="px-3 py-2 text-right">{fmt(r.books)}</td>
                        <td className="px-3 py-2 text-center"><StatusBadge cmp={r} /></td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="bg-slate-50 font-semibold">
                    <tr>
                      <td className="px-3 py-2">Total Turnover</td>
                      <td className="px-3 py-2 text-right">{fmt(block5.totals.left)}</td>
                      <td className="px-3 py-2 text-right">{fmt(block5.totals.right)}</td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={block5.totals} /></td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
          </div>
        </div>
      ) : (
        <div className="space-y-6">
          {/* Head-Wise IGST/CGST/SGST/Cess Table */}
          <div className="space-y-2">
            <h3 className="text-sm font-semibold text-slate-800">
              Annual Head-Wise Check (IGST / CGST / SGST / Cess)
            </h3>
            <div className="overflow-x-auto rounded-lg border border-slate-200">
              <table className="min-w-full divide-y divide-slate-200 text-xs">
                <thead className="bg-slate-50 text-slate-600 font-semibold">
                  <tr>
                    <th className="px-3 py-2 text-left">Comparison</th>
                    <th className="px-3 py-2 text-center">IGST Diff</th>
                    <th className="px-3 py-2 text-center">CGST Diff</th>
                    <th className="px-3 py-2 text-center">SGST Diff</th>
                    <th className="px-3 py-2 text-center">Cess Diff</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {[
                    ['Output Duty: 3B vs GSTR-1', headWise.annual.duty3bVsGstr1],
                    ['Output Duty: 3B vs Books', headWise.annual.duty3bVsBooks],
                    ['ITC: 3B vs 2A/2B', headWise.annual.itc3bVs2a2b],
                    ['ITC: 3B vs Books', headWise.annual.itc3bVsBooks],
                  ].map(([label, item]) => (
                    <tr key={label}>
                      <td className="px-3 py-2 font-medium text-slate-800">{label}</td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={item.heads.igst} /></td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={item.heads.cgst} /></td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={item.heads.sgst} /></td>
                      <td className="px-3 py-2 text-center"><StatusBadge cmp={item.heads.cess} /></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          {/* Electronic Cash Ledger Cross-Check */}
          <div className="space-y-2">
            <h3 className="text-sm font-semibold text-slate-800">
              Electronic Cash Ledger Cross-Check
            </h3>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <div className="rounded-lg border border-slate-200 p-4 text-xs space-y-2">
                <div className="font-semibold text-slate-700">
                  Cash Ledger Deposits vs 3B Cash Used (H34)
                </div>
                <div className="flex justify-between">
                  <span>Cash Ledger Deposits:</span>
                  <span className="font-medium">{fmt(headWise.cashLedgerCheck.totalCashLedgerDeposits)}</span>
                </div>
                <div className="flex justify-between">
                  <span>3B Cash Utilized (H34):</span>
                  <span className="font-medium">{fmt(headWise.cashLedgerCheck.total3bCashUsed)}</span>
                </div>
                <div className="flex justify-between items-center pt-1 border-t border-slate-100">
                  <span>Variance:</span>
                  <StatusBadge cmp={headWise.cashLedgerCheck.depositsVs3bCashH34} />
                </div>
              </div>

              <div className="rounded-lg border border-slate-200 p-4 text-xs space-y-2">
                <div className="font-semibold text-slate-700">
                  Cash Ledger Deposits vs Books Bank Paid (J34)
                </div>
                <div className="flex justify-between">
                  <span>Cash Ledger Deposits:</span>
                  <span className="font-medium">{fmt(headWise.cashLedgerCheck.totalCashLedgerDeposits)}</span>
                </div>
                <div className="flex justify-between">
                  <span>Books Bank Paid (J34):</span>
                  <span className="font-medium">{fmt(headWise.cashLedgerCheck.totalBooksBank)}</span>
                </div>
                <div className="flex justify-between items-center pt-1 border-t border-slate-100">
                  <span>Variance:</span>
                  <StatusBadge cmp={headWise.cashLedgerCheck.depositsVsBooksBankJ34} />
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}
