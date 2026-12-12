import { useRef, useState } from 'react';

const FY_MONTHS = [
  'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep',
  'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar',
];

const QUARTERS = [
  { value: 'Q1', label: 'Q1 (Apr – Jun)' },
  { value: 'Q2', label: 'Q2 (Jul – Sep)' },
  { value: 'Q3', label: 'Q3 (Oct – Dec)' },
  { value: 'Q4', label: 'Q4 (Jan – Mar)' },
];

const FILE_TYPE_OPTIONS = [
  'GSTR-1',
  '3B',
  '2A',
  '2B',
  'credit ledger',
  'cash ledger',
  'Books',
];

export default function FileUploadSection({
  files,
  inspecting,
  onAddFiles,
  onRemoveFile,
  onRemoveDuplicates,
  onOverrideFileType,
  fyStartYear,
  onChangeFyStartYear,
  periodMode,
  onChangePeriodMode,
  selectedPeriod,
  onChangeSelectedPeriod,
  clientName,
  onChangeClientName,
  gstin,
  onChangeGstin,
  onRunReconcile,
  reconciling,
}) {
  const inputRef = useRef(null);
  const [dragActive, setDragActive] = useState(false);

  // Detect exact duplicate files (same name + size) and overlapping return+month files immediately
  const seenFileKeys = new Map();
  const duplicateIds = new Set();
  const duplicateNames = new Set();
  for (const item of files) {
    const key = `${item.file.name}::${item.file.size}`;
    if (seenFileKeys.has(key)) {
      duplicateIds.add(item.id);
      duplicateNames.add(item.file.name);
    } else {
      seenFileKeys.set(key, item.id);
    }
  }

  const seenTypeMonths = new Map();
  const overlapWarnings = [];
  for (const item of files) {
    if (item.error || !item.fileType || item.fileType === 'Unknown' || duplicateIds.has(item.id)) {
      continue;
    }
    const typeKey = item.fileType === '2A' || item.fileType === '2B' ? '2A/2B' : item.fileType;
    for (const m of item.months || []) {
      const mk = `${typeKey}::${m}`;
      if (seenTypeMonths.has(mk)) {
        overlapWarnings.push(`${typeKey} for ${m} (${seenTypeMonths.get(mk)} & ${item.file.name})`);
      } else {
        seenTypeMonths.set(mk, item.file.name);
      }
    }
  }

  const handleDrop = (e) => {
    e.preventDefault();
    setDragActive(false);
    if (e.dataTransfer?.files?.length) {
      onAddFiles(Array.from(e.dataTransfer.files));
    }
  };

  return (
    <section className="rounded-xl bg-white border border-slate-200 shadow-sm p-6 space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">
            1. Upload GST Portal &amp; Client Books Files
          </h2>
          <p className="text-sm text-slate-600">
            Drop GSTR-1, GSTR-3B, GSTR-2A/2B, Credit/Cash Ledger, and Client Books (.xls, .xlsx, .csv, or .json).
          </p>
        </div>
        {inspecting && (
          <span className="inline-flex items-center gap-2 text-xs font-medium text-blue-700 bg-blue-50 px-3 py-1 rounded-full">
            Checking uploaded files...
          </span>
        )}
      </div>

      {/* Dropzone */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setDragActive(true);
        }}
        onDragLeave={() => setDragActive(false)}
        onDrop={handleDrop}
        onClick={() => inputRef.current?.click()}
        className={`cursor-pointer rounded-xl border-2 border-dashed p-8 text-center transition-colors ${
          dragActive
            ? 'border-blue-500 bg-blue-50/70'
            : 'border-slate-300 bg-slate-50/60 hover:border-slate-400 hover:bg-slate-50'
        }`}
      >
        <input
          ref={inputRef}
          type="file"
          multiple
          accept=".xls,.xlsx,.csv,.json"
          className="hidden"
          onChange={(e) => {
            if (e.target.files?.length) {
              onAddFiles(Array.from(e.target.files));
              e.target.value = '';
            }
          }}
        />
        <p className="text-sm font-medium text-slate-800">
          Drag and drop your files here, or{' '}
          <span className="text-blue-600 underline">browse from computer</span>
        </p>
        <p className="mt-1 text-xs text-slate-500">
          Supports Excel (.xls, .xlsx), CSV (.csv), and GST Portal JSON (.json). PDFs are not supported.
        </p>
      </div>

      {/* Immediate Duplicate File Alert */}
      {(duplicateIds.size > 0 || overlapWarnings.length > 0) && (
        <div className="rounded-lg border border-amber-300 bg-amber-50 p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 text-xs text-amber-900">
          <div className="space-y-1">
            <div className="font-semibold text-sm">Duplicate File Detected</div>
            {duplicateIds.size > 0 && (
              <div>
                Uploaded more than once: <strong>{[...duplicateNames].join(', ')}</strong>. Please remove duplicates before reconciling.
              </div>
            )}
            {overlapWarnings.length > 0 && (
              <div>
                Same period uploaded in multiple files: <strong>{overlapWarnings.slice(0, 4).join('; ')}</strong>
                {overlapWarnings.length > 4 ? ` (+${overlapWarnings.length - 4} more)` : ''}.
              </div>
            )}
          </div>
          {duplicateIds.size > 0 && onRemoveDuplicates && (
            <button
              type="button"
              onClick={() => onRemoveDuplicates(duplicateIds)}
              className="shrink-0 rounded-md bg-amber-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-amber-700"
            >
              Remove Duplicates ({duplicateIds.size})
            </button>
          )}
        </div>
      )}

      {/* Detected Files List */}
      {files.length > 0 && (
        <div className="overflow-x-auto rounded-lg border border-slate-200">
          <table className="min-w-full divide-y divide-slate-200 text-sm">
            <thead className="bg-slate-50 text-left text-xs font-semibold uppercase tracking-wide text-slate-600">
              <tr>
                <th className="px-4 py-3">File Name</th>
                <th className="px-4 py-3">Detected Type</th>
                <th className="px-4 py-3">Detected FY &amp; Period</th>
                <th className="px-4 py-3 text-right">Action</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 bg-white">
              {files.map((item) => {
                const isDup = duplicateIds.has(item.id);
                return (
                <tr key={item.id} className={item.error ? 'bg-red-50/60' : isDup ? 'bg-amber-50/70' : ''}>
                  <td className="px-4 py-3 font-medium text-slate-900">
                    <div className="flex items-center gap-2">
                      <span>{item.file.name}</span>
                      {isDup && (
                        <span className="inline-flex rounded-full bg-amber-200 px-2 py-0.5 text-[11px] font-semibold text-amber-900">
                          Duplicate
                        </span>
                      )}
                    </div>
                    {item.error && (
                      <p className="mt-1 text-xs text-red-700 font-normal">{item.error}</p>
                    )}
                  </td>
                  <td className="px-4 py-3">
                    {item.error ? (
                      <span className="inline-flex rounded-full bg-red-100 px-2.5 py-0.5 text-xs font-medium text-red-800">
                        Cannot Read
                      </span>
                    ) : (
                      <select
                        value={item.fileType || 'Unknown'}
                        onChange={(e) => onOverrideFileType(item.id, e.target.value)}
                        className="rounded-md border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-800 focus:border-blue-500 focus:outline-none"
                      >
                        {item.fileType === 'Unknown' && <option value="Unknown">Select Type...</option>}
                        {FILE_TYPE_OPTIONS.map((t) => (
                          <option key={t} value={t}>
                            {t}
                          </option>
                        ))}
                      </select>
                    )}
                  </td>
                  <td className="px-4 py-3 text-slate-700">
                    {item.error ? (
                      <span className="text-xs text-slate-400">—</span>
                    ) : (
                      <div className="text-xs space-y-0.5">
                        <div className="font-medium">
                          {item.fy ? `FY ${item.fy}` : 'FY not detected'}
                        </div>
                        <div className="text-slate-500">
                          {item.months?.length ? item.months.join(', ') : 'Period not detected'}
                        </div>
                      </div>
                    )}
                  </td>
                  <td className="px-4 py-3 text-right">
                    <button
                      type="button"
                      onClick={() => onRemoveFile(item.id)}
                      className="text-xs font-medium text-slate-500 hover:text-red-600"
                    >
                      Remove
                    </button>
                  </td>
                </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {/* Optional FY, Period Mode & Client Details */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 pt-2 border-t border-slate-100">
        <div>
          <label className="block text-xs font-medium text-slate-700 mb-1">
            Financial Year (Optional)
          </label>
          <select
            value={fyStartYear}
            onChange={(e) => onChangeFyStartYear(e.target.value)}
            className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-800 focus:border-blue-500 focus:outline-none"
          >
            <option value="">Auto-detect from files</option>
            <option value="2024">FY 2024-25</option>
            <option value="2025">FY 2025-26</option>
            <option value="2026">FY 2026-27</option>
          </select>
        </div>

        <div>
          <label className="block text-xs font-medium text-slate-700 mb-1">
            Period Mode (Optional)
          </label>
          <select
            value={periodMode}
            onChange={(e) => {
              onChangePeriodMode(e.target.value);
              onChangeSelectedPeriod('');
            }}
            className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-800 focus:border-blue-500 focus:outline-none"
          >
            <option value="auto">Auto (from files)</option>
            <option value="yearly">Yearly (Apr – Mar)</option>
            <option value="quarterly">Quarterly</option>
            <option value="monthly">Monthly</option>
          </select>
        </div>

        {periodMode === 'quarterly' && (
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Select Quarter
            </label>
            <select
              value={selectedPeriod}
              onChange={(e) => onChangeSelectedPeriod(e.target.value)}
              className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-800 focus:border-blue-500 focus:outline-none"
            >
              <option value="">All / Auto</option>
              {QUARTERS.map((q) => (
                <option key={q.value} value={q.value}>
                  {q.label}
                </option>
              ))}
            </select>
          </div>
        )}

        {periodMode === 'monthly' && (
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Select Month
            </label>
            <select
              value={selectedPeriod}
              onChange={(e) => onChangeSelectedPeriod(e.target.value)}
              className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-800 focus:border-blue-500 focus:outline-none"
            >
              <option value="">All / Auto</option>
              {FY_MONTHS.map((m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ))}
            </select>
          </div>
        )}

        <div>
          <label className="block text-xs font-medium text-slate-700 mb-1">
            Client Name (Optional)
          </label>
          <input
            type="text"
            value={clientName}
            onChange={(e) => onChangeClientName(e.target.value)}
            placeholder="e.g. ABC Traders"
            className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-800 focus:border-blue-500 focus:outline-none"
          />
        </div>

        <div>
          <label className="block text-xs font-medium text-slate-700 mb-1">
            GSTIN (Optional)
          </label>
          <input
            type="text"
            value={gstin}
            onChange={(e) => onChangeGstin(e.target.value.toUpperCase())}
            placeholder="e.g. 27AAAAA0000A1Z5"
            maxLength={15}
            className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm uppercase text-slate-800 focus:border-blue-500 focus:outline-none"
          />
        </div>
      </div>

      <div className="flex justify-end">
        <button
          type="button"
          disabled={reconciling || files.filter((f) => !f.error).length === 0}
          onClick={onRunReconcile}
          className="rounded-lg bg-blue-600 px-5 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-blue-700 disabled:bg-slate-300 disabled:cursor-not-allowed transition-colors"
        >
          {reconciling ? 'Reconciling...' : 'Run Reconciliation'}
        </button>
      </div>
    </section>
  );
}
