import { useState } from 'react';

export default function ExportBar({ payload }) {
  const [outputDir, setOutputDir] = useState('');
  const [fileName, setFileName] = useState('');
  const [exporting, setExporting] = useState(false);
  const [message, setMessage] = useState(null);
  const [error, setError] = useState(null);
  const [confirmOverwrite, setConfirmOverwrite] = useState(null);

  if (!payload) return null;

  const handleDownload = async () => {
    setExporting(true);
    setError(null);
    setMessage(null);
    try {
      const res = await fetch('/api/reconcile/export', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ payload, fileName: fileName || undefined }),
      });

      if (!res.ok) {
        const errJson = await res.json().catch(() => ({}));
        throw new Error(errJson.error || 'Could not download the Excel file.');
      }

      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const fyStart = payload.fyStartYear || 2025;
      const fyEnd = String((fyStart + 1) % 100).padStart(2, '0');
      a.download = fileName.trim() || `GST_Reconciliation_FY_${fyStart}-${fyEnd}.xlsx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      setMessage('Excel workbook downloaded.');
    } catch (err) {
      setError(err.message);
    } finally {
      setExporting(false);
    }
  };

  const handleSaveToFolder = async (overwrite = false) => {
    if (!outputDir.trim()) {
      setError('Please enter a folder path before saving.');
      return;
    }
    setExporting(true);
    setError(null);
    setMessage(null);
    setConfirmOverwrite(null);

    try {
      const res = await fetch('/api/reconcile/export', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          payload,
          outputDir: outputDir.trim(),
          fileName: fileName.trim() || undefined,
          overwrite,
        }),
      });
      const json = await res.json().catch(() => ({}));

      if (res.status === 409 && json.requiresConfirmation) {
        setConfirmOverwrite(json);
        return;
      }
      if (!res.ok) {
        throw new Error(json.error || 'Could not save the Excel file.');
      }

      setMessage(`Saved successfully to ${json.savedPath}`);
    } catch (err) {
      setError(err.message);
    } finally {
      setExporting(false);
    }
  };

  return (
    <section className="rounded-xl bg-white border border-slate-200 shadow-sm p-6 space-y-4">
      <div>
        <h2 className="text-lg font-semibold text-slate-900">
          3. Export Reconciliation Sheet (.xlsx)
        </h2>
        <p className="text-sm text-slate-600">
          Download the formatted Excel workbook or save it directly to a client folder on this computer.
        </p>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-4 items-end">
        <div>
          <label className="block text-xs font-medium text-slate-700 mb-1">
            Folder Path (for Save to Folder)
          </label>
          <input
            type="text"
            value={outputDir}
            onChange={(e) => setOutputDir(e.target.value)}
            placeholder="e.g. D:\Clients\Anish\2025-26"
            className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-800 focus:border-blue-500 focus:outline-none"
          />
        </div>

        <div>
          <label className="block text-xs font-medium text-slate-700 mb-1">
            File Name (Optional)
          </label>
          <input
            type="text"
            value={fileName}
            onChange={(e) => setFileName(e.target.value)}
            placeholder="GST_Reconciliation_FY_2025-26.xlsx"
            className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm text-slate-800 focus:border-blue-500 focus:outline-none"
          />
        </div>

        <div className="flex flex-wrap gap-3">
          <button
            type="button"
            disabled={exporting}
            onClick={handleDownload}
            className="rounded-lg bg-emerald-600 px-4 py-2 text-sm font-semibold text-white hover:bg-emerald-700 disabled:bg-slate-300"
          >
            Download .xlsx
          </button>
          <button
            type="button"
            disabled={exporting || !outputDir.trim()}
            onClick={() => handleSaveToFolder(false)}
            className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-sm font-semibold text-slate-800 hover:bg-slate-50 disabled:opacity-50"
          >
            Save to Folder
          </button>
        </div>
      </div>

      {confirmOverwrite && (
        <div className="rounded-lg border border-amber-300 bg-amber-50 p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <p className="text-sm text-amber-900">{confirmOverwrite.error}</p>
          <div className="flex gap-2 shrink-0">
            <button
              type="button"
              onClick={() => setConfirmOverwrite(null)}
              className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={() => handleSaveToFolder(true)}
              className="rounded-md bg-amber-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-amber-700"
            >
              Replace Existing File
            </button>
          </div>
        </div>
      )}

      {message && (
        <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-sm text-emerald-800">
          {message}
        </div>
      )}
      {error && (
        <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-2.5 text-sm text-red-800">
          {error}
        </div>
      )}
    </section>
  );
}
