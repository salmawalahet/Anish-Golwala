import { useEffect, useState } from 'react';
import ColumnPickerModal from './components/ColumnPickerModal.jsx';
import ExportBar from './components/ExportBar.jsx';
import FileUploadSection from './components/FileUploadSection.jsx';
import VarianceSummary from './components/VarianceSummary.jsx';

export default function App() {
  const [files, setFiles] = useState([]);
  const [inspecting, setInspecting] = useState(false);
  const [reconciling, setReconciling] = useState(false);
  const [error, setError] = useState(null);
  const [installPrompt, setInstallPrompt] = useState(null);

  useEffect(() => {
    const onBeforeInstall = (e) => {
      e.preventDefault();
      setInstallPrompt(e);
    };
    const onInstalled = () => setInstallPrompt(null);
    window.addEventListener('beforeinstallprompt', onBeforeInstall);
    window.addEventListener('appinstalled', onInstalled);
    return () => {
      window.removeEventListener('beforeinstallprompt', onBeforeInstall);
      window.removeEventListener('appinstalled', onInstalled);
    };
  }, []);

  const handleInstallApp = async () => {
    if (!installPrompt) return;
    await installPrompt.prompt();
    setInstallPrompt(null);
  };

  const [fyStartYear, setFyStartYear] = useState('');
  const [periodMode, setPeriodMode] = useState('auto');
  const [selectedPeriod, setSelectedPeriod] = useState('');
  const [clientName, setClientName] = useState('');
  const [gstin, setGstin] = useState('');

  const [filesNeedingMapping, setFilesNeedingMapping] = useState(null);
  const [reconcileResult, setReconcileResult] = useState(null);

  const handleAddFiles = async (newRawFiles) => {
    setError(null);
    setInspecting(true);

    const inspectedItems = [];
    for (const file of newRawFiles) {
      const id = `${file.name}-${file.size}-${Date.now()}-${Math.random().toString(36).slice(2)}`;
      const form = new FormData();
      form.append('file', file);

      try {
        const res = await fetch('/api/inspect', { method: 'POST', body: form });
        const json = await res.json().catch(() => ({}));
        if (!res.ok) {
          inspectedItems.push({
            id,
            file,
            fileType: null,
            fy: null,
            months: [],
            error: json.error || `Cannot read "${file.name}".`,
          });
        } else {
          const info = json.file || json.files?.[0];
          inspectedItems.push({
            id,
            file,
            fileType: info?.fileTypeGuess?.type || 'Unknown',
            fy: info?.fy || null,
            months: info?.months || [],
            error: null,
          });
        }
      } catch {
        inspectedItems.push({
          id,
          file,
          fileType: null,
          fy: null,
          months: [],
          error: 'Could not reach the local server to inspect this file.',
        });
      }
    }

    setFiles((prev) => [...prev, ...inspectedItems]);
    setInspecting(false);
  };

  const handleRemoveFile = (id) => {
    setFiles((prev) => prev.filter((f) => f.id !== id));
  };

  const handleRemoveDuplicates = (duplicateIds) => {
    setFiles((prev) => prev.filter((f) => !duplicateIds.has(f.id)));
  };

  const handleOverrideFileType = (id, newType) => {
    setFiles((prev) =>
      prev.map((f) => (f.id === id ? { ...f, fileType: newType } : f))
    );
  };

  const runReconcile = async (mappings = {}) => {
    const validFiles = files.filter((f) => !f.error);
    if (validFiles.length === 0) {
      setError('Please add at least one valid Excel, CSV, or JSON file.');
      return;
    }

    setReconciling(true);
    setError(null);

    try {
      const form = new FormData();
      const fileTypes = {};

      for (const item of validFiles) {
        form.append('files', item.file);
        if (item.fileType && item.fileType !== 'Unknown') {
          fileTypes[item.file.name] = item.fileType;
        }
      }

      form.append('fileTypes', JSON.stringify(fileTypes));
      form.append('mappings', JSON.stringify(mappings));
      if (fyStartYear) form.append('fyStartYear', fyStartYear);
      if (clientName.trim()) form.append('clientName', clientName.trim());
      if (gstin.trim()) form.append('gstin', gstin.trim());
      if (periodMode !== 'auto') {
        form.append('periodMode', periodMode);
        if (selectedPeriod) form.append('selectedPeriod', selectedPeriod);
      }

      const res = await fetch('/api/reconcile', { method: 'POST', body: form });
      const json = await res.json().catch(() => ({}));

      if (!res.ok) {
        throw new Error(json.error || 'Reconciliation failed. Please check your files.');
      }

      if (json.needsMapping) {
        setFilesNeedingMapping(json.filesNeedingMapping || []);
        return;
      }

      setFilesNeedingMapping(null);
      setReconcileResult(json);
    } catch (err) {
      setError(err.message);
    } finally {
      setReconciling(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <header className="bg-white border-b border-slate-200">
        <div className="max-w-6xl mx-auto px-4 sm:px-6 py-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div>
            <h1 className="text-xl font-bold text-slate-900">
              GST Reconciliation Workbench
            </h1>
            <p className="text-xs text-slate-600">
              Upload GST Portal files and Client Books, review variances, and export the working sheet.
            </p>
          </div>
          <div className="flex items-center gap-3">
            {installPrompt && (
              <button
                type="button"
                onClick={handleInstallApp}
                className="rounded-lg bg-blue-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-blue-700"
              >
                Install App
              </button>
            )}
            <span className="text-xs font-medium text-slate-500">
              Local Mode (127.0.0.1) · Tolerance ±₹1
            </span>
          </div>
        </div>
      </header>

      <main className="max-w-6xl mx-auto px-4 sm:px-6 py-6 space-y-6">
        {error && (
          <div className="rounded-xl border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
            {error}
          </div>
        )}

        <FileUploadSection
          files={files}
          inspecting={inspecting}
          onAddFiles={handleAddFiles}
          onRemoveFile={handleRemoveFile}
          onRemoveDuplicates={handleRemoveDuplicates}
          onOverrideFileType={handleOverrideFileType}
          fyStartYear={fyStartYear}
          onChangeFyStartYear={setFyStartYear}
          periodMode={periodMode}
          onChangePeriodMode={setPeriodMode}
          selectedPeriod={selectedPeriod}
          onChangeSelectedPeriod={setSelectedPeriod}
          clientName={clientName}
          onChangeClientName={setClientName}
          gstin={gstin}
          onChangeGstin={setGstin}
          onRunReconcile={() => runReconcile({})}
          reconciling={reconciling}
        />

        {reconcileResult && (
          <>
            <VarianceSummary
              summary={reconcileResult.summary}
              flags={reconcileResult.flags}
            />
            <ExportBar payload={reconcileResult.payload} />
          </>
        )}
      </main>

      {filesNeedingMapping && (
        <ColumnPickerModal
          filesNeedingMapping={filesNeedingMapping}
          onSubmitMappings={(mappings) => runReconcile(mappings)}
          onCancel={() => setFilesNeedingMapping(null)}
        />
      )}
    </div>
  );
}
