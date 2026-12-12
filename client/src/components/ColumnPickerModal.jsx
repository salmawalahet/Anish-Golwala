import { useState } from 'react';

const FIELD_LABELS = {
  taxableValue: 'Taxable Value / Sales Amount',
  noteType: 'Note Type (Credit Note / Debit Note)',
  igst: 'IGST Amount',
  salesBooks: 'Net Sales as per Books',
  dutyBooks: 'Output Duty / Tax as per Books',
  itcBooks: 'ITC Credit as per Books',
};

export default function ColumnPickerModal({ filesNeedingMapping, onSubmitMappings, onCancel }) {
  const [draft, setDraft] = useState({});

  const updateField = (fileName, sheetName, field, columnName) => {
    setDraft((prev) => ({
      ...prev,
      [fileName]: {
        ...(prev[fileName] || {}),
        [sheetName]: {
          ...(prev[fileName]?.[sheetName] || {}),
          [field]: columnName,
        },
      },
    }));
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
      <div className="max-w-3xl w-full max-h-[88vh] overflow-y-auto rounded-xl bg-white p-6 shadow-xl border border-slate-200 space-y-5">
        <div>
          <h3 className="text-lg font-semibold text-slate-900">
            Confirm Unmatched Columns
          </h3>
          <p className="mt-1 text-sm text-slate-600">
            We could not automatically match a few column names. Please choose the right column from each dropdown below.
          </p>
        </div>

        <div className="space-y-6">
          {filesNeedingMapping.map((fileItem) => (
            <div key={fileItem.fileName} className="rounded-lg border border-slate-200 p-4 space-y-4">
              <div className="text-sm font-semibold text-slate-900">
                {fileItem.fileName}{' '}
                <span className="ml-2 rounded bg-slate-100 px-2 py-0.5 text-xs font-medium text-slate-700">
                  {fileItem.fileType}
                </span>
              </div>

              {(fileItem.sheetsNeedingMapping || []).map((sheet) => {
                const fields = [
                  ...(sheet.missingFields || []).map((f) => ({
                    field: f.field,
                    options: sheet.availableHeaders || [],
                  })),
                  ...(sheet.ambiguousFields || []).map((f) => ({
                    field: f.field,
                    options: f.candidates || sheet.availableHeaders || [],
                  })),
                ];

                return (
                  <div key={sheet.sheetName} className="space-y-3 bg-slate-50 rounded-lg p-3">
                    <div className="text-xs font-semibold text-slate-700">
                      Sheet: {sheet.sheetName}
                    </div>

                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      {fields.map(({ field, options }) => (
                        <div key={field}>
                          <label className="block text-xs font-medium text-slate-700 mb-1">
                            {FIELD_LABELS[field] || field}
                          </label>
                          <select
                            value={draft[fileItem.fileName]?.[sheet.sheetName]?.[field] || ''}
                            onChange={(e) =>
                              updateField(fileItem.fileName, sheet.sheetName, field, e.target.value)
                            }
                            className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-sm text-slate-800"
                          >
                            <option value="">-- Select Column --</option>
                            {options.map((col) => (
                              <option key={col} value={col}>
                                {col}
                              </option>
                            ))}
                          </select>
                        </div>
                      ))}
                    </div>

                    {sheet.sampleRows?.length > 0 && (
                      <div className="overflow-x-auto border border-slate-200 rounded bg-white">
                        <table className="min-w-full text-xs">
                          <thead className="bg-slate-100 text-slate-600">
                            <tr>
                              {sheet.availableHeaders.map((h) => (
                                <th key={h} className="px-2 py-1 text-left font-medium">
                                  {h}
                                </th>
                              ))}
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {sheet.sampleRows.slice(0, 3).map((row, idx) => (
                              <tr key={idx}>
                                {sheet.availableHeaders.map((h) => (
                                  <td key={h} className="px-2 py-1 text-slate-700 whitespace-nowrap">
                                    {row[h] ?? ''}
                                  </td>
                                ))}
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          ))}
        </div>

        <div className="flex justify-end gap-3 pt-2 border-t border-slate-200">
          <button
            type="button"
            onClick={onCancel}
            className="rounded-lg border border-slate-300 px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50"
          >
            Cancel
          </button>
          <button
            type="button"
            onClick={() => onSubmitMappings(draft)}
            className="rounded-lg bg-blue-600 px-5 py-2 text-sm font-semibold text-white hover:bg-blue-700"
          >
            Apply &amp; Reconcile
          </button>
        </div>
      </div>
    </div>
  );
}
