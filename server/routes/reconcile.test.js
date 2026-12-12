import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { existsSync, mkdirSync, readdirSync, rmSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import * as XLSX from 'xlsx';
import { HOST, createApp } from '../index.js';
import { TEMP_UPLOAD_DIR } from './reconcile.js';

function makeXlsxBlob(sheets) {
  const wb = XLSX.utils.book_new();
  for (const { name, rows } of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  return new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

describe('POST /api/reconcile & /api/reconcile/export', () => {
  let server;
  let baseUrl;
  const exportDir = join(tmpdir(), `gst-reconciler-export-test-${Date.now()}`);

  beforeAll(async () => {
    mkdirSync(exportDir, { recursive: true });
    const app = createApp();
    await new Promise((resolveListen) => {
      server = app.listen(0, HOST, () => {
        const addr = server.address();
        expect(addr.address).toBe('127.0.0.1');
        baseUrl = `http://${addr.address}:${addr.port}`;
        resolveListen();
      });
    });
  });

  afterAll(async () => {
    if (server) {
      await new Promise((resolveClose) => server.close(resolveClose));
    }
    rmSync(exportDir, { recursive: true, force: true });
  });

  it('returns plain-language error when no files are uploaded', async () => {
    const form = new FormData();
    const res = await fetch(`${baseUrl}/api/reconcile`, { method: 'POST', body: form });
    expect(res.status).toBe(400);
    const json = await res.json();
    expect(json.error).toMatch(/upload at least one/i);
  });

  it('returns plain-language 415 error for PDF and deletes temp uploads', async () => {
    const form = new FormData();
    form.append('file', new Blob(['%PDF-1.4'], { type: 'application/pdf' }), 'summary.pdf');

    const res = await fetch(`${baseUrl}/api/reconcile`, { method: 'POST', body: form });
    expect(res.status).toBe(415);
    const json = await res.json();
    expect(json.error).toContain('PDF');

    const remaining = existsSync(TEMP_UPLOAD_DIR) ? readdirSync(TEMP_UPLOAD_DIR) : [];
    expect(remaining).toHaveLength(0);
  });

  it('returns needsMapping: true for unrecognized columns and cleans up temp uploads', async () => {
    const form = new FormData();
    form.append(
      'file',
      makeXlsxBlob([
        {
          name: 'b2b',
          rows: [
            ['Period', 'Unrecognized_Amount', 'IGST'],
            ['Apr-2025', 50000, 9000],
          ],
        },
      ]),
      'gstr1_custom.xlsx'
    );

    const res = await fetch(`${baseUrl}/api/reconcile`, { method: 'POST', body: form });
    expect(res.status).toBe(200);
    const json = await res.json();
    expect(json.needsMapping).toBe(true);
    expect(json.filesNeedingMapping).toHaveLength(1);

    const remaining = existsSync(TEMP_UPLOAD_DIR) ? readdirSync(TEMP_UPLOAD_DIR) : [];
    expect(remaining).toHaveLength(0);
  });

  it('reconciles uploaded Portal + Books files, cleans up temp uploads, and exports .xlsx safely', async () => {
    const gstr1Json = {
      gstin: '27AAAAA0000A1Z5',
      fp: '042025',
      b2cs: [{ txval: 100000, iamt: 18000, camt: 0, samt: 0, csamt: 0 }],
    };
    const gstr3bJson = {
      gstin: '27AAAAA0000A1Z5',
      ret_period: '042025',
      sup_details: { osup_det: { txval: 100000, iamt: 18000, camt: 0, samt: 0, csamt: 0 } },
      itc_elg: { itc_net: { iamt: 5000, camt: 0, samt: 0, csamt: 0 } },
      tx_pmt: {
        pdcash: [{ ipd: 13000, cpd: 0, spd: 0, cspd: 0 }],
        pditc: { i_pdi: 5000 },
      },
    };
    const booksBlob = makeXlsxBlob([
      {
        name: 'Client_Books',
        rows: [
          ['Client Name', 'Anish Golwala', null, 'GSTIN', '27AAAAA0000A1Z5', 'FY', 2025],
          [null],
          [null],
          ['Month', 'Net Sales as per Books', 'Output Duty', 'ITC', 'Bank', 'RCM', 'Tax'],
          ['Apr', 95000, 17100, 5000, 13000, 0, 17100],
        ],
      },
    ]);

    const form = new FormData();
    form.append('fyStartYear', '2025');
    form.append('clientName', 'Anish Golwala');
    form.append(
      'files',
      new Blob([JSON.stringify(gstr1Json)], { type: 'application/json' }),
      'GSTR1_042025.json'
    );
    form.append(
      'files',
      new Blob([JSON.stringify(gstr3bJson)], { type: 'application/json' }),
      'GSTR3B_042025.json'
    );
    form.append('files', booksBlob, 'client_books.xlsx');

    const recRes = await fetch(`${baseUrl}/api/reconcile`, { method: 'POST', body: form });
    expect(recRes.status).toBe(200);
    const recJson = await recRes.json();

    expect(recJson.needsMapping).toBe(false);
    expect(recJson.summary.block1.rows[0].diffSalesGstr1VsBooks.diff).toBe(5000);
    expect(recJson.summary.block1.rows[0].diffSalesGstr1VsBooks.flagged).toBe(true);

    // Temp uploads deleted
    const remaining = existsSync(TEMP_UPLOAD_DIR) ? readdirSync(TEMP_UPLOAD_DIR) : [];
    expect(remaining).toHaveLength(0);

    // 1. Browser download export (no outputDir)
    const dlRes = await fetch(`${baseUrl}/api/reconcile/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ payload: recJson.payload }),
    });
    expect(dlRes.status).toBe(200);
    expect(dlRes.headers.get('content-type')).toContain('spreadsheetml.sheet');
    const dlBuf = Buffer.from(await dlRes.arrayBuffer());
    expect(dlBuf.byteLength).toBeGreaterThan(1000);

    // 2. Save to user-entered folder
    const saveRes1 = await fetch(`${baseUrl}/api/reconcile/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        payload: recJson.payload,
        outputDir: exportDir,
        fileName: 'Anish_25_26.xlsx',
      }),
    });
    expect(saveRes1.status).toBe(200);
    const saveJson1 = await saveRes1.json();
    expect(existsSync(saveJson1.savedPath)).toBe(true);
    const savedBytes = await readFile(saveJson1.savedPath);
    expect(savedBytes.byteLength).toBeGreaterThan(1000);

    // 3. Attempting to save again without overwrite: true -> 409 confirmation required
    const saveRes2 = await fetch(`${baseUrl}/api/reconcile/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        payload: recJson.payload,
        outputDir: exportDir,
        fileName: 'Anish_25_26.xlsx',
      }),
    });
    expect(saveRes2.status).toBe(409);
    const saveJson2 = await saveRes2.json();
    expect(saveJson2.requiresConfirmation).toBe(true);
    expect(saveJson2.error).toMatch(/already exists/i);

    // 4. With overwrite: true -> 200
    const saveRes3 = await fetch(`${baseUrl}/api/reconcile/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        payload: recJson.payload,
        outputDir: exportDir,
        fileName: 'Anish_25_26.xlsx',
        overwrite: true,
      }),
    });
    expect(saveRes3.status).toBe(200);
  });
});
