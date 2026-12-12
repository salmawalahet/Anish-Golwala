import { describe, expect, it, afterAll } from 'vitest';
import { existsSync, readdirSync } from 'node:fs';
import { resolve, extname } from 'node:path';
import * as XLSX from 'xlsx';
import {
  FILE_TYPES,
  SUPPORTED_EXTENSIONS,
  UnsupportedFileError,
  inspectBuffer,
  inspectFile,
} from './fileInspector.js';
import { createApp } from '../index.js';

const WORKSPACE_ROOT = resolve(process.cwd(), '..');
const SAMPLES_DIR_CANDIDATES = [
  resolve(process.cwd(), 'samples'),
  resolve(WORKSPACE_ROOT, 'samples'),
];
const SAMPLES_DIR = SAMPLES_DIR_CANDIDATES.find((dir) => existsSync(dir)) || null;

function makeWorkbookBuffer({ sheetName = 'Sheet1', rows, merges = [], bookType = 'xlsx' }) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  if (merges.length > 0) {
    ws['!merges'] = merges;
  }
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  return XLSX.write(wb, { type: 'buffer', bookType });
}

describe('fileInspector', () => {
  it('inspects real CLIENT_BOOKS_FORMAT.xlsx and skips banner rows to find real headers', async () => {
    const filePath = resolve(WORKSPACE_ROOT, 'CLIENT_BOOKS_FORMAT.xlsx');
    const result = await inspectFile(filePath);

    expect(result.extension).toBe('.xlsx');
    expect(result.fileTypeGuess.type).toBe(FILE_TYPES.BOOKS);
    expect(result.sheets.length).toBeGreaterThan(0);
    expect(result.headers).toContain('Net Sales as per Books');
    expect(result.sampleRows.length).toBeLessThanOrEqual(10);
    expect(result.sampleRows.length).toBeGreaterThan(0);
  });

  it('inspects real BIFF8 .xls workbook RECONCILIATION WORK SHEET 25-26-FORMAT.xls', async () => {
    const filePath = resolve(WORKSPACE_ROOT, 'RECONCILIATION WORK SHEET 25-26-FORMAT.xls');
    const result = await inspectFile(filePath);

    expect(result.extension).toBe('.xls');
    expect(result.sheets[0].name).toBe('Sheet1');
    expect(result.headers.length).toBeGreaterThan(2);
    expect(result.sampleRows.length).toBeLessThanOrEqual(10);
  });

  it('skips merged title and banner rows in .xlsx/.xls and detects FY + months', () => {
    const buffer = makeWorkbookBuffer({
      sheetName: 'GSTR-1 B2B',
      rows: [
        ['Goods and Services Tax - GSTR-1 Summary', null, null, null, null],
        ['GSTIN: 27AAAAA0000A1Z5', null, 'FY: 2025-26', null, null],
        [null, null, null, null, null],
        ['Month', 'Invoice Number', 'Taxable Value', 'IGST', 'CGST', 'SGST'],
        ['Apr-2025', 'INV-001', 100000, 18000, 0, 0],
        ['May-2025', 'INV-002', 50000, 0, 4500, 4500],
      ],
      merges: [
        { s: { r: 0, c: 0 }, e: { r: 0, c: 4 } },
      ],
      bookType: 'xlsx',
    });

    const result = inspectBuffer(buffer, 'gstr1_2025_26.xlsx');

    expect(result.fileTypeGuess.type).toBe(FILE_TYPES.GSTR1);
    expect(result.fy).toBe('2025-26');
    expect(result.fyStartYear).toBe(2025);
    expect(result.months).toEqual(['Apr', 'May']);
    expect(result.sheets[0].headerRowNumber).toBe(4);
    expect(result.headers).toEqual(['Month', 'Invoice Number', 'Taxable Value', 'IGST', 'CGST', 'SGST']);
    expect(result.sheets[0].skippedBannerRows).toHaveLength(2);
    expect(result.sampleRows).toHaveLength(2);
  });

  it('reads .csv with SheetJS and caps sampleRows at 10', () => {
    const lines = [
      'Electronic Cash Ledger,,,,,',
      'Period: FY 2025-26,,,,,',
      'Date,CPIN,Month,IGST,CGST,SGST',
    ];
    for (let i = 1; i <= 15; i++) {
      lines.push(`15/06/2025,CPIN00${i},Jun-2025,1000,500,500`);
    }
    const csvBuffer = Buffer.from(lines.join('\n'), 'utf8');

    const result = inspectBuffer(csvBuffer, 'electronic_cash_ledger.csv');

    expect(result.extension).toBe('.csv');
    expect(result.fileTypeGuess.type).toBe(FILE_TYPES.CASH_LEDGER);
    expect(result.fy).toBe('2025-26');
    expect(result.months).toEqual(['Jun']);
    expect(result.headers).toEqual(['Date', 'CPIN', 'Month', 'IGST', 'CGST', 'SGST']);
    expect(result.sampleRows).toHaveLength(10);
  });

  it('reads .json with JSON.parse for GST Portal JSONs (GSTR-3B / GSTR-2B)', () => {
    const gstr3bJson = {
      gstin: '27AAAAA0000A1Z5',
      ret_period: '072025',
      sup_details: {
        osup_det: { txval: 250000, iamt: 45000, camt: 0, samt: 0 },
      },
      itc_elg: {
        itc_avl: [
          { ty: 'IMPG', iamt: 12000, camt: 0, samt: 0, csamt: 0 },
        ],
      },
    };

    const result = inspectBuffer(
      Buffer.from(JSON.stringify(gstr3bJson), 'utf8'),
      'GSTR3B_072025.json'
    );

    expect(result.extension).toBe('.json');
    expect(result.fileTypeGuess.type).toBe(FILE_TYPES.GSTR3B);
    expect(result.fy).toBe('2025-26');
    expect(result.months).toEqual(['Jul']);
    expect(result.sheets.length).toBeGreaterThan(0);
  });

  it('rejects .pdf and other unsupported formats with UnsupportedFileError', () => {
    const pdfBuffer = Buffer.from('%PDF-1.4\n%fake pdf', 'utf8');

    expect(() => inspectBuffer(pdfBuffer, 'GSTR3B_Apr2025.pdf')).toThrow(UnsupportedFileError);
  });

  if (SAMPLES_DIR) {
    it('inspects all files present in samples/', async () => {
      const entries = readdirSync(SAMPLES_DIR, { withFileTypes: true }).filter((e) => e.isFile());
      for (const entry of entries) {
        const fullPath = resolve(SAMPLES_DIR, entry.name);
        const ext = extname(entry.name).toLowerCase();
        if (SUPPORTED_EXTENSIONS.has(ext)) {
          const res = await inspectFile(fullPath);
          expect(res.fileName).toBe(entry.name);
          expect(Array.isArray(res.sheets)).toBe(true);
        } else {
          await expect(inspectFile(fullPath)).rejects.toThrow(UnsupportedFileError);
        }
      }
    });
  }
});

describe('POST /api/inspect route', () => {
  let server;
  let baseUrl;

  it('inspects uploaded files and returns 415 for PDF', async () => {
    const app = createApp();
    await new Promise((resolveListen) => {
      server = app.listen(0, '127.0.0.1', () => {
        const { port } = server.address();
        baseUrl = `http://127.0.0.1:${port}`;
        resolveListen();
      });
    });

    // 1. Valid CSV upload
    const csvForm = new FormData();
    csvForm.append(
      'file',
      new Blob(['Month,Credit as per GSTR-2B,IGST,CGST,SGST\nAug-2025,50000,9000,0,0'], {
        type: 'text/csv',
      }),
      'gstr2b_aug2025.csv'
    );

    const okRes = await fetch(`${baseUrl}/api/inspect`, {
      method: 'POST',
      body: csvForm,
    });
    expect(okRes.status).toBe(200);
    const okJson = await okRes.json();
    expect(okJson.file.fileTypeGuess.type).toBe(FILE_TYPES.GSTR2B);
    expect(okJson.file.fy).toBe('2025-26');
    expect(okJson.file.months).toEqual(['Aug']);

    // 2. Unsupported PDF upload -> 415
    const pdfForm = new FormData();
    pdfForm.append(
      'file',
      new Blob(['%PDF-1.4'], { type: 'application/pdf' }),
      'GSTR3B_summary.pdf'
    );

    const pdfRes = await fetch(`${baseUrl}/api/inspect`, {
      method: 'POST',
      body: pdfForm,
    });
    expect(pdfRes.status).toBe(415);
    const pdfJson = await pdfRes.json();
    expect(pdfJson.ok).toBe(false);
    expect(pdfJson.error).toContain('.pdf');
  });

  afterAll(async () => {
    if (server) {
      await new Promise((resolveClose) => server.close(resolveClose));
    }
  });
});
