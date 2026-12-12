import { existsSync, mkdirSync } from 'node:fs';
import { readFile, stat, unlink } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { Router } from 'express';
import multer from 'multer';
import { fyReconciliationSchema } from '../schemas/monthlySchema.js';
import { parseBooksFile } from '../services/booksParser.js';
import {
  generateReconciliationWorkbook,
  writeReconciliationFile,
} from '../services/excelWriter.js';
import { UnsupportedFileError, inspectBuffer } from '../services/fileInspector.js';
import { mergePortalFiles } from '../services/portalParser.js';
import { DEFAULT_TOLERANCE, reconcileFy } from '../services/reconcile.js';

export const TEMP_UPLOAD_DIR = join(tmpdir(), 'gst-reconciler-uploads');

const storage = multer.diskStorage({
  destination: (_req, _file, cb) => {
    mkdirSync(TEMP_UPLOAD_DIR, { recursive: true });
    cb(null, TEMP_UPLOAD_DIR);
  },
  filename: (_req, file, cb) => {
    const safeName = `${Date.now()}-${Math.random().toString(36).slice(2)}-${basename(file.originalname)}`;
    cb(null, safeName);
  },
});

const upload = multer({
  storage,
  limits: {
    fileSize: 25 * 1024 * 1024,
    files: 100,
  },
});

function parseJsonField(raw, fieldLabel) {
  if (!raw) return {};
  if (typeof raw === 'object') return raw;
  try {
    return JSON.parse(raw);
  } catch {
    throw new Error(`The ${fieldLabel} provided could not be read as valid JSON.`);
  }
}

function toPlainErrorMessage(err, fileName = '') {
  if (err instanceof UnsupportedFileError) {
    if (err.extension === '.pdf') {
      return `The file "${fileName}" is a PDF, which cannot be read directly. Please upload .xls, .xlsx, .csv, or .json files.`;
    }
    return `The file "${fileName}" has an unsupported format (${err.extension || 'unknown'}). Please upload .xls, .xlsx, .csv, or .json files.`;
  }
  if (err instanceof SyntaxError) {
    return `The JSON file "${fileName}" appears to be invalid or incomplete. Please re-download it from the GST Portal and try again.`;
  }
  return err?.message || 'An unexpected error occurred while processing your files.';
}

async function cleanupUploadedFiles(files = []) {
  await Promise.allSettled(
    files.map((f) => (f?.path ? unlink(f.path) : Promise.resolve()))
  );
}

const router = Router();

/**
 * POST /api/reconcile
 * Uploads Portal & Books files via Multer diskStorage, parses them,
 * deletes temporary uploads, and returns either `needsMapping: true`
 * or the full 5-block variance summary.
 */
router.post('/', upload.any(), async (req, res) => {
  const uploadedFiles = req.files || (req.file ? [req.file] : []);

  try {
    if (uploadedFiles.length === 0) {
      return res.status(400).json({
        error: 'Please upload at least one GST Portal or Client Books file to reconcile.',
      });
    }

    let mappings = {};
    let fileTypes = {};
    try {
      mappings = parseJsonField(req.body?.mappings, 'column mappings');
      fileTypes = parseJsonField(req.body?.fileTypes, 'file types');
    } catch (jsonErr) {
      return res.status(400).json({ error: jsonErr.message });
    }

    const requestedFy = req.body?.fyStartYear ? Number(req.body.fyStartYear) : null;
    const requestedClientName = req.body?.clientName ? String(req.body.clientName).trim() : null;
    const requestedGstin = req.body?.gstin ? String(req.body.gstin).trim().toUpperCase() : null;
    const tolerance =
      req.body?.tolerance !== undefined && req.body?.tolerance !== ''
        ? Number(req.body.tolerance)
        : DEFAULT_TOLERANCE;

    const portalInputs = [];
    const booksInputs = [];
    const seenUploadKeys = new Map();
    const duplicateFiles = [];

    for (const file of uploadedFiles) {
      const buffer = await readFile(file.path);
      const fileName = file.originalname;
      const uploadKey = `${fileName}::${file.size}`;
      seenUploadKeys.set(uploadKey, (seenUploadKeys.get(uploadKey) || 0) + 1);
      if (seenUploadKeys.get(uploadKey) === 2) {
        duplicateFiles.push(fileName);
      }

      let detectedType = fileTypes[fileName];
      if (!detectedType) {
        try {
          const inspection = inspectBuffer(buffer, fileName);
          detectedType = inspection.fileTypeGuess.type;
        } catch (err) {
          const status = err instanceof UnsupportedFileError ? 415 : 400;
          return res.status(status).json({ error: toPlainErrorMessage(err, fileName) });
        }
      }

      const item = {
        buffer,
        fileName,
        fileType: detectedType,
        mapping: mappings[fileName],
      };

      if (detectedType === 'Books') {
        booksInputs.push(item);
      } else {
        portalInputs.push(item);
      }
    }

    const portalMerged = mergePortalFiles(portalInputs, {
      fyStartYear: requestedFy,
      gstin: requestedGstin,
    });

    const booksResults = [];
    const booksNeedsMapping = [];
    for (const bItem of booksInputs) {
      const parsedBooks = parseBooksFile(bItem.buffer, bItem.fileName, {
        fyStartYear: requestedFy,
        mapping: bItem.mapping,
      });
      if (parsedBooks.needsMapping) {
        booksNeedsMapping.push(parsedBooks);
      } else {
        booksResults.push(parsedBooks);
      }
    }

    const filesNeedingMapping = [
      ...(portalMerged.needsMappingFiles || []),
      ...booksNeedsMapping,
    ];

    if (filesNeedingMapping.length > 0) {
      return res.status(200).json({
        needsMapping: true,
        filesNeedingMapping,
      });
    }

    // Merge Books data into the unified 12-month FY payload
    const mergedPayload = {
      ...portalMerged,
      fyStartYear:
        requestedFy ||
        portalMerged.fyStartYear ||
        booksResults.find((b) => b.fyStartYear)?.fyStartYear ||
        new Date().getFullYear(),
      clientName: requestedClientName || null,
      gstin:
        requestedGstin ||
        portalMerged.gstin ||
        booksResults.find((b) => b.gstin)?.gstin ||
        null,
    };

    for (const bRes of booksResults) {
      for (let i = 0; i < 12; i++) {
        const bm = bRes.months[i];
        const target = mergedPayload.months[i];
        if (bm.salesBooks !== null) target.salesBooks = bm.salesBooks;
        if (bm.dutyBooks !== null) target.dutyBooks = bm.dutyBooks;
        if (bm.itcBooks !== null) target.itcBooks = bm.itcBooks;
        if (bm.paidThroughBankBooks !== null) target.paidThroughBankBooks = bm.paidThroughBankBooks;
        if (bm.rcmBooks !== null) target.rcmBooks = bm.rcmBooks;
        if (bm.taxBooks !== null) target.taxBooks = bm.taxBooks;
      }
      if (bRes.openingCreditBooks !== null) {
        mergedPayload.openingCredit.books = bRes.openingCreditBooks;
      }
      if (bRes.turnoverBooks) {
        for (const k of ['sales', 'trading', 'saleReturn', 'rateDiff', 'interestOnSales']) {
          if (bRes.turnoverBooks[k] !== null) {
            mergedPayload.turnover.books[k] = bRes.turnoverBooks[k];
          }
        }
      }
    }

    const validatedPayload = fyReconciliationSchema.parse(mergedPayload);
    const summary = reconcileFy(validatedPayload, { tolerance });

    return res.status(200).json({
      needsMapping: false,
      payload: validatedPayload,
      summary,
      flags: {
        ...portalMerged.flags,
        duplicateFiles,
      },
    });
  } catch (err) {
    return res.status(400).json({
      error: toPlainErrorMessage(err),
    });
  } finally {
    await cleanupUploadedFiles(uploadedFiles);
  }
});

/**
 * POST /api/reconcile/export
 * Exports the final .xlsx either as a browser download or directly to a user-specified folder.
 * Never overwrites an existing file in `outputDir` unless `overwrite: true` is explicitly passed.
 */
router.post('/export', async (req, res) => {
  try {
    const { payload, outputDir, fileName, overwrite = false } = req.body || {};

    if (!payload) {
      return res.status(400).json({
        error: 'No reconciliation data was provided to export.',
      });
    }

    const parsed = fyReconciliationSchema.safeParse(payload);
    if (!parsed.success) {
      return res.status(400).json({
        error: 'The reconciliation data is incomplete or invalid. Please re-run reconciliation before exporting.',
      });
    }

    const fyStart = parsed.data.fyStartYear;
    const fyEndShort = String((fyStart + 1) % 100).padStart(2, '0');
    const rawName = fileName ? basename(String(fileName).trim()) : `GST_Reconciliation_FY_${fyStart}-${fyEndShort}.xlsx`;
    const safeFileName = rawName.toLowerCase().endsWith('.xlsx') ? rawName : `${rawName}.xlsx`;

    // Save directly to user-entered folder path
    if (outputDir !== undefined && outputDir !== null && String(outputDir).trim() !== '') {
      const resolvedDir = resolve(String(outputDir).trim());

      if (existsSync(resolvedDir)) {
        const info = await stat(resolvedDir);
        if (!info.isDirectory()) {
          return res.status(400).json({
            error: `The path "${resolvedDir}" is a file, not a folder. Please enter a valid folder path.`,
          });
        }
      }

      const targetPath = join(resolvedDir, safeFileName);
      if (existsSync(targetPath) && overwrite !== true) {
        return res.status(409).json({
          code: 'FILE_EXISTS',
          requiresConfirmation: true,
          targetPath,
          fileName: safeFileName,
          error: `A file named "${safeFileName}" already exists in "${resolvedDir}". Confirm overwrite to replace it.`,
        });
      }

      await writeReconciliationFile(parsed.data, targetPath);
      return res.status(200).json({
        ok: true,
        savedPath: targetPath,
        fileName: safeFileName,
      });
    }

    // Browser Save As download
    const buffer = await generateReconciliationWorkbook(parsed.data);
    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader('Content-Disposition', `attachment; filename="${safeFileName}"`);
    return res.status(200).send(buffer);
  } catch (err) {
    return res.status(500).json({
      error: `Could not export the Excel workbook: ${err.message}`,
    });
  }
});

export default router;
