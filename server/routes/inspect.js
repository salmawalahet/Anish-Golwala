import { Router } from 'express';
import multer from 'multer';
import {
  SUPPORTED_EXTENSIONS,
  UnsupportedFileError,
  inspectBuffer,
} from '../services/fileInspector.js';

const router = Router();

const upload = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: 25 * 1024 * 1024, // 25 MB per file
    files: 20,
  },
});

/**
 * POST /api/inspect
 * Accepts one or more uploaded files (.xls, .xlsx, .csv, .json) via multipart/form-data.
 * Returns file type guess, FY, months, sheets, headers, and up to 10 sample rows per sheet.
 */
router.post('/', upload.any(), (req, res) => {
  const uploadedFiles = req.files || (req.file ? [req.file] : []);

  if (uploadedFiles.length === 0) {
    return res.status(400).json({
      error: 'No files uploaded. Attach at least one .xls, .xlsx, .csv, or .json file.',
      supportedExtensions: [...SUPPORTED_EXTENSIONS],
    });
  }

  const results = [];
  const errors = [];

  for (const file of uploadedFiles) {
    try {
      const inspection = inspectBuffer(file.buffer, file.originalname);
      results.push({ ok: true, ...inspection });
    } catch (err) {
      if (err instanceof UnsupportedFileError) {
        errors.push({
          ok: false,
          fileName: file.originalname,
          statusCode: err.statusCode,
          error: err.message,
        });
      } else if (err instanceof SyntaxError) {
        errors.push({
          ok: false,
          fileName: file.originalname,
          statusCode: 400,
          error: `Invalid JSON in '${file.originalname}': ${err.message}`,
        });
      } else {
        errors.push({
          ok: false,
          fileName: file.originalname,
          statusCode: 400,
          error: `Failed to inspect '${file.originalname}': ${err.message}`,
        });
      }
    }
  }

  if (results.length === 0 && errors.length === 1) {
    return res.status(errors[0].statusCode).json(errors[0]);
  }

  const status = errors.length > 0 && results.length === 0 ? 400 : 200;
  return res.status(status).json({
    files: results,
    errors,
    ...(results.length === 1 && errors.length === 0 ? { file: results[0] } : {}),
  });
});

export default router;
