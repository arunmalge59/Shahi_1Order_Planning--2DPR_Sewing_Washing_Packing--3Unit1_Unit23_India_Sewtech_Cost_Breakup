require('dotenv').config();
const express = require('express');
const cors = require('cors');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const { execFile } = require('child_process');

const db = require('./db');

const app = express();
const PYTHON_BIN = process.env.PYTHON_BIN || 'python3';
const RECALC_SCRIPT = process.env.RECALC_SCRIPT || ''; // optional LibreOffice recalc.py

const UPLOAD_DIR = path.join(__dirname, '..', 'uploads');
const OUTPUT_DIR = path.join(__dirname, '..', 'outputs');

[UPLOAD_DIR, OUTPUT_DIR].forEach((d) => {
  if (!fs.existsSync(d)) fs.mkdirSync(d, { recursive: true });
});

const allowedOrigins = [
  'https://adidas-dpr-frontend-wzur.onrender.com',
  'http://localhost:4200',
  'http://127.0.0.1:4200',
  process.env.FRONTEND_URL,
].filter(Boolean);

app.use(
  cors({
    origin: (origin, callback) => {
      if (!origin || allowedOrigins.includes(origin)) {
        return callback(null, true);
      }
      return callback(new Error(`Origin ${origin} not allowed by CORS`));
    },
    methods: ['GET', 'POST', 'PUT', 'DELETE', 'OPTIONS'],
    allowedHeaders: ['Content-Type', 'Authorization', 'Accept', 'Origin', 'X-Requested-With'],
    credentials: true,
  })
);
app.use(express.json({ limit: '256kb' }));

const upload = multer({
  dest: UPLOAD_DIR,
  limits: { fileSize: 25 * 1024 * 1024 }, // 25MB
  fileFilter: (req, file, cb) => {
    const ok = /\.(xlsx|xls)$/i.test(file.originalname);
    cb(ok ? null : new Error('Only .xlsx or .xls files are allowed.'), ok);
  },
});

app.get('/health', (req, res) => {
  res.status(200).json({ status: 'ok', uptime: process.uptime(), timestamp: new Date().toISOString() });
});

app.get('/api/health', async (req, res) => {
  res.status(200).json({ ok: true, database: await db.isAvailable() });
});

app.get('/api/jobs', async (req, res) => {
  res.json({ jobs: await db.listRecentJobs() });
});

// In-memory map of planId -> generated workbook paths on disk. This lets
// step 2 (upload the linewise performance report) find the exact workbook
// that step 1 (upload Book1) produced, without needing the client to
// re-upload it. Independent of MySQL so this works even if the DB
// is unreachable.
const planFiles = new Map();
const unit23SummaryReviews = new Map();

app.post('/api/process', (req, res) => {
  upload.single('file')(req, res, async (uploadErr) => {
    if (uploadErr) {
      return res.status(400).json({ error: uploadErr.message });
    }
    if (!req.file) {
      return res.status(400).json({ error: 'No file uploaded.' });
    }

    const inputWithExt = req.file.path + path.extname(req.file.originalname);
    fs.renameSync(req.file.path, inputWithExt);

    const planId = `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
    let jobId = await db.createJob(req.file.originalname, planId);
    const outFileName = `Generated_Plan_Vs_Actuals_${planId}.xlsx`;
    const outputPath = path.join(OUTPUT_DIR, outFileName);
    const scriptPath = path.join(__dirname, 'generate.py');

    execFile(PYTHON_BIN, [scriptPath, inputWithExt, outputPath], async (err, stdout, stderr) => {
      fs.unlink(inputWithExt, () => {});

      if (err) {
        let details = (stderr || err.message || '').trim();
        try {
          const parsed = JSON.parse(details.split('\n').pop());
          if (parsed.error) details = parsed.error;
        } catch (_) { /* keep raw details */ }
        console.error('generate.py failed:', details);
        if (jobId == null) jobId = await db.createJob(req.file.originalname, planId);
        await db.markJobFailed(jobId, details);
        return res.status(422).json({ error: details || 'Processing failed.' });
      }

      if (!fs.existsSync(outputPath)) {
        if (jobId == null) jobId = await db.createJob(req.file.originalname, planId);
        await db.markJobFailed(jobId, 'Output file was not generated.');
        return res.status(500).json({ error: 'Output file was not generated.' });
      }

      const finish = async () => {
        let summary = {};
        try { summary = JSON.parse(stdout.trim().split('\n').pop()); } catch (_) { /* ignore */ }

        if (jobId == null) jobId = await db.createJob(req.file.originalname, planId);
        await db.markJobComplete(jobId, {
          stylesCount: summary.styles ?? null,
          rowsCount: summary.rows ?? null,
          datesCount: summary.dates ?? null,
          outputFile: outFileName,
        });

        planFiles.set(planId, { originalPath: outputPath, currentPath: outputPath, originalName: req.file.originalname, unit: 'unit1' });

        return res.json({
          success: true,
          jobId,
          planId,
          downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(req.file.originalname)}`,
          summary,
        });
      };

      if (RECALC_SCRIPT && fs.existsSync(RECALC_SCRIPT)) {
        execFile(PYTHON_BIN, [RECALC_SCRIPT, outputPath, '60'], () => finish());
      } else {
        finish();
      }
    });
  });
});

// Step 1.5: upload an Order Sheet to aggregate order summary (Style, X-fty, Qty, Sewing, Wash, Pack)
// into the workbook that /api/process generated for the given planId.
app.post('/api/fill-order-summary/:planId', (req, res) => {
  upload.single('file')(req, res, async (uploadErr) => {
    if (uploadErr) {
      return res.status(400).json({ error: uploadErr.message });
    }
    if (!req.file) {
      return res.status(400).json({ error: 'No file uploaded.' });
    }

    const { planId } = req.params;
    const planRecord = planFiles.get(planId);
    const sourcePath = planRecord?.currentPath;
    if (!sourcePath || !fs.existsSync(sourcePath)) {
      fs.unlink(req.file.path, () => {});
      return res.status(404).json({
        error: 'Could not find the generated workbook for this session. Please process your Book1 file again first.',
      });
    }

    const inputWithExt = req.file.path + path.extname(req.file.originalname);
    fs.renameSync(req.file.path, inputWithExt);

    const outFileName = `Generated_Plan_Vs_Actuals_${planId}_orders_${Date.now()}.xlsx`;
    const outputPath = path.join(OUTPUT_DIR, outFileName);
    const scriptPath = path.join(__dirname, 'fill_order_summary.py');

    execFile(PYTHON_BIN, [scriptPath, sourcePath, inputWithExt, outputPath], (err, stdout, stderr) => {
      fs.unlink(inputWithExt, () => {});

      if (err) {
        let details = (stderr || err.message || '').trim();
        try {
          const parsed = JSON.parse(details.split('\n').pop());
          if (parsed.error) details = parsed.error;
        } catch (_) { /* keep raw details */ }
        console.error('fill_order_summary.py failed:', details);
        return res.status(422).json({ error: details || 'Processing failed.' });
      }

      if (!fs.existsSync(outputPath)) {
        return res.status(500).json({ error: 'Output file was not generated.' });
      }

      let summary = {};
      try { summary = JSON.parse(stdout.trim().split('\n').pop()); } catch (_) { /* ignore */ }

      planFiles.set(planId, { ...planRecord, currentPath: outputPath });

      const origName = planRecord?.originalName || 'Plan_Vs_Actuals_Style_wise.xlsx';
      return res.json({
        success: true,
        downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(origName)}`,
        summary,
      });
    });
  });
});

// Step 2: upload a linewise performance report to fill Sewing Actuals into
// the workbook that /api/process generated for the given planId.
app.post('/api/fill-actuals/:planId', (req, res) => {
  upload.single('file')(req, res, async (uploadErr) => {
    if (uploadErr) {
      return res.status(400).json({ error: uploadErr.message });
    }
    if (!req.file) {
      return res.status(400).json({ error: 'No file uploaded.' });
    }

    const { planId } = req.params;
    const planRecord = planFiles.get(planId);
    const sourcePath = planRecord?.currentPath;
    if (!sourcePath || !fs.existsSync(sourcePath)) {
      fs.unlink(req.file.path, () => {});
      return res.status(404).json({
        error: 'Could not find the generated workbook for this session. Please process your Book1 file again first.',
      });
    }

    const inputWithExt = req.file.path + path.extname(req.file.originalname);
    fs.renameSync(req.file.path, inputWithExt);

    const outFileName = `Plan_Vs_Actuals_Style_wise_updated_${Date.now()}.xlsx`;
    const outputPath = path.join(OUTPUT_DIR, outFileName);
    const scriptName = planRecord.unit === 'unit23' ? 'fill_unit23_sewing.py' : 'fill_actuals.py';
    const scriptPath = path.join(__dirname, scriptName);

    const args = [scriptPath, sourcePath, inputWithExt, outputPath];
    if (planRecord.unit === 'unit1') args.push('--unit1-season-suffix');

    execFile(PYTHON_BIN, args, (err, stdout, stderr) => {
      fs.unlink(inputWithExt, () => {});

      if (err) {
        let details = (stderr || err.message || '').trim();
        try {
          const parsed = JSON.parse(details.split('\n').pop());
          if (parsed.error) details = parsed.error;
        } catch (_) { /* keep raw details */ }
        console.error(`${scriptName} failed:`, details);
        return res.status(422).json({ error: details || 'Processing failed.' });
      }

      if (!fs.existsSync(outputPath)) {
        return res.status(500).json({ error: 'Output file was not generated.' });
      }

      let summary = {};
      try { summary = JSON.parse(stdout.trim().split('\n').pop()); } catch (_) { /* ignore */ }
      if (planRecord.unit === 'unit23' && Array.isArray(summary.unwrittenRecords)) {
        summary.unwrittenRecords = summary.unwrittenRecords.map((record) => ({
          ...record,
          file: req.file.originalname,
        }));
      }

      planFiles.set(planId, { ...planRecord, currentPath: outputPath });

      const origName = planRecord?.originalName || 'Plan_Vs_Actuals_Style_wise.xlsx';
      return res.json({
        success: true,
        downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(origName)}`,
        summary,
      });
    });
  });
});

// Direct fill-actuals endpoint for daily performance updates (Sewing and/or Wash & Pack)
app.post('/api/fill-actuals-direct', (req, res) => {
  upload.any()(req, res, async (uploadErr) => {
    if (uploadErr) {
      return res.status(400).json({ error: uploadErr.message });
    }
    const files = Array.isArray(req.files) ? req.files : [];
    const wbFile = files.find((f) => f.fieldname === 'workbook') || files[0];
    const sewingFile = files.find((f) => f.fieldname === 'sewingReport' || f.fieldname === 'report');
    const summaryFile = files.find((f) => f.fieldname === 'summaryReport');
    const wpFile = files.find((f) => f.fieldname === 'washPackReport');

    if (!wbFile) {
      files.forEach((f) => fs.unlink(f.path, () => {}));
      return res.status(400).json({ error: 'Please upload existing workbook.' });
    }

    const wbExt = wbFile.path + path.extname(wbFile.originalname);
    fs.renameSync(wbFile.path, wbExt);

    const sewingExt = sewingFile ? sewingFile.path + path.extname(sewingFile.originalname) : null;
    if (sewingFile && sewingExt) fs.renameSync(sewingFile.path, sewingExt);
    const wpExt = wpFile ? wpFile.path + path.extname(wpFile.originalname) : null;
    if (wpFile && wpExt) fs.renameSync(wpFile.path, wpExt);

    const outFileName = `Plan_Vs_Actuals_Style_wise_updated_${Date.now()}.xlsx`;
    const outputPath = path.join(OUTPUT_DIR, outFileName);

    const cleanup = () => {
      fs.unlink(wbExt, () => {});
      if (sewingExt) fs.unlink(sewingExt, () => {});
      if (wpExt) fs.unlink(wpExt, () => {});
    };

    const runScript = (scriptName, inputWb, reportFile, targetOut, extraArgs = []) => {
      return new Promise((resolve, reject) => {
        const scriptPath = path.join(__dirname, scriptName);
        execFile(PYTHON_BIN, [scriptPath, inputWb, reportFile, targetOut, ...extraArgs], (err, stdout, stderr) => {
          if (err) {
            let details = (stderr || err.message || '').trim();
            try {
              const parsed = JSON.parse(details.split('\n').pop());
              if (parsed.error) details = parsed.error;
            } catch (_) {}
            return reject(new Error(details || `${scriptName} processing failed.`));
          }
          let summary = {};
          try { summary = JSON.parse(stdout.trim().split('\n').pop()); } catch (_) {}
          resolve(summary);
        });
      });
    };

    try {
      let currentSource = wbExt;
      let combinedSummary = { sheetsUpdated: 0, cellsFilled: 0, warnings: 0 };
      if (sewingExt) {
        const intermediatePath = path.join(OUTPUT_DIR, `temp_sewing_${Date.now()}.xlsx`);
        const sSummary = await runScript('fill_actuals.py', currentSource, sewingExt, intermediatePath, ['--unit1-season-suffix']);
        if (!Number.isInteger(Number(sSummary.cellsFilled)) || sSummary.cellsFilled < 0) {
          throw new Error('The Unit 23 Sewing processor returned an invalid result.');
        }
        if ((sSummary.cellsFilled || 0) === 0 && (sSummary.unmatchedStyles || []).length > 0) {
          throw new Error(`The Unit 23 Sewing report did not match any destination styles: ${(sSummary.unmatchedStyles || []).slice(0, 10).join(', ')}`);
        }
        if ((sSummary.cellsFilled || 0) === 0) {
          throw new Error('The Unit 23 Sewing report matched no destination dates and wrote no cells.');
        }
        combinedSummary.sheetsUpdated = Math.max(combinedSummary.sheetsUpdated, sSummary.sheetsUpdated || 0);
        combinedSummary.cellsFilled += (sSummary.cellsFilled || 0);
        combinedSummary.warnings += sSummary.warnings || 0;
        combinedSummary.sewingSummary = sSummary;
        currentSource = intermediatePath;
      }

      if (wpExt) {
        const wpSummary = await runScript(
          'fill_wash_pack.py',
          currentSource,
          wpExt,
          outputPath,
          ['--unit1-style-matching']
        );
        combinedSummary.sheetsUpdated = Math.max(combinedSummary.sheetsUpdated, wpSummary.sheetsUpdated || 0);
        combinedSummary.cellsFilled += (wpSummary.cellsFilled || 0);
        combinedSummary.warnings += wpSummary.warnings || 0;
        combinedSummary.washPackSummary = wpSummary;
        combinedSummary.unit1MatchingSummary = wpSummary.unit1MatchingSummary || null;
        combinedSummary.unmatchedStyleDetails = wpSummary.unmatchedStyleDetails || [];
        combinedSummary.dateWiseUpdateSummary = wpSummary.dateWiseUpdateSummary || [];
        if (currentSource !== wbExt && fs.existsSync(currentSource)) {
          fs.unlink(currentSource, () => {});
        }
      } else if (sewingExt) {
        fs.renameSync(currentSource, outputPath);
      } else {
        fs.copyFileSync(wbExt, outputPath);
      }

      combinedSummary.styleSheetsUpdated = combinedSummary.styleSheetsSet
        ? combinedSummary.styleSheetsSet.size
        : 0;
      delete combinedSummary.styleSheetsSet;
      cleanup();

      return res.json({
        success: true,
        downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(wbFile.originalname)}`,
        summary: combinedSummary,
      });
    } catch (err) {
      cleanup();
      return res.status(422).json({ error: err.message || 'Processing failed.' });
    }
  });
});

// Step 3: upload a Wash & Pack daily performance report for plan session
app.post('/api/fill-wash-pack/:planId', (req, res) => {
  upload.single('file')(req, res, async (uploadErr) => {
    if (uploadErr) {
      return res.status(400).json({ error: uploadErr.message });
    }
    if (!req.file) {
      return res.status(400).json({ error: 'No file uploaded.' });
    }

    const { planId } = req.params;
    const planRecord = planFiles.get(planId);
    const sourcePath = planRecord?.currentPath;
    if (!sourcePath || !fs.existsSync(sourcePath)) {
      fs.unlink(req.file.path, () => {});
      return res.status(404).json({
        error: 'Could not find the generated workbook for this session. Please process your Book1 file again first.',
      });
    }

    const inputWithExt = req.file.path + path.extname(req.file.originalname);
    fs.renameSync(req.file.path, inputWithExt);

    const outFileName = `Plan_Vs_Actuals_Style_wise_updated_${Date.now()}.xlsx`;
    const outputPath = path.join(OUTPUT_DIR, outFileName);
    const scriptPath = path.join(__dirname, 'fill_wash_pack.py');

    const args = [scriptPath, sourcePath, inputWithExt, outputPath];
    if (planRecord.unit === 'unit1') args.push('--unit1-style-matching');

    execFile(PYTHON_BIN, args, (err, stdout, stderr) => {
      fs.unlink(inputWithExt, () => {});

      if (err) {
        let details = (stderr || err.message || '').trim();
        try {
          const parsed = JSON.parse(details.split('\n').pop());
          if (parsed.error) details = parsed.error;
        } catch (_) { /* keep raw details */ }
        console.error('fill_wash_pack.py failed:', details);
        return res.status(422).json({ error: details || 'Processing failed.' });
      }

      if (!fs.existsSync(outputPath)) {
        return res.status(500).json({ error: 'Output file was not generated.' });
      }

      let summary = {};
      try { summary = JSON.parse(stdout.trim().split('\n').pop()); } catch (_) { /* ignore */ }

      planFiles.set(planId, { ...planRecord, currentPath: outputPath });

      const origName = planRecord?.originalName || 'Plan_Vs_Actuals_Style_wise.xlsx';
      return res.json({
        success: true,
        downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(origName)}`,
        summary,
      });
    });
  });
});

// Direct Daily Wash & Pack Actuals Upload Endpoint
app.post('/api/fill-wash-pack-direct', (req, res) => {
  upload.any()(req, res, async (uploadErr) => {
    if (uploadErr) {
      return res.status(400).json({ error: uploadErr.message });
    }
    const files = Array.isArray(req.files) ? req.files : [];
    const wbFile = files.find((f) => f.fieldname === 'workbook') || files[0];
    const rptFile = files.find((f) => f.fieldname === 'report' || f.fieldname === 'washPackReport');

    if (!wbFile) {
      files.forEach((f) => fs.unlink(f.path, () => {}));
      return res.status(400).json({ error: 'Please upload existing workbook.' });
    }

    const wbExt = wbFile.path + path.extname(wbFile.originalname);
    fs.renameSync(wbFile.path, wbExt);

    const outFileName = `Plan_Vs_Actuals_Style_wise_updated_${Date.now()}.xlsx`;
    const outputPath = path.join(OUTPUT_DIR, outFileName);

    // If only workbook uploaded (no report), return workbook unchanged
    if (!rptFile) {
      fs.copyFileSync(wbExt, outputPath);
      fs.unlink(wbExt, () => {});
      return res.json({
        success: true,
        downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(wbFile.originalname)}`,
        summary: { sheetsUpdated: 0, cellsFilled: 0 },
      });
    }

    const rptExt = rptFile.path + path.extname(rptFile.originalname);
    fs.renameSync(rptFile.path, rptExt);

    const scriptPath = path.join(__dirname, 'fill_wash_pack.py');

    execFile(PYTHON_BIN, [scriptPath, wbExt, rptExt, outputPath], (err, stdout, stderr) => {
      fs.unlink(wbExt, () => {});
      fs.unlink(rptExt, () => {});

      if (err) {
        let details = (stderr || err.message || '').trim();
        try {
          const parsed = JSON.parse(details.split('\n').pop());
          if (parsed.error) details = parsed.error;
        } catch (_) { /* keep raw */ }
        return res.status(422).json({ error: details || 'Processing failed.' });
      }

      let summary = {};
      try { summary = JSON.parse(stdout.trim().split('\n').pop()); } catch (_) { /* ignore */ }

      return res.json({
        success: true,
        downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(wbFile.originalname)}`,
        summary,
      });
    });
  });
});


// ==================== UNIT 23 ENDPOINTS ====================

app.post('/api/unit23/process', (req, res) => {
  upload.single('file')(req, res, async (uploadErr) => {
    if (uploadErr) {
      return res.status(400).json({ error: uploadErr.message });
    }
    if (!req.file) {
      return res.status(400).json({ error: 'No file uploaded.' });
    }

    const inputWithExt = req.file.path + path.extname(req.file.originalname);
    fs.renameSync(req.file.path, inputWithExt);

    const planId = `U23-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
    let jobId = await db.createJob(`U-23_${req.file.originalname}`, planId);
    const outFileName = `U-23_Generated_Plan_Vs_Actuals_${planId}.xlsx`;
    const outputPath = path.join(OUTPUT_DIR, outFileName);
    const scriptPath = path.join(__dirname, 'generate_unit23.py');


    execFile(PYTHON_BIN, [scriptPath, inputWithExt, outputPath], async (err, stdout, stderr) => {
      fs.unlink(inputWithExt, () => {});

      if (err) {
        let details = (stderr || err.message || '').trim();
        try {
          const parsed = JSON.parse(details.split('\n').pop());
          if (parsed.error) details = parsed.error;
        } catch (_) { /* keep raw details */ }
        console.error('Unit 23 generate.py failed:', details);
        if (jobId == null) jobId = await db.createJob(`U-23_${req.file.originalname}`, planId);
        await db.markJobFailed(jobId, details);
        return res.status(422).json({ error: details || 'Processing failed.' });
      }

      if (!fs.existsSync(outputPath)) {
        if (jobId == null) jobId = await db.createJob(`U-23_${req.file.originalname}`, planId);
        await db.markJobFailed(jobId, 'Output file was not generated.');
        return res.status(500).json({ error: 'Output file was not generated.' });
      }

      const finish = async () => {
        let summary = {};
        try { summary = JSON.parse(stdout.trim().split('\n').pop()); } catch (_) { /* ignore */ }

        if (jobId == null) jobId = await db.createJob(`U-23_${req.file.originalname}`, planId);
        await db.markJobComplete(jobId, {
          stylesCount: summary.styles ?? null,
          rowsCount: summary.rows ?? null,
          datesCount: summary.dates ?? null,
          outputFile: outFileName,
        });

        planFiles.set(planId, { originalPath: outputPath, currentPath: outputPath, originalName: req.file.originalname, unit: 'unit23' });

        return res.json({
          success: true,
          jobId,
          planId,
          downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(req.file.originalname)}`,
          summary,
        });
      };

      if (RECALC_SCRIPT && fs.existsSync(RECALC_SCRIPT)) {
        execFile(PYTHON_BIN, [RECALC_SCRIPT, outputPath, '60'], () => finish());
      } else {
        finish();
      }
    });
  });
});

app.post('/api/unit23/fill-actuals-direct', (req, res) => {
  upload.any()(req, res, async (uploadErr) => {
    if (uploadErr) {
      return res.status(400).json({ error: uploadErr.message });
    }
    const files = Array.isArray(req.files) ? req.files : [];
    const wbFile = files.find((f) => f.fieldname === 'workbook') || files[0];
    const sewingFile = files.find((f) => f.fieldname === 'sewingReport' || f.fieldname === 'report');
    const summaryFile = files.find((f) => f.fieldname === 'summaryReport');
    const itemDprReports = files
      .filter((file) => /^report_\d+$/.test(file.fieldname))
      .map((file) => {
        const index = file.fieldname.slice('report_'.length);
        return {
          file,
          id: req.body?.[`reportId_${index}`] || '',
          process: req.body?.[`reportProcess_${index}`] || '',
          reportDate: req.body?.[`reportDate_${index}`] || '',
          order: Number(index),
        };
      });
    const metadataReportIds = Object.keys(req.body || {})
      .filter((key) => /^reportId_\d+$/.test(key))
      .map((key) => key.slice('reportId_'.length));
    const incompleteReportIds = metadataReportIds.filter((index) => !files.some((file) => file.fieldname === `report_${index}`));

    console.log('[Unit23] multipart reports:', {
      files: files.filter((file) => /^report_\d+$/.test(file.fieldname)).length,
      metadataIds: metadataReportIds.length,
      associations: itemDprReports.map(({ id, process, reportDate }) => ({ id, process, reportDate }))
    });

    if (metadataReportIds.length > 0 && incompleteReportIds.length > 0) {
      files.forEach((file) => fs.unlink(file.path, () => {}));
      return res.status(400).json({
        error: `Report file is missing for upload metadata: ${incompleteReportIds.join(', ')}.`
      });
    }
    if (metadataReportIds.length !== itemDprReports.length) {
      files.forEach((file) => fs.unlink(file.path, () => {}));
      return res.status(400).json({
        error: 'One or more Washing/Packing files are missing their upload metadata.'
      });
    }

    if (!wbFile) {
      files.forEach((f) => fs.unlink(f.path, () => {}));
      return res.status(400).json({ error: 'Please upload existing workbook.' });
    }

    const invalidDprReport = itemDprReports.find(({ id, process, reportDate }) => {
      if (!id || !['washing', 'packing'].includes(process) || !/^\d{4}-\d{2}-\d{2}$/.test(reportDate)) return true;
      const [year, month, day] = reportDate.split('-').map(Number);
      const parsedDate = new Date(Date.UTC(year, month - 1, day));
      return parsedDate.getUTCFullYear() !== year ||
        parsedDate.getUTCMonth() !== month - 1 ||
        parsedDate.getUTCDate() !== day;
    });
    if (invalidDprReport) {
      files.forEach((f) => fs.unlink(f.path, () => {}));
      return res.status(400).json({
        error: `Select a valid report date for DPR file "${invalidDprReport.file.originalname}".`,
      });
    }
    const ids = itemDprReports.map(({ id }) => id);
    if (new Set(ids).size !== ids.length) {
      files.forEach((f) => fs.unlink(f.path, () => {}));
      return res.status(400).json({ error: 'Every Washing and Packing report must have a unique upload ID.' });
    }
    const wbExt = wbFile.path + path.extname(wbFile.originalname);
    fs.renameSync(wbFile.path, wbExt);

    const sewingExt = sewingFile ? sewingFile.path + path.extname(sewingFile.originalname) : null;
    if (sewingFile && sewingExt) fs.renameSync(sewingFile.path, sewingExt);
    const summaryExt = summaryFile ? summaryFile.path + path.extname(summaryFile.originalname) : null;
    if (summaryFile && summaryExt) fs.renameSync(summaryFile.path, summaryExt);

    const dprExts = itemDprReports.map(({ file }) => {
      const fileWithExt = file.path + path.extname(file.originalname);
      fs.renameSync(file.path, fileWithExt);
      return fileWithExt;
    });

    const outFileName = `U-23_Plan_Vs_Actuals_Style_wise_updated_${Date.now()}.xlsx`;
    const outputPath = path.join(OUTPUT_DIR, outFileName);
    const temporaryPaths = [];

    const cleanup = () => {
      fs.unlink(wbExt, () => {});
      if (sewingExt) fs.unlink(sewingExt, () => {});
      if (summaryExt) fs.unlink(summaryExt, () => {});
      dprExts.forEach((filePath) => fs.unlink(filePath, () => {}));
      temporaryPaths.forEach((filePath) => fs.unlink(filePath, () => {}));
    };

    const runScript = (scriptName, inputWb, reportFile, targetOut, extraArgs = []) => {
      return new Promise((resolve, reject) => {
        const scriptPath = path.join(__dirname, scriptName);
        const args = [scriptPath, inputWb, reportFile, targetOut];
        if (Array.isArray(extraArgs)) args.push(...extraArgs);
        else if (extraArgs) args.push(extraArgs);

        execFile(PYTHON_BIN, args, (err, stdout, stderr) => {
          if (err) {
            let details = (stderr || err.message || '').trim();
            try {
              const parsed = JSON.parse(details.split('\n').pop());
              if (parsed.error) details = parsed.error;
            } catch (_) {}
            return reject(new Error(details || `${scriptName} processing failed.`));
          }
          let summary = {};
          try { summary = JSON.parse(stdout.trim().split('\n').pop()); } catch (_) {}
          if (!summary.success || !summary.process) {
            return reject(new Error((stderr || '').trim() || `No valid processor result returned by ${scriptName}.`));
          }
          resolve(summary);
        });
      });
    };

    try {
      let currentSource = wbExt;
      let combinedSummary = {
        sheetsUpdated: 0,
        cellsFilled: 0,
        unwrittenRecords: [],
        replacedReports: [],
      };
      let confirmedMappingPath = null;

      if (summaryExt && !req.body?.summaryMapping) {
        const reviewPath = path.join(OUTPUT_DIR, `temp_summary_review_${Date.now()}.xlsx`);
        temporaryPaths.push(reviewPath);
        const review = await runScript(
          'fill_unit23_summary.py',
          wbExt,
          summaryExt,
          reviewPath,
          ['--review']
        );
        const workbookFingerprint = crypto.createHash('sha256').update(fs.readFileSync(wbExt)).digest('hex');
        const reportFingerprint = crypto.createHash('sha256').update(fs.readFileSync(summaryExt)).digest('hex');
        const reviewToken = crypto.randomBytes(24).toString('hex');
        unit23SummaryReviews.set(reviewToken, {
          workbookFingerprint,
          reportFingerprint,
          destinationIdentifiers: review.destinationIdentifiers || [],
          expiresAt: Date.now() + 30 * 60 * 1000,
        });
        cleanup();
        return res.json({
          success: true,
          requiresSummaryMapping: true,
          reviewToken,
          review: {
            destinations: review.destinations || [],
            candidateAllocations: review.candidateAllocations || [],
            ambiguousAllocations: review.ambiguousAllocations || [],
            unresolvedMappings: review.unresolvedMappings || [],
          },
        });
      }

      if (sewingExt) {
        const intermediatePath = path.join(OUTPUT_DIR, `temp_sewing_${Date.now()}.xlsx`);
        temporaryPaths.push(intermediatePath);
        const sSummary = await runScript('fill_unit23_sewing.py', currentSource, sewingExt, intermediatePath);
        combinedSummary.sheetsUpdated = Math.max(combinedSummary.sheetsUpdated, sSummary.sheetsUpdated || 0);
        combinedSummary.cellsFilled += (sSummary.cellsFilled || 0);
        combinedSummary.sewingFilesProcessed = 1;
        combinedSummary.sewingCellsWritten = sSummary.cellsFilled || 0;
        combinedSummary.unwrittenRecords.push(
          ...(sSummary.unwrittenRecords || []).map((record) => ({
            ...record,
            process: 'sewing',
            file: sewingFile.originalname,
          }))
        );
        combinedSummary.styleSheetsSet = new Set([
          ...(combinedSummary.styleSheetsSet || []),
          ...(sSummary.styleSheetsUpdated || [])
        ]);
        combinedSummary.unmatchedStyles = [
          ...(combinedSummary.unmatchedStyles || []),
          ...(sSummary.unmatchedStyles || [])
        ];
        currentSource = intermediatePath;
      }

      if (summaryExt && !req.body?.summaryMapping) {
        const reviewPath = path.join(OUTPUT_DIR, `temp_summary_review_${Date.now()}.xlsx`);
        temporaryPaths.push(reviewPath);
        const review = await runScript(
          'fill_unit23_summary.py',
          wbExt,
          summaryExt,
          reviewPath,
          ['--review']
        );
        const workbookFingerprint = crypto.createHash('sha256').update(fs.readFileSync(wbExt)).digest('hex');
        const reportFingerprint = crypto.createHash('sha256').update(fs.readFileSync(summaryExt)).digest('hex');
        const reviewToken = crypto.randomBytes(24).toString('hex');
        unit23SummaryReviews.set(reviewToken, {
          workbookFingerprint,
          reportFingerprint,
          destinationIdentifiers: review.destinationIdentifiers || [],
          expiresAt: Date.now() + 30 * 60 * 1000,
        });
        cleanup();
        return res.json({
          success: true,
          requiresSummaryMapping: true,
          reviewToken,
          review: {
            destinations: review.destinations || [],
            candidateAllocations: review.candidateAllocations || [],
            ambiguousAllocations: review.ambiguousAllocations || [],
            unresolvedMappings: review.unresolvedMappings || [],
          },
        });
      }

      if (summaryExt) {
        const reviewToken = String(req.body?.summaryReviewToken || '');
        const review = unit23SummaryReviews.get(reviewToken);
        const workbookFingerprint = crypto.createHash('sha256').update(fs.readFileSync(wbExt)).digest('hex');
        const reportFingerprint = crypto.createHash('sha256').update(fs.readFileSync(summaryExt)).digest('hex');
        if (!review || review.expiresAt < Date.now() ||
            review.workbookFingerprint !== workbookFingerprint ||
            review.reportFingerprint !== reportFingerprint) {
          throw new Error('The section-5 mapping review is stale or the workbook/cumulative report changed. Please review the files again.');
        }

        let confirmedSummaryMapping;
        try {
          confirmedSummaryMapping = typeof req.body.summaryMapping === 'string'
            ? JSON.parse(req.body.summaryMapping)
            : req.body.summaryMapping;
        } catch (_) {
          throw new Error('The confirmed section-5 mapping is invalid JSON.');
        }
        if (!confirmedSummaryMapping || !Array.isArray(confirmedSummaryMapping.mappings) ||
            !Array.isArray(confirmedSummaryMapping.destinationIdentifiers)) {
          throw new Error('Confirmed section-5 mappings and destination identifiers are required.');
        }
        if (confirmedSummaryMapping.mappings.length === 0) {
          throw new Error('At least one confirmed section-5 destination mapping is required.');
        }
        if (confirmedSummaryMapping.mappings.some((mapping) =>
          !mapping || typeof mapping.sheet !== 'string' || !Number.isInteger(Number(mapping.row)) ||
          !Array.isArray(mapping.allocationIds) || mapping.allocationIds.length === 0 ||
          mapping.allocationIds.some((allocationId) => typeof allocationId !== 'string' || !allocationId))) {
          throw new Error('Each section-5 mapping must include a valid sheet, row, and allocation ID list.');
        }

        const canonical = (items) => JSON.stringify(items.map((item) => ({
          sheet: String(item.sheet || ''),
          row: Number(item.row),
          style: String(item.style || ''),
          item: String(item.item || ''),
          xfty: String(item.xfty || ''),
          qty: String(item.qty ?? ''),
        })).sort((a, b) => `${a.sheet}:${a.row}`.localeCompare(`${b.sheet}:${b.row}`)));
        if (canonical(confirmedSummaryMapping.destinationIdentifiers) !== canonical(review.destinationIdentifiers)) {
          throw new Error('The confirmed destination rows do not match the reviewed workbook. Please review the files again.');
        }

        confirmedMappingPath = path.join(
          OUTPUT_DIR,
          `temp_summary_mapping_${Date.now()}_${crypto.randomBytes(6).toString('hex')}.json`
        );
        await fs.promises.writeFile(confirmedMappingPath, JSON.stringify(confirmedSummaryMapping), 'utf8');
        temporaryPaths.push(confirmedMappingPath);
        unit23SummaryReviews.delete(reviewToken);
      }

      if (itemDprReports.length) {
        const orderedDprReports = itemDprReports
          .map((report, index) => ({ ...report, filePath: dprExts[index] }))
          .sort((a, b) => a.reportDate.localeCompare(b.reportDate) || a.order - b.order);
        const latestReportByProcessDate = new Map();
        for (const report of orderedDprReports) {
          const key = `${report.process}:${report.reportDate}`;
          const earlier = latestReportByProcessDate.get(key);
          if (earlier) {
            combinedSummary.replacedReports.push({
              process: report.process,
              date: report.reportDate,
              replacedFile: earlier.file.originalname,
              replacementFile: report.file.originalname,
            });
          }
          latestReportByProcessDate.set(key, report);
        }

        for (let index = 0; index < orderedDprReports.length; index += 1) {
          const report = orderedDprReports[index];
          const targetOut = index === orderedDprReports.length - 1 && !summaryExt
            ? outputPath
            : path.join(OUTPUT_DIR, `temp_dpr_${Date.now()}_${index}.xlsx`);
          if (targetOut !== outputPath) temporaryPaths.push(targetOut);

          const dprSummary = await runScript(
            'fill_unit23_item_reports.py',
            currentSource,
            report.filePath,
            targetOut,
            [report.process, report.reportDate]
          );
          const reportIssues = (dprSummary.unwrittenRecords || []).map((record) => ({
            ...record,
            process: report.process,
            file: report.file.originalname,
          }));
          combinedSummary.unwrittenRecords.push(...reportIssues);
          console.log('[Unit23] processor result:', {
            process: report.process,
            date: report.reportDate,
            cellsWritten: dprSummary.cellsWritten || 0,
            sheetsUpdated: dprSummary.sheetsUpdated || 0
          });
          combinedSummary.washingFilesProcessed = combinedSummary.washingFilesProcessed || 0;
          combinedSummary.packingFilesProcessed = combinedSummary.packingFilesProcessed || 0;
          combinedSummary.washingCellsWritten = combinedSummary.washingCellsWritten || 0;
          combinedSummary.packingCellsWritten = combinedSummary.packingCellsWritten || 0;
          combinedSummary.washingFilesProcessed += report.process === 'washing' ? 1 : 0;
          combinedSummary.packingFilesProcessed += report.process === 'packing' ? 1 : 0;
          combinedSummary.washingCellsWritten += report.process === 'washing' ? (dprSummary.cellsWritten || 0) : 0;
          combinedSummary.packingCellsWritten += report.process === 'packing' ? (dprSummary.cellsWritten || 0) : 0;
          combinedSummary.unmatchedItems = [
            ...(combinedSummary.unmatchedItems || []),
            ...reportIssues.filter((record) => record.reason === 'No sheet for this item'),
          ];
          combinedSummary.ambiguousItems = [
            ...(combinedSummary.ambiguousItems || []),
            ...reportIssues.filter((record) => record.reason === 'Ambiguous item'),
          ];
          combinedSummary.missingDestinationDates = [
            ...(combinedSummary.missingDestinationDates || []),
            ...reportIssues.filter((record) => record.reason === 'Date row not found'),
          ];
          combinedSummary.styleSheetsSet = new Set([...(combinedSummary.styleSheetsSet || []), ...(dprSummary.styleSheetsUpdated || [])]);
          combinedSummary.sheetsUpdated = Math.max(combinedSummary.sheetsUpdated, dprSummary.sheetsUpdated || 0);
          combinedSummary.cellsFilled += (dprSummary.cellsWritten || 0);
          currentSource = targetOut;
        }
      } else if (sewingExt) {
        fs.renameSync(currentSource, outputPath);
      } else {
        fs.copyFileSync(wbExt, outputPath);
      }

      if (summaryExt) {
        const summaryInput = currentSource;
        const summarySummary = await runScript(
          'fill_unit23_summary.py',
          summaryInput,
          summaryExt,
          outputPath,
          ['--mapping', confirmedMappingPath]
        );
        combinedSummary.summaryReportProcessed = 1;
        combinedSummary.summaryRowsUpdated = summarySummary.summaryRowsUpdated || 0;
        combinedSummary.summaryCompletionCellsWritten = summarySummary.completionCellsWritten || 0;
        combinedSummary.summaryStyleSheetsUpdated = summarySummary.styleSheetsUpdated || [];
        combinedSummary.summaryUnmatchedGroups = summarySummary.unmatchedGroups || [];
        combinedSummary.summaryAmbiguousGroups = summarySummary.ambiguousGroups || [];
        combinedSummary.summaryUnresolvedMappings = summarySummary.unresolvedMappings || [];
        combinedSummary.summaryQuantityConflicts = summarySummary.quantityConflicts || [];
        combinedSummary.summaryAmbiguousAllocations = summarySummary.ambiguousAllocations || [];
        currentSource = outputPath;
      }

      if (combinedSummary.styleSheetsSet) {
        combinedSummary.styleSheetsUpdated = combinedSummary.styleSheetsSet.size;
        delete combinedSummary.styleSheetsSet;
      } else {
        combinedSummary.styleSheetsUpdated = 0;
      }

      cleanup();

      return res.json({
        success: true,
        downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(wbFile.originalname)}`,
        summary: combinedSummary,
      });
    } catch (err) {
      cleanup();
      return res.status(422).json({ error: err.message || 'Processing failed.' });
    }
  });
});

app.post('/api/apply-exclusions/:planId', (req, res) => {
  const { planId } = req.params;
  const planRecord = planFiles.get(planId);
  const sourcePath = planRecord?.currentPath || planRecord?.originalPath;
  if (!sourcePath || !fs.existsSync(sourcePath)) {
    return res.status(404).json({
      error: 'Could not find the generated workbook for this session. Please process your Book1 file again first.',
    });
  }

  const excludedDates = Array.isArray(req.body?.excludedDates) ? req.body.excludedDates : [];
  const invalidDate = excludedDates.find((d) => !/^\d{4}-\d{2}-\d{2}$/.test(String(d)));
  if (invalidDate) {
    return res.status(400).json({ error: `Invalid excluded date: ${invalidDate}` });
  }

  const outFileName = `Generated_Plan_Vs_Actuals_${planId}_excluded_${Date.now()}.xlsx`;
  const outputPath = path.join(OUTPUT_DIR, outFileName);
  const scriptPath = path.join(__dirname, 'apply_exclusions.py');

  execFile(PYTHON_BIN, [scriptPath, sourcePath, outputPath, JSON.stringify(excludedDates)], (err, stdout, stderr) => {
    if (err) {
      let details = (stderr || err.message || '').trim();
      try {
        const parsed = JSON.parse(details.split('\n').pop());
        if (parsed.error) details = parsed.error;
      } catch (_) { /* keep raw details */ }
      console.error('apply_exclusions.py failed:', details);
      return res.status(422).json({ error: details || 'Failed to apply exclusions.' });
    }

    if (!fs.existsSync(outputPath)) {
      return res.status(500).json({ error: 'Output file was not generated.' });
    }

    let summary = {};
    try { summary = JSON.parse(stdout.trim().split('\n').pop()); } catch (_) { /* ignore */ }

    planFiles.set(planId, { ...planRecord, currentPath: outputPath });

    const origName = planRecord?.originalName || 'Plan_Vs_Actuals_Style_wise.xlsx';
    return res.json({
      success: true,
      downloadUrl: `/api/download/${outFileName}?name=${encodeURIComponent(origName)}`,
      summary,
    });
  });
});

app.get('/api/download/:file', (req, res) => {
  const file = req.params.file;
  if (!/^[\w.-]+\.xlsx$/.test(file)) return res.status(400).send('Invalid file name.');
  const filePath = path.join(OUTPUT_DIR, file);
  if (!fs.existsSync(filePath)) return res.status(404).send('File not found or already downloaded.');

  let downloadName = req.query.name ? String(req.query.name) : file;
  downloadName = path.basename(downloadName);
  if (!/\.xlsx$/i.test(downloadName)) {
    downloadName += '.xlsx';
  }
  res.download(filePath, downloadName);
});

module.exports = app;
