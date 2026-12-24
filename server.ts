import crypto from 'crypto';
import 'dotenv/config';
import express from 'express';
import fs from 'fs';
import type http from 'http';
import multer from 'multer';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  createBlankComparisonTemplateBuffer,
  populateComparisonWorkbook,
} from './server/excelBuilder.ts';
import {
  buildDrc03Checklist,
  buildGstr9RecoLines,
  buildGstr9Table9Rows,
  buildGstr9WorkingRows,
  buildTable8ReconciliationReport,
  buildVendorRecoSummary,
  runGstExtractionPipeline,
} from './server/gstExtractor.ts';
import {
  generateSampleGstr1Pdf,
  generateSampleGstr2bExcel,
  generateSampleGstr3bPdf,
  generateSampleGstr9SystemPdf,
  generateSampleTable8aExcel,
  generateSampleTallyPurchaseExcel,
  generateSampleTallySalesExcel,
} from './server/sampleGenerator.ts';
import type {
  Drc03ActionItem,
  Gstr9RecoLine,
  Gstr9SystemSummary,
  Gstr9WorkingRow,
  HsnSummaryItem,
  MonthlyGstRecord,
  ParsedSourceInfo,
  ReconciliationResponse,
  Table8aRegisterSummary,
  Table8ReconciliationReport,
  TaxLiabilityComparisonSummary,
  TransactionMismatchItem,
  VarianceFlag,
  VendorRecoSummaryItem,
} from './src/types/gst.ts';

const __filename = typeof import.meta?.url === 'string' ? fileURLToPath(import.meta.url) : '';
const __dirname = __filename ? path.dirname(__filename) : process.cwd();

export interface StartServerOptions {
  port?: number;
  host?: string;
  staticDistDir?: string;
  configFilePath?: string;
  isDesktop?: boolean;
}

function loadPersistedConfig(configFilePath?: string): void {
  if (!configFilePath) return;
  try {
    if (fs.existsSync(configFilePath)) {
      const parsed = JSON.parse(fs.readFileSync(configFilePath, 'utf8')) as { geminiApiKey?: string };
      if (parsed.geminiApiKey && !process.env.GEMINI_API_KEY) {
        process.env.GEMINI_API_KEY = parsed.geminiApiKey;
      }
    }
  } catch (err) {
    console.warn('Could not load desktop config:', err);
  }
}

function savePersistedConfig(configFilePath: string, geminiApiKey: string): void {
  const dir = path.dirname(configFilePath);
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
  const trimmed = geminiApiKey.trim();
  if (trimmed) {
    process.env.GEMINI_API_KEY = trimmed;
  } else {
    delete process.env.GEMINI_API_KEY;
  }
  fs.writeFileSync(configFilePath, JSON.stringify({ geminiApiKey: trimmed }, null, 2), 'utf8');
}

const upload = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: 50 * 1024 * 1024,
    files: 300,
    parts: 350,
  },
});

const generatedWorkbooks = new Map<
  string,
  { buffer: Buffer; fileName: string; createdAt: number }
>();

function saveWorkbookForDownload(buffer: Buffer, fileName: string): string {
  const now = Date.now();
  for (const [id, entry] of generatedWorkbooks.entries()) {
    if (now - entry.createdAt > 30 * 60 * 1000) {
      generatedWorkbooks.delete(id);
    }
  }
  const id = crypto.randomUUID();
  generatedWorkbooks.set(id, { buffer, fileName, createdAt: now });
  return id;
}

export async function startServer(options: StartServerOptions = {}): Promise<{
  app: express.Express;
  server: http.Server;
  port: number;
  url: string;
}> {
  loadPersistedConfig(options.configFilePath);
  const app = express();
  app.use(express.json({ limit: '30mb' }));

  app.get('/api/desktop-status', (_req, res) => {
    res.json({
      isDesktop: Boolean(options.isDesktop),
      hasGeminiKey: Boolean(process.env.GEMINI_API_KEY && process.env.GEMINI_API_KEY.trim()),
      canPersistConfig: Boolean(options.configFilePath),
    });
  });

  app.post('/api/desktop-config', (req, res) => {
    const rawKey = typeof req.body?.geminiApiKey === 'string' ? req.body.geminiApiKey.trim() : '';
    if (options.configFilePath) {
      savePersistedConfig(options.configFilePath, rawKey);
    } else if (rawKey) {
      process.env.GEMINI_API_KEY = rawKey;
    } else {
      delete process.env.GEMINI_API_KEY;
    }
    res.json({
      ok: true,
      hasGeminiKey: Boolean(process.env.GEMINI_API_KEY && process.env.GEMINI_API_KEY.trim()),
    });
  });

  const uploadFields = upload.fields([
    { name: 'gstr3bFiles', maxCount: 60 },
    { name: 'gstr1Files', maxCount: 60 },
    { name: 'gstr2bFiles', maxCount: 60 },
    { name: 'tallySalesFiles', maxCount: 60 },
    { name: 'tallyPurchaseFiles', maxCount: 60 },
    { name: 'tallyCreditNoteFiles', maxCount: 60 },
    { name: 'tallyDebitNoteFiles', maxCount: 60 },
    { name: 'table8aFiles', maxCount: 60 },
    { name: 'gstr9SystemFiles', maxCount: 30 },
    { name: 'taxLiabilityFiles', maxCount: 15 },
    { name: 'gstr3bPdfs', maxCount: 60 },
    { name: 'gstr1Pdfs', maxCount: 60 },
    { name: 'gstr2bExcels', maxCount: 60 },
    { name: 'tallySalesExcels', maxCount: 60 },
    { name: 'tallyPurchaseExcels', maxCount: 60 },
    { name: 'comparisonTemplate', maxCount: 1 },
  ]);

  const handleUploadFields: express.RequestHandler = (req, res, next) => {
    uploadFields(req, res, (err) => {
      if (err) {
        const multerErr = err as { code?: string; field?: string; message?: string };
        const baseMsg = err instanceof Error ? err.message : 'File upload failed.';
        const detail = multerErr.field ? ` (slot: ${multerErr.field})` : '';
        return res.status(400).json({ error: `${baseMsg}${detail}` });
      }
      next();
    });
  };

  app.post('/api/reconcile', handleUploadFields, async (req, res) => {
    try {
      const files = (req.files || {}) as Record<string, Express.Multer.File[]>;
      const targetMonthKey =
        typeof req.body?.targetMonthKey === 'string' && req.body.targetMonthKey.trim()
          ? req.body.targetMonthKey.trim()
          : 'ALL';

      const toInputFiles = (arr: Express.Multer.File[] | undefined) =>
        (arr || []).map((f) => ({
          buffer: f.buffer,
          fileName: f.originalname,
          mimeType: f.mimetype,
        }));

      const gstr3bFiles = [...toInputFiles(files.gstr3bFiles), ...toInputFiles(files.gstr3bPdfs)];
      const gstr1Files = [...toInputFiles(files.gstr1Files), ...toInputFiles(files.gstr1Pdfs)];
      const gstr2bFiles = [...toInputFiles(files.gstr2bFiles), ...toInputFiles(files.gstr2bExcels)];
      const tallySalesFiles = [...toInputFiles(files.tallySalesFiles), ...toInputFiles(files.tallySalesExcels)];
      const tallyPurchaseFiles = [
        ...toInputFiles(files.tallyPurchaseFiles),
        ...toInputFiles(files.tallyPurchaseExcels),
      ];
      const tallyCreditNoteFiles = toInputFiles(files.tallyCreditNoteFiles);
      const tallyDebitNoteFiles = toInputFiles(files.tallyDebitNoteFiles);
      const table8aFiles = toInputFiles(files.table8aFiles);
      const gstr9SystemFiles = toInputFiles(files.gstr9SystemFiles);
      const taxLiabilityFiles = toInputFiles(files.taxLiabilityFiles);
      const templateFile = (files.comparisonTemplate || [])[0];

      if (
        gstr3bFiles.length === 0 &&
        gstr1Files.length === 0 &&
        gstr2bFiles.length === 0 &&
        tallySalesFiles.length === 0 &&
        tallyPurchaseFiles.length === 0 &&
        tallyCreditNoteFiles.length === 0 &&
        tallyDebitNoteFiles.length === 0 &&
        table8aFiles.length === 0 &&
        gstr9SystemFiles.length === 0 &&
        taxLiabilityFiles.length === 0
      ) {
        return res.status(400).json({
          error: 'Please upload at least one GST return, Portal Tax Comparison, 8A Register, GSTR-9 System file, or Tally register (Excel, CSV, or PDF).',
        });
      }

      const extraction = await runGstExtractionPipeline({
        targetMonthKey,
        gstr3bFiles,
        gstr1Files,
        gstr2bFiles,
        tallySalesFiles,
        tallyPurchaseFiles,
        tallyCreditNoteFiles,
        tallyDebitNoteFiles,
        table8aFiles,
        gstr9SystemFiles,
        taxLiabilityFiles,
      });

      const wbResult = await populateComparisonWorkbook(
        extraction.months,
        templateFile?.buffer,
        templateFile?.originalname,
        {
          gstr9System: extraction.gstr9System,
          table8aRegister: extraction.table8aRegister,
          gstr9RecoLines: extraction.gstr9RecoLines,
          variances: extraction.variances,
          transactionMismatches: extraction.transactionMismatches,
          vendorRecoSummary: extraction.vendorRecoSummary,
          gstr9WorkingRows: extraction.gstr9WorkingRows,
          gstr9Table9Rows: extraction.gstr9Table9Rows,
          gstr9HsnOutward: extraction.gstr9HsnOutward,
          taxLiabilitySummary: extraction.taxLiabilitySummary,
          table8Reconciliation: extraction.table8Reconciliation,
          drc03Checklist: extraction.drc03Checklist,
        },
      );

      const sources: ParsedSourceInfo[] = [...extraction.sources];
      if (templateFile) {
        sources.push({
          fileType: 'comparison_template',
          fileName: templateFile.originalname,
          detectedMonths: extraction.months.map((m) => m.monthKey),
          mappedMonths: extraction.months.map((m) => m.monthKey),
          excludedMonths: [],
          targetSection: `Target Workbook "${wbResult.sheetName}" (Rows 7–88)`,
          status: 'mapped',
          details: `Preserved existing formulas & formatting on sheet "${wbResult.sheetName}"`,
        });
      }

      const outputFileName = templateFile?.originalname
        ? templateFile.originalname.replace(/\.(xlsx|xls)$/i, '') + ' - Updated.xlsx'
        : 'Comparision Sheet GST - Updated.xlsx';

      const downloadId = saveWorkbookForDownload(wbResult.buffer, outputFileName);

      const response: ReconciliationResponse = {
        targetScope: targetMonthKey,
        usedUploadedTemplate: wbResult.usedUploadedTemplate,
        templateSheetName: wbResult.sheetName,
        gstr9SheetName: wbResult.gstr9SheetName,
        table8SheetName: wbResult.table8SheetName,
        varianceSheetName: wbResult.varianceSheetName,
        transactionSheetName: wbResult.transactionSheetName,
        reversalSheetName: wbResult.reversalSheetName,
        portalComparisonSheetName: wbResult.portalComparisonSheetName,
        generatedSheets: wbResult.generatedSheets,
        months: extraction.months,
        variances: extraction.variances,
        sources,
        warnings: [...extraction.warnings, ...wbResult.warnings],
        gstr9System: extraction.gstr9System,
        table8aRegister: extraction.table8aRegister,
        gstr9RecoLines: extraction.gstr9RecoLines,
        transactionMismatches: extraction.transactionMismatches,
        vendorRecoSummary: extraction.vendorRecoSummary,
        gstr9WorkingRows: extraction.gstr9WorkingRows,
        gstr9Table9Rows: extraction.gstr9Table9Rows,
        gstr9HsnOutward: extraction.gstr9HsnOutward,
        gstr9HsnInward: extraction.gstr9HsnInward,
        taxLiabilitySummary: extraction.taxLiabilitySummary,
        table8Reconciliation: extraction.table8Reconciliation,
        drc03Checklist: extraction.drc03Checklist,
        workbookBase64:
          wbResult.buffer.length <= 2 * 1024 * 1024 ? wbResult.buffer.toString('base64') : undefined,
        downloadId,
        outputFileName,
      };

      res.json(response);
    } catch (error) {
      const statusCode =
        typeof (error as { statusCode?: unknown })?.statusCode === 'number'
          ? (error as { statusCode: number }).statusCode
          : 500;
      const message = error instanceof Error ? error.message : 'Failed to process GST & Tally files.';
      console.warn(`Reconciliation warning (${statusCode}): ${message}`);
      res.status(statusCode >= 400 && statusCode < 600 ? statusCode : 500).json({ error: message });
    }
  });

  app.post('/api/export-edited', upload.single('comparisonTemplate'), async (req, res) => {
    try {
      const rawMonths = req.body?.months;
      const months: MonthlyGstRecord[] =
        typeof rawMonths === 'string' ? JSON.parse(rawMonths) : rawMonths;

      const parseOpt = <T,>(raw: unknown): T | undefined => {
        if (!raw) return undefined;
        return typeof raw === 'string' ? (JSON.parse(raw) as T) : (raw as T);
      };

      const gstr9System = parseOpt<Gstr9SystemSummary | null>(req.body?.gstr9System) ?? null;
      const table8aRegister = parseOpt<Table8aRegisterSummary | null>(req.body?.table8aRegister) ?? null;
      const rawRecoLines = parseOpt<Gstr9RecoLine[]>(req.body?.gstr9RecoLines);
      const variances = parseOpt<VarianceFlag[]>(req.body?.variances);
      const transactionMismatches = parseOpt<TransactionMismatchItem[]>(req.body?.transactionMismatches) ?? [];
      const rawHsnOutward = parseOpt<HsnSummaryItem[]>(req.body?.gstr9HsnOutward) ?? [];
      const taxLiabilitySummary =
        parseOpt<TaxLiabilityComparisonSummary | null>(req.body?.taxLiabilitySummary) ?? null;
      const gstr9RecoLines =
        gstr9System || table8aRegister || (rawRecoLines && rawRecoLines.length > 0)
          ? buildGstr9RecoLines(months, gstr9System, table8aRegister)
          : undefined;
      const vendorRecoSummary: VendorRecoSummaryItem[] = buildVendorRecoSummary(transactionMismatches);
      const gstr9Table9Rows = buildGstr9Table9Rows(months, gstr9System);
      const gstr9WorkingRows: Gstr9WorkingRow[] = buildGstr9WorkingRows(
        months,
        gstr9System,
        table8aRegister,
        rawHsnOutward,
        gstr9Table9Rows,
        taxLiabilitySummary,
      );
      const table8Reconciliation =
        parseOpt<Table8ReconciliationReport | null>(req.body?.table8Reconciliation) ??
        buildTable8ReconciliationReport(
          months,
          gstr9System,
          table8aRegister,
          taxLiabilitySummary,
          transactionMismatches,
        );
      const drc03Checklist: Drc03ActionItem[] = buildDrc03Checklist(
        months,
        gstr9System,
        table8aRegister,
        transactionMismatches,
        taxLiabilitySummary,
      );

      if (!Array.isArray(months) || months.length === 0) {
        return res.status(400).json({ error: 'No monthly reconciliation records supplied for export.' });
      }

      const wbResult = await populateComparisonWorkbook(
        months,
        req.file?.buffer,
        req.file?.originalname,
        {
          gstr9System,
          table8aRegister,
          gstr9RecoLines,
          variances,
          transactionMismatches,
          vendorRecoSummary,
          gstr9WorkingRows,
          gstr9Table9Rows,
          gstr9HsnOutward: rawHsnOutward,
          taxLiabilitySummary,
          table8Reconciliation,
          drc03Checklist,
        },
      );
      const outputFileName = req.file?.originalname
        ? req.file.originalname.replace(/\.(xlsx|xls)$/i, '') + ' - Updated.xlsx'
        : 'Comparision Sheet GST - Updated.xlsx';
      const downloadId = saveWorkbookForDownload(wbResult.buffer, outputFileName);

      res.json({
        workbookBase64:
          wbResult.buffer.length <= 2 * 1024 * 1024 ? wbResult.buffer.toString('base64') : undefined,
        downloadId,
        outputFileName,
        sheetName: wbResult.sheetName,
        reversalSheetName: wbResult.reversalSheetName,
        generatedSheets: wbResult.generatedSheets,
        warnings: wbResult.warnings,
      });
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Failed to build updated Excel sheet.';
      console.warn(`Export warning: ${message}`);
      res.status(500).json({ error: message });
    }
  });

  app.get('/api/download-workbook/:id', (req, res) => {
    const entry = generatedWorkbooks.get(req.params.id);
    if (!entry) {
      return res.status(404).json({ error: 'Generated workbook expired or not found. Please re-run extraction.' });
    }
    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    );
    res.setHeader(
      'Content-Disposition',
      `attachment; filename="${entry.fileName.replace(/["\r\n]/g, '')}"`,
    );
    res.send(entry.buffer);
  });

  app.get('/api/sample-template', async (_req, res) => {
    try {
      const buf = await createBlankComparisonTemplateBuffer();
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      );
      res.setHeader('Content-Disposition', 'attachment; filename="Comparision Sheet GST.xlsx"');
      res.send(buf);
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Failed to generate template.';
      res.status(500).json({ error: message });
    }
  });

  app.get('/api/sample-files/:kind', async (req, res) => {
    try {
      const { kind } = req.params;
      if (kind === 'gstr3b') {
        res.setHeader('Content-Type', 'application/pdf');
        res.setHeader('Content-Disposition', 'attachment; filename="GSTR3B_April_2025.pdf"');
        return res.send(generateSampleGstr3bPdf());
      }
      if (kind === 'gstr1') {
        res.setHeader('Content-Type', 'application/pdf');
        res.setHeader('Content-Disposition', 'attachment; filename="GSTR1_April_2025.pdf"');
        return res.send(generateSampleGstr1Pdf());
      }
      if (kind === 'gstr2b') {
        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        );
        res.setHeader('Content-Disposition', 'attachment; filename="GSTR2B_April_2025.xlsx"');
        return res.send(await generateSampleGstr2bExcel());
      }
      if (kind === 'tally-sales') {
        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        );
        res.setHeader('Content-Disposition', 'attachment; filename="Tally_Sales_Register_FY25-26.xlsx"');
        return res.send(await generateSampleTallySalesExcel());
      }
      if (kind === 'tally-purchase') {
        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        );
        res.setHeader('Content-Disposition', 'attachment; filename="Tally_Purchase_Register_FY25-26.xlsx"');
        return res.send(await generateSampleTallyPurchaseExcel());
      }
      if (kind === 'table8a') {
        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        );
        res.setHeader('Content-Disposition', 'attachment; filename="Table_8A_Register_FY25-26.xlsx"');
        return res.send(await generateSampleTable8aExcel());
      }
      if (kind === 'gstr9-system') {
        res.setHeader('Content-Type', 'application/pdf');
        res.setHeader('Content-Disposition', 'attachment; filename="GSTR9_System_Generated_FY25-26.pdf"');
        return res.send(generateSampleGstr9SystemPdf());
      }
      return res.status(404).json({ error: 'Unknown sample file type.' });
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Failed to generate sample file.';
      res.status(500).json({ error: message });
    }
  });

  app.use('/api', (_req, res) => {
    res.status(404).json({ error: 'API endpoint not found.' });
  });

  app.use((err: unknown, _req: express.Request, res: express.Response, _next: express.NextFunction) => {
    const message = err instanceof Error ? err.message : 'Unexpected server error.';
    console.warn('Express middleware error:', message);
    if (!res.headersSent) {
      res.status(500).json({ error: message });
    }
  });

  if (!options.isDesktop && process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = options.staticDistDir || path.resolve(__dirname, 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  const requestedPort = options.port !== undefined ? options.port : Number(process.env.PORT) || 3000;
  const host = options.host || (options.isDesktop ? '127.0.0.1' : '0.0.0.0');

  return await new Promise((resolve, reject) => {
    const server = app.listen(requestedPort, host, () => {
      const addr = server.address();
      const boundPort = typeof addr === 'object' && addr ? addr.port : requestedPort;
      const url = `http://127.0.0.1:${boundPort}`;
      console.log(`Server listening on http://localhost:${boundPort}`);
      resolve({ app, server, port: boundPort, url });
    });
    server.on('error', reject);
  });
}

if (!process.versions.electron && process.env.GST_EMBEDDED_SERVER !== 'true') {
  startServer().catch((err) => {
    console.error('Failed to start server:', err);
    process.exit(1);
  });
}
