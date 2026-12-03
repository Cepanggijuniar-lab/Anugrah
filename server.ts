import crypto from 'crypto';
import express from 'express';
import fs from 'fs';
import path from 'path';
import { createServer as createViteServer } from 'vite';
import { CURRENT_SCHEMA_VERSION, createInitialStoreState } from './src/data/initialData.ts';
import type { AppStoreState } from './src/types/inventory.ts';
import { CATEGORY_META, INVENTORY_CATEGORIES } from './src/types/inventory.ts';
import {
  DOCX_MIME,
  buildCategoryWordUint8Array,
  buildMasterWordUint8Array,
  buildPrepWordUint8Array,
} from './src/utils/wordExport.ts';
import {
  buildCategoryWorkbookUint8Array,
  buildWorkbookUint8Array,
} from './src/utils/workbook.ts';

const PORT = Number(process.env.PORT) || 3000;
const DATA_DIR = path.resolve(process.cwd(), 'data');
const EXPORTS_DIR = path.join(DATA_DIR, 'exports');
const STORE_JSON_PATH = path.join(DATA_DIR, 'store.json');
const MASTER_XLSX_PATH = path.join(DATA_DIR, 'Tabel_Stok_Sayuran.xlsx');
const MASTER_DOCX_PATH = path.join(EXPORTS_DIR, 'Laporan_DapurStok_Master.docx');

interface StagedDownload {
  bytes: Buffer;
  filename: string;
  mimeType: string;
  expiresAt: number;
}

const stagedDownloads = new Map<string, StagedDownload>();

function pruneStagedDownloads(): void {
  const now = Date.now();
  for (const [key, item] of stagedDownloads.entries()) {
    if (item.expiresAt <= now) {
      stagedDownloads.delete(key);
    }
  }
}

function ensureDataDirs(): void {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  if (!fs.existsSync(EXPORTS_DIR)) {
    fs.mkdirSync(EXPORTS_DIR, { recursive: true });
  }
}

function atomicWriteFile(targetPath: string, bytes: Uint8Array | string): void {
  const tmpPath = `${targetPath}.tmp`;
  if (typeof bytes === 'string') {
    fs.writeFileSync(tmpPath, bytes, 'utf-8');
  } else {
    fs.writeFileSync(tmpPath, bytes);
  }
  fs.renameSync(tmpPath, targetPath);
}

async function writeAllWorkbooksInPlace(state: AppStoreState): Promise<void> {
  ensureDataDirs();
  // 1. Single Master Excel Workbook (7 sheets)
  const masterBytes = await buildWorkbookUint8Array(state, 'xlsx');
  atomicWriteFile(MASTER_XLSX_PATH, masterBytes);
  atomicWriteFile(path.join(EXPORTS_DIR, 'Tabel_Stok_Dapur_Master.xlsx'), masterBytes);

  // 2. Single Master MS Word Report (.docx)
  const masterDocxBytes = await buildMasterWordUint8Array(state);
  atomicWriteFile(MASTER_DOCX_PATH, masterDocxBytes);

  // 3. Single Excel + Word file per Category inside data/exports/ (overwritten in-place, zero duplicates)
  for (const cat of INVENTORY_CATEGORIES) {
    const meta = CATEGORY_META[cat];
    const catXlsx = await buildCategoryWorkbookUint8Array(state, cat, 'xlsx');
    atomicWriteFile(path.join(EXPORTS_DIR, `Stok_${meta.fileSlug}.xlsx`), catXlsx);

    const catDocx = await buildCategoryWordUint8Array(state, cat);
    atomicWriteFile(path.join(EXPORTS_DIR, `Stok_${meta.fileSlug}.docx`), catDocx);
  }
}

async function readOrInitStore(): Promise<AppStoreState> {
  ensureDataDirs();
  if (fs.existsSync(STORE_JSON_PATH)) {
    try {
      const raw = fs.readFileSync(STORE_JSON_PATH, 'utf-8');
      const parsed = JSON.parse(raw) as AppStoreState;
      if (
        parsed &&
        parsed.schemaVersion === CURRENT_SCHEMA_VERSION &&
        Array.isArray(parsed.vegetables)
      ) {
        if (!fs.existsSync(MASTER_XLSX_PATH) || !fs.existsSync(MASTER_DOCX_PATH)) {
          await writeAllWorkbooksInPlace(parsed);
        }
        return parsed;
      }
    } catch {
      // Fall back to fresh schemaVersion 2 initial store
    }
  }
  const initial = createInitialStoreState();
  atomicWriteFile(STORE_JSON_PATH, JSON.stringify(initial, null, 2));
  await writeAllWorkbooksInPlace(initial);
  return initial;
}

async function persistStore(nextState: AppStoreState): Promise<AppStoreState> {
  ensureDataDirs();
  atomicWriteFile(STORE_JSON_PATH, JSON.stringify(nextState, null, 2));
  await writeAllWorkbooksInPlace(nextState);
  return nextState;
}

async function handleSaveState(
  req: express.Request,
  res: express.Response
): Promise<void> {
  try {
    let body = req.body as Partial<AppStoreState> | string;
    if (typeof body === 'string') {
      body = JSON.parse(body) as Partial<AppStoreState>;
    }
    if (!body || !Array.isArray(body.vegetables)) {
      res.status(400).json({ error: 'Payload stok tidak valid.' });
      return;
    }
    const current = await readOrInitStore();
    const nextState: AppStoreState = {
      schemaVersion: CURRENT_SCHEMA_VERSION,
      vegetables: body.vegetables,
      shoppingHistory: Array.isArray(body.shoppingHistory)
        ? body.shoppingHistory
        : current.shoppingHistory,
      prepRecords: Array.isArray(body.prepRecords) ? body.prepRecords : current.prepRecords,
      usageLogs: Array.isArray(body.usageLogs) ? body.usageLogs : current.usageLogs,
      lastUpdated: new Date().toISOString(),
      syncRevision: Math.max((current.syncRevision || 0) + 1, Number(body.syncRevision) || 1),
    };
    await persistStore(nextState);
    res.json({
      ok: true,
      lastUpdated: nextState.lastUpdated,
      syncRevision: nextState.syncRevision,
      masterFile: 'data/Tabel_Stok_Sayuran.xlsx',
      masterWordFile: 'data/exports/Laporan_DapurStok_Master.docx',
      exportsDir: 'data/exports/',
    });
  } catch (err) {
    console.error('Failed to persist store:', err);
    res.status(500).json({ error: 'Gagal menyimpan data ke server & file dokumen.' });
  }
}

async function startServer(): Promise<void> {
  const app = express();
  app.use(express.json({ limit: '30mb' }));
  app.use(express.text({ limit: '30mb', type: 'text/plain' }));

  const bootState = await readOrInitStore();
  // Ensure styled ExcelJS & Word workbooks are refreshed on server boot
  await writeAllWorkbooksInPlace(bootState);

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  app.get('/api/state', async (_req, res) => {
    const state = await readOrInitStore();
    res.json(state);
  });

  app.put('/api/state', handleSaveState);
  app.post('/api/state', handleSaveState);

  app.get('/api/export/excel', async (req, res) => {
    try {
      const format = req.query.format === 'xls' ? 'xls' : 'xlsx';
      const categoryParam = typeof req.query.category === 'string' ? req.query.category : '';
      const validCat = INVENTORY_CATEGORIES.find((c) => c === categoryParam);
      const state = await readOrInitStore();

      if (validCat) {
        const meta = CATEGORY_META[validCat];
        const bytes = await buildCategoryWorkbookUint8Array(state, validCat, format);
        res.setHeader(
          'Content-Type',
          format === 'xls'
            ? 'application/vnd.ms-excel'
            : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        );
        res.setHeader(
          'Content-Disposition',
          `attachment; filename="Stok_${meta.fileSlug}.${format}"`
        );
        res.setHeader('Cache-Control', 'no-store');
        res.send(Buffer.from(bytes));
        return;
      }

      if (format === 'xls') {
        const bytes = await buildWorkbookUint8Array(state, 'xls');
        res.setHeader('Content-Type', 'application/vnd.ms-excel');
        res.setHeader('Content-Disposition', 'attachment; filename="Tabel_Stok_Dapur_Master.xls"');
        res.setHeader('Cache-Control', 'no-store');
        res.send(Buffer.from(bytes));
        return;
      }
      if (!fs.existsSync(MASTER_XLSX_PATH)) {
        await writeAllWorkbooksInPlace(state);
      }
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader('Content-Disposition', 'attachment; filename="Tabel_Stok_Dapur_Master.xlsx"');
      res.setHeader('Cache-Control', 'no-store');
      res.sendFile(MASTER_XLSX_PATH);
    } catch (err) {
      console.error('Excel export failed:', err);
      res.status(500).json({ error: 'Gagal mengekspor file Excel.' });
    }
  });

  app.get('/api/export/word', async (req, res) => {
    try {
      const categoryParam = typeof req.query.category === 'string' ? req.query.category : '';
      const prepIdParam = typeof req.query.prepId === 'string' ? req.query.prepId : '';
      const validCat = INVENTORY_CATEGORIES.find((c) => c === categoryParam);
      const state = await readOrInitStore();

      res.setHeader('Content-Type', DOCX_MIME);
      res.setHeader('Cache-Control', 'no-store');

      if (prepIdParam) {
        const prep = state.prepRecords.find((p) => p.id === prepIdParam) ?? state.prepRecords[0];
        if (!prep) {
          res.status(404).json({ error: 'Data prep belum tersedia.' });
          return;
        }
        const safeMenu = (prep.namaMenu || 'Form_Prep').replace(/[^a-zA-Z0-9_-]+/g, '_');
        const bytes = await buildPrepWordUint8Array(prep);
        res.setHeader(
          'Content-Disposition',
          `attachment; filename="Form_Prep_${safeMenu}_${prep.tanggal || 'hari_ini'}.docx"`
        );
        res.send(Buffer.from(bytes));
        return;
      }

      if (validCat) {
        const meta = CATEGORY_META[validCat];
        const bytes = await buildCategoryWordUint8Array(state, validCat);
        res.setHeader(
          'Content-Disposition',
          `attachment; filename="Stok_${meta.fileSlug}.docx"`
        );
        res.send(Buffer.from(bytes));
        return;
      }

      const bytes = await buildMasterWordUint8Array(state);
      res.setHeader(
        'Content-Disposition',
        'attachment; filename="Laporan_DapurStok_Master.docx"'
      );
      res.send(Buffer.from(bytes));
    } catch (err) {
      console.error('Word export failed:', err);
      res.status(500).json({ error: 'Gagal mengekspor file MS Word.' });
    }
  });

  // Temporary HTTP download bridge for WebIntoApp APK WebView (PNG, JPG, PDF, client-built files)
  app.post('/api/export/stage', (req, res) => {
    try {
      pruneStagedDownloads();
      const { filename, mimeType, base64 } = req.body as {
        filename?: string;
        mimeType?: string;
        base64?: string;
      };
      if (!filename || !base64) {
        res.status(400).json({ error: 'Data file tidak lengkap.' });
        return;
      }
      const safeName = filename.replace(/[^a-zA-Z0-9._-]+/g, '_');
      const token = crypto.randomBytes(12).toString('hex');
      const bytes = Buffer.from(base64, 'base64');

      stagedDownloads.set(token, {
        bytes,
        filename: safeName,
        mimeType: mimeType || 'application/octet-stream',
        expiresAt: Date.now() + 15 * 60 * 1000,
      });

      res.json({
        url: `/api/export/staged/${token}/${encodeURIComponent(safeName)}`,
        filename: safeName,
      });
    } catch (err) {
      console.error('Stage download failed:', err);
      res.status(500).json({ error: 'Gagal menyiapkan file unduhan.' });
    }
  });

  app.get('/api/export/staged/:token/:filename', (req, res) => {
    pruneStagedDownloads();
    const item = stagedDownloads.get(req.params.token);
    if (!item) {
      res.status(404).send('File unduhan sudah kedaluwarsa, silakan tekan tombol ekspor lagi.');
      return;
    }
    res.setHeader('Content-Type', item.mimeType);
    res.setHeader('Content-Disposition', `attachment; filename="${item.filename}"`);
    res.setHeader('Content-Length', String(item.bytes.length));
    res.setHeader('Cache-Control', 'no-store');
    res.send(item.bytes);
  });

  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`DapurStok server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
