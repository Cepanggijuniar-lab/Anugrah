import express from 'express';
import fs from 'fs';
import path from 'path';
import { createServer as createViteServer } from 'vite';
import { CURRENT_SCHEMA_VERSION, createInitialStoreState } from './src/data/initialData.ts';
import type { AppStoreState } from './src/types/inventory.ts';
import { CATEGORY_META, INVENTORY_CATEGORIES } from './src/types/inventory.ts';
import {
  buildCategoryWorkbookUint8Array,
  buildWorkbookUint8Array,
} from './src/utils/workbook.ts';

const PORT = Number(process.env.PORT) || 3000;
const DATA_DIR = path.resolve(process.cwd(), 'data');
const EXPORTS_DIR = path.join(DATA_DIR, 'exports');
const STORE_JSON_PATH = path.join(DATA_DIR, 'store.json');
const MASTER_XLSX_PATH = path.join(DATA_DIR, 'Tabel_Stok_Sayuran.xlsx');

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
  // 1. Single Master Workbook (7 sheets)
  const masterBytes = await buildWorkbookUint8Array(state, 'xlsx');
  atomicWriteFile(MASTER_XLSX_PATH, masterBytes);
  atomicWriteFile(path.join(EXPORTS_DIR, 'Tabel_Stok_Dapur_Master.xlsx'), masterBytes);

  // 2. Single file per Category inside data/exports/ (overwritten in-place, zero duplicates)
  for (const cat of INVENTORY_CATEGORIES) {
    const meta = CATEGORY_META[cat];
    const catXlsx = await buildCategoryWorkbookUint8Array(state, cat, 'xlsx');
    atomicWriteFile(path.join(EXPORTS_DIR, `Stok_${meta.fileSlug}.xlsx`), catXlsx);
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
        if (!fs.existsSync(MASTER_XLSX_PATH)) {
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

async function startServer(): Promise<void> {
  const app = express();
  app.use(express.json({ limit: '10mb' }));

  const bootState = await readOrInitStore();
  // Ensure styled ExcelJS workbooks are refreshed on server boot
  await writeAllWorkbooksInPlace(bootState);

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  app.get('/api/state', async (_req, res) => {
    const state = await readOrInitStore();
    res.json(state);
  });

  app.put('/api/state', async (req, res) => {
    try {
      const body = req.body as Partial<AppStoreState>;
      if (!body || !Array.isArray(body.vegetables)) {
        res.status(400).json({ error: 'Payload stok tidak valid.' });
        return;
      }
      const current = await readOrInitStore();
      const nextState: AppStoreState = {
        schemaVersion: CURRENT_SCHEMA_VERSION,
        vegetables: body.vegetables,
        shoppingHistory: Array.isArray(body.shoppingHistory) ? body.shoppingHistory : current.shoppingHistory,
        prepRecords: Array.isArray(body.prepRecords) ? body.prepRecords : current.prepRecords,
        usageLogs: Array.isArray(body.usageLogs) ? body.usageLogs : current.usageLogs,
        lastUpdated: new Date().toISOString(),
        syncRevision: (current.syncRevision || 0) + 1,
      };
      await persistStore(nextState);
      res.json({
        ok: true,
        lastUpdated: nextState.lastUpdated,
        syncRevision: nextState.syncRevision,
        masterFile: 'data/Tabel_Stok_Sayuran.xlsx',
        exportsDir: 'data/exports/',
      });
    } catch (err) {
      console.error('Failed to persist store:', err);
      res.status(500).json({ error: 'Gagal menyimpan data ke server & file Excel.' });
    }
  });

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
        res.send(Buffer.from(bytes));
        return;
      }

      if (format === 'xls') {
        const bytes = await buildWorkbookUint8Array(state, 'xls');
        res.setHeader('Content-Type', 'application/vnd.ms-excel');
        res.setHeader('Content-Disposition', 'attachment; filename="Tabel_Stok_Dapur_Master.xls"');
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
      res.sendFile(MASTER_XLSX_PATH);
    } catch (err) {
      console.error('Excel export failed:', err);
      res.status(500).json({ error: 'Gagal mengekspor file Excel.' });
    }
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
