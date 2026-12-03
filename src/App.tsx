import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  BarChart3,
  Bell,
  ClipboardList,
  Download,
  Droplets,
  FileSpreadsheet,
  Flame,
  Menu,
  Package,
  Receipt,
  Share2,
  Sprout,
  X,
} from 'lucide-react';
import { DashboardView } from './components/DashboardView.tsx';
import { ExportSyncView } from './components/ExportSyncView.tsx';
import { PrepFormView } from './components/PrepFormView.tsx';
import { PrepHalfForm } from './components/PrepPrintSheet.tsx';
import { ShoppingHistoryView } from './components/ShoppingHistoryView.tsx';
import { StockTableView } from './components/StockTableView.tsx';
import { CURRENT_SCHEMA_VERSION, createInitialStoreState } from './data/initialData.ts';
import type {
  AppStoreState,
  InventoryCategory,
  PrepRecord,
  ShoppingRecord,
  UsageLogEntry,
  VegetableItem,
} from './types/inventory.ts';
import {
  CATEGORY_META,
  DEFAULT_GRAM_PER_UNIT,
  INVENTORY_CATEGORIES,
  convertUnitQty,
  formatNumber,
  getFinalStock,
  getStockStatus,
  roundNum,
} from './types/inventory.ts';
import type {
  FileSystemDirectoryHandleLike,
  FileSystemFileHandleLike,
} from './utils/fsHandles.ts';
import {
  clearDirectoryHandle,
  clearMasterFileHandle,
  ensureHandleWritePermission,
  loadDirectoryHandle,
  loadMasterFileHandle,
  loadStoreBackupIdb,
  saveDirectoryHandle,
  saveMasterFileHandle,
  saveStoreBackupIdb,
  writeBytesToFileHandle,
} from './utils/fsHandles.ts';
import {
  downloadBytesUniversal,
  isAndroidWebView,
  isInIframe,
  isMobileDevice,
} from './utils/universalDownload.ts';
import {
  DOCX_MIME,
  buildCategoryWordUint8Array,
  buildMasterWordUint8Array,
} from './utils/wordExport.ts';
import { exportPrepPrint2UpPDF } from './utils/pdfExport.ts';
import {
  buildCategoryWorkbookUint8Array,
  buildWorkbookUint8Array,
} from './utils/workbook.ts';

type WorkspaceTab = InventoryCategory | 'dashboard' | 'prep' | 'belanja' | 'ekspor';

const LOCAL_STORAGE_STATE_KEY = 'dapurstok_state_v2';
const LOCAL_STORAGE_TAB_KEY = 'dapurstok_active_tab_v2';
const XLSX_MIME =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const VALID_TABS: WorkspaceTab[] = [
  'sayuran',
  'fresh_frozen',
  'bumbu',
  'liquid',
  'dashboard',
  'prep',
  'belanja',
  'ekspor',
];

interface WindowWithFilePickers extends Window {
  showSaveFilePicker?: (options?: {
    suggestedName?: string;
    types?: Array<{
      description?: string;
      accept: Record<string, string[]>;
    }>;
  }) => Promise<FileSystemFileHandleLike>;
  showDirectoryPicker?: (options?: {
    mode?: 'read' | 'readwrite';
  }) => Promise<FileSystemDirectoryHandleLike>;
}

function getInitialTab(): WorkspaceTab {
  const hash = window.location.hash.replace('#', '') as WorkspaceTab;
  if (VALID_TABS.includes(hash)) return hash;
  try {
    const saved = localStorage.getItem(LOCAL_STORAGE_TAB_KEY) as WorkspaceTab | null;
    if (saved && VALID_TABS.includes(saved)) return saved;
  } catch {
    // Ignore
  }
  return 'sayuran';
}

function loadLocalBackupState(): AppStoreState | null {
  try {
    const raw = localStorage.getItem(LOCAL_STORAGE_STATE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as AppStoreState;
    if (
      parsed &&
      parsed.schemaVersion === CURRENT_SCHEMA_VERSION &&
      Array.isArray(parsed.vegetables)
    ) {
      return parsed;
    }
  } catch {
    // Ignore
  }
  return null;
}

function persistLocalBackup(state: AppStoreState): void {
  try {
    localStorage.setItem(LOCAL_STORAGE_STATE_KEY, JSON.stringify(state));
  } catch {
    // Ignore quota errors; IndexedDB handles full storage
  }
  void saveStoreBackupIdb(state);
}

function detectSupportsDesktopFsApi(): boolean {
  if (typeof window === 'undefined') return false;
  const win = window as WindowWithFilePickers;
  return Boolean(win.showDirectoryPicker && !isMobileDevice());
}

const TAB_META: Record<WorkspaceTab, { label: string; title: string }> = {
  sayuran: { label: 'Stok Sayuran', title: 'Tabel Stok & Gramasi Sayuran' },
  fresh_frozen: { label: 'Fresh / Frozen', title: 'Tabel Stok & Gramasi Fresh / Frozen' },
  bumbu: { label: 'Stok Bumbu', title: 'Tabel Stok & Gramasi Bumbu' },
  liquid: { label: 'Stok Liquid', title: 'Tabel Stok & Gramasi Liquid' },
  dashboard: { label: 'Dashboard & Grafik', title: 'Dashboard Tren Penggunaan Bahan' },
  prep: { label: 'Form Prep Dapur', title: 'Form Prep & Pemotongan Stok' },
  belanja: { label: 'Riwayat Belanja', title: 'Riwayat Belanja & Pengeluaran Bulanan' },
  ekspor: { label: 'Ekspor & WPS/XLS', title: 'Save Otomatis & Buka di WPS HP' },
};

export default function App() {
  const [activeTab, setActiveTab] = useState<WorkspaceTab>(getInitialTab);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [notifOpen, setNotifOpen] = useState(false);

  const [store, setStore] = useState<AppStoreState>(
    () => loadLocalBackupState() ?? createInitialStoreState()
  );
  const [isHydrating, setIsHydrating] = useState(true);
  const [syncState, setSyncState] = useState<'idle' | 'saving' | 'saved' | 'error'>('saved');

  const supportsDesktopFsApi = useMemo(() => detectSupportsDesktopFsApi(), []);
  const inIframe = useMemo(() => isInIframe(), []);
  const isWebView = useMemo(() => isAndroidWebView(), []);

  // Pre-cached File objects so mobile navigator.share() fires synchronously on tap!
  const cachedExcelFilesRef = useRef<Record<string, File>>({});

  // Persistent Folder Handle + Single Master File Handle (Desktop Chromium)
  const exportDirHandleRef = useRef<FileSystemDirectoryHandleLike | null>(null);
  const [connectedDirName, setConnectedDirName] = useState<string | null>(null);
  const [dirNeedsPermission, setDirNeedsPermission] = useState(false);

  const localFileHandleRef = useRef<FileSystemFileHandleLike | null>(null);
  const [localFileHandleName, setLocalFileHandleName] = useState<string | null>(null);
  const [localAutoSaveStatus, setLocalAutoSaveStatus] = useState<string | null>(null);

  const hasHydratedRef = useRef(false);
  const saveTimerRef = useRef<number | null>(null);
  const latestRevisionToSyncRef = useRef<number>(0);
  const latestStoreRef = useRef<AppStoreState>(store);
  const hasDirtyUnsyncedRef = useRef(false);

  useEffect(() => {
    latestStoreRef.current = store;
  }, [store]);

  // Pre-build cached XLSX File objects in background so mobile Share to WPS HP is instant
  useEffect(() => {
    let cancelled = false;
    const timer = window.setTimeout(async () => {
      try {
        const nextCache: Record<string, File> = {};
        const masterBytes = await buildWorkbookUint8Array(store, 'xlsx');
        if (cancelled) return;
        nextCache.master = new File(
          [masterBytes.slice().buffer],
          'Tabel_Stok_Dapur_Master.xlsx',
          { type: XLSX_MIME }
        );
        for (const cat of INVENTORY_CATEGORIES) {
          const meta = CATEGORY_META[cat];
          const catBytes = await buildCategoryWorkbookUint8Array(store, cat, 'xlsx');
          if (cancelled) return;
          nextCache[cat] = new File(
            [catBytes.slice().buffer],
            `Stok_${meta.fileSlug}.xlsx`,
            { type: XLSX_MIME }
          );
        }
        cachedExcelFilesRef.current = nextCache;
      } catch {
        // Non-fatal; builders still work on demand
      }
    }, 120);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [store]);

  const navigateTab = useCallback((tab: WorkspaceTab) => {
    setActiveTab(tab);
    window.history.replaceState(null, '', `#${tab}`);
    try {
      localStorage.setItem(LOCAL_STORAGE_TAB_KEY, tab);
    } catch {
      // Ignore
    }
    setMobileMenuOpen(false);
  }, []);

  // Restore saved Directory & File handles from IndexedDB on mount
  useEffect(() => {
    if (!supportsDesktopFsApi) return;
    (async () => {
      const savedDir = await loadDirectoryHandle();
      if (savedDir) {
        exportDirHandleRef.current = savedDir;
        setConnectedDirName(savedDir.name);
        const granted = await ensureHandleWritePermission(savedDir, false);
        setDirNeedsPermission(!granted);
      }

      const savedFile = await loadMasterFileHandle();
      if (savedFile) {
        localFileHandleRef.current = savedFile;
        setLocalFileHandleName(savedFile.name);
      }
    })();
  }, [supportsDesktopFsApi]);

  // Hydrate & reconcile IndexedDB + localStorage vs server
  useEffect(() => {
    let cancelled = false;
    const localBackup = loadLocalBackupState();

    Promise.all([
      loadStoreBackupIdb(),
      fetch('/api/state')
        .then((res) => {
          if (!res.ok) throw new Error('Failed to load state');
          return res.json() as Promise<AppStoreState>;
        })
        .catch(() => null),
    ])
      .then(([idbBackup, serverData]) => {
        if (cancelled) return;
        const candidates: AppStoreState[] = [];
        for (const cand of [localBackup, idbBackup, serverData]) {
          if (
            cand &&
            cand.schemaVersion === CURRENT_SCHEMA_VERSION &&
            Array.isArray(cand.vegetables)
          ) {
            candidates.push(cand);
          }
        }
        if (candidates.length === 0) return;

        candidates.sort((a, b) => {
          if (b.syncRevision !== a.syncRevision) return b.syncRevision - a.syncRevision;
          return (Date.parse(b.lastUpdated) || 0) - (Date.parse(a.lastUpdated) || 0);
        });

        const winner = candidates[0];
        setStore(winner);
        persistLocalBackup(winner);

        const serverTime = serverData ? Date.parse(serverData.lastUpdated) || 0 : 0;
        const winnerTime = Date.parse(winner.lastUpdated) || 0;
        if (!serverData || winner.syncRevision > serverData.syncRevision || winnerTime > serverTime) {
          fetch('/api/state', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(winner),
          }).catch(() => {});
        }
      })
      .finally(() => {
        if (!cancelled) {
          hasHydratedRef.current = true;
          setIsHydrating(false);
        }
      });

    return () => {
      cancelled = true;
    };
  }, []);

  // Flush unsaved edits immediately if tab or APK is closed/hidden
  useEffect(() => {
    const flushOnClose = () => {
      const snapshot = latestStoreRef.current;
      persistLocalBackup(snapshot);
      if (hasDirtyUnsyncedRef.current) {
        const json = JSON.stringify(snapshot);
        try {
          if (navigator.sendBeacon) {
            navigator.sendBeacon(
              '/api/state',
              new Blob([json], { type: 'application/json' })
            );
          }
        } catch {
          // Ignore beacon errors
        }
        try {
          fetch('/api/state', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: json,
            keepalive: true,
          }).catch(() => {});
        } catch {
          // Local backup already persisted synchronously
        }
      }
    };

    const handleVisibilityChange = () => {
      if (document.visibilityState === 'hidden') {
        flushOnClose();
      }
    };

    window.addEventListener('beforeunload', flushOnClose);
    window.addEventListener('pagehide', flushOnClose);
    document.addEventListener('visibilitychange', handleVisibilityChange);

    return () => {
      window.removeEventListener('beforeunload', flushOnClose);
      window.removeEventListener('pagehide', flushOnClose);
      document.removeEventListener('visibilitychange', handleVisibilityChange);
    };
  }, []);

  const writeAllToConnectedDirectory = useCallback(
    async (
      dirHandle: FileSystemDirectoryHandleLike,
      nextState: AppStoreState,
      allowPrompt: boolean
    ): Promise<boolean> => {
      const ok = await ensureHandleWritePermission(dirHandle, allowPrompt);
      if (!ok) {
        setDirNeedsPermission(true);
        return false;
      }
      setDirNeedsPermission(false);

      const masterHandle = await dirHandle.getFileHandle('Tabel_Stok_Dapur_Master.xlsx', {
        create: true,
      });
      await writeBytesToFileHandle(masterHandle, await buildWorkbookUint8Array(nextState, 'xlsx'));

      const masterWordHandle = await dirHandle.getFileHandle('Laporan_DapurStok_Master.docx', {
        create: true,
      });
      await writeBytesToFileHandle(masterWordHandle, await buildMasterWordUint8Array(nextState));

      for (const cat of INVENTORY_CATEGORIES) {
        const meta = CATEGORY_META[cat];
        const catHandle = await dirHandle.getFileHandle(`Stok_${meta.fileSlug}.xlsx`, {
          create: true,
        });
        await writeBytesToFileHandle(
          catHandle,
          await buildCategoryWorkbookUint8Array(nextState, cat, 'xlsx')
        );

        const catWordHandle = await dirHandle.getFileHandle(`Stok_${meta.fileSlug}.docx`, {
          create: true,
        });
        await writeBytesToFileHandle(
          catWordHandle,
          await buildCategoryWordUint8Array(nextState, cat)
        );
      }

      setLocalAutoSaveStatus(
        `Seluruh file MS Excel (.xlsx) & MS Word (.docx) otomatis menimpa folder "${dirHandle.name}" pada ${new Date().toLocaleTimeString('id-ID')} (tanpa duplikat).`
      );
      return true;
    },
    []
  );

  const writeToLocalTargets = useCallback(
    async (nextState: AppStoreState) => {
      const dirHandle = exportDirHandleRef.current;
      if (dirHandle) {
        try {
          await writeAllToConnectedDirectory(dirHandle, nextState, false);
        } catch {
          // Ignore silent permission issues
        }
      }

      const fileHandle = localFileHandleRef.current;
      if (fileHandle) {
        try {
          const ok = await ensureHandleWritePermission(fileHandle, false);
          if (ok) {
            await writeBytesToFileHandle(
              fileHandle,
              await buildWorkbookUint8Array(nextState, 'xlsx')
            );
            setLocalAutoSaveStatus(
              `Tersimpan otomatis ke "${fileHandle.name}" pada ${new Date().toLocaleTimeString('id-ID')} (tanpa duplikasi).`
            );
          }
        } catch {
          setLocalAutoSaveStatus(
            `Izin penulisan ke "${fileHandle.name}" terputus. File server tetap tersimpan otomatis.`
          );
        }
      }
    },
    [writeAllToConnectedDirectory]
  );

  const scheduleAutoSync = useCallback(
    (nextState: AppStoreState) => {
      if (!hasHydratedRef.current) return;
      latestRevisionToSyncRef.current += 1;
      const ticket = latestRevisionToSyncRef.current;
      hasDirtyUnsyncedRef.current = true;
      setSyncState('saving');

      if (saveTimerRef.current !== null) {
        window.clearTimeout(saveTimerRef.current);
      }

      saveTimerRef.current = window.setTimeout(async () => {
        try {
          const res = await fetch('/api/state', {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(nextState),
          });
          if (!res.ok) throw new Error('Sync error');
          await writeToLocalTargets(nextState);
          if (ticket === latestRevisionToSyncRef.current) {
            hasDirtyUnsyncedRef.current = false;
            setSyncState('saved');
          }
        } catch {
          if (ticket === latestRevisionToSyncRef.current) {
            setSyncState('error');
          }
        }
      }, 150);
    },
    [writeToLocalTargets]
  );

  const commitStoreUpdate = useCallback(
    (updater: (prev: AppStoreState) => AppStoreState) => {
      setStore((prev) => {
        const next = updater(prev);
        const stamped: AppStoreState = {
          ...next,
          schemaVersion: CURRENT_SCHEMA_VERSION,
          lastUpdated: new Date().toISOString(),
          syncRevision: prev.syncRevision + 1,
        };
        persistLocalBackup(stamped);
        latestStoreRef.current = stamped;
        scheduleAutoSync(stamped);
        return stamped;
      });
    },
    [scheduleAutoSync]
  );

  const lowStockItems = useMemo(
    () =>
      store.vegetables.filter((v) => {
        const st = getStockStatus(v);
        return st === 'hampir_habis' || st === 'habis';
      }),
    [store.vegetables]
  );

  const handleUpdateVegetable = useCallback(
    (id: string, patch: Partial<VegetableItem>) => {
      const today = new Date().toISOString().slice(0, 10);
      const nowIso = new Date().toISOString();

      commitStoreUpdate((prev) => {
        const extraLogs: UsageLogEntry[] = [];
        const updatedVegetables = prev.vegetables.map((v) => {
          if (v.id !== id) return v;
          const nextItem: VegetableItem = {
            ...v,
            ...patch,
            updatedAt: nowIso,
          };

          if (typeof patch.incoming === 'number' && patch.incoming !== v.incoming) {
            const delta = roundNum(patch.incoming - v.incoming);
            if (delta !== 0) {
              extraLogs.push({
                id: `log-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
                timestamp: nowIso,
                date: today,
                type: 'incoming',
                category: nextItem.category,
                vegetableId: v.id,
                vegetableName: nextItem.name,
                deltaQty: delta,
                unit: nextItem.unit,
                grams: Math.round(delta * nextItem.gramPerUnit),
                sourceLabel: `Masuk langsung (${CATEGORY_META[nextItem.category].label})`,
              });
            }
          }

          if (typeof patch.outgoing === 'number' && patch.outgoing !== v.outgoing) {
            const delta = roundNum(patch.outgoing - v.outgoing);
            if (delta !== 0) {
              extraLogs.push({
                id: `log-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
                timestamp: nowIso,
                date: today,
                type: 'outgoing',
                category: nextItem.category,
                vegetableId: v.id,
                vegetableName: nextItem.name,
                deltaQty: delta,
                unit: nextItem.unit,
                grams: Math.round(delta * nextItem.gramPerUnit),
                sourceLabel: `Keluar langsung (${CATEGORY_META[nextItem.category].label})`,
              });
            }
          }

          return nextItem;
        });

        return {
          ...prev,
          vegetables: updatedVegetables,
          usageLogs: extraLogs.length > 0 ? [...prev.usageLogs, ...extraLogs] : prev.usageLogs,
        };
      });
    },
    [commitStoreUpdate]
  );

  const handleAddVegetable = useCallback(
    (item: Omit<VegetableItem, 'id' | 'updatedAt'>) => {
      const nowIso = new Date().toISOString();
      const today = nowIso.slice(0, 10);
      const newId = `item-${Date.now()}`;

      commitStoreUpdate((prev) => {
        const created: VegetableItem = {
          ...item,
          id: newId,
          updatedAt: nowIso,
        };
        const logs: UsageLogEntry[] =
          created.incoming > 0
            ? [
                {
                  id: `log-${Date.now()}`,
                  timestamp: nowIso,
                  date: today,
                  type: 'incoming',
                  category: created.category,
                  vegetableId: newId,
                  vegetableName: created.name,
                  deltaQty: created.incoming,
                  unit: created.unit,
                  grams: Math.round(created.incoming * created.gramPerUnit),
                  sourceLabel: `Item baru (${CATEGORY_META[created.category].label})`,
                },
              ]
            : [];
        return {
          ...prev,
          vegetables: [...prev.vegetables, created],
          usageLogs: [...prev.usageLogs, ...logs],
        };
      });
    },
    [commitStoreUpdate]
  );

  const handleDeleteVegetable = useCallback(
    (id: string) => {
      commitStoreUpdate((prev) => ({
        ...prev,
        vegetables: prev.vegetables.filter((v) => v.id !== id),
      }));
    },
    [commitStoreUpdate]
  );

  const handleRecordIncoming = useCallback(
    (id: string, addedQty: number, note = 'Barang masuk') => {
      if (addedQty <= 0) return;
      const nowIso = new Date().toISOString();
      const today = nowIso.slice(0, 10);

      commitStoreUpdate((prev) => {
        const newLogs: UsageLogEntry[] = [];
        const updatedVegetables = prev.vegetables.map((v) => {
          if (v.id !== id) return v;
          const nextIncoming = roundNum(v.incoming + addedQty);
          newLogs.push({
            id: `log-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            timestamp: nowIso,
            date: today,
            type: 'incoming',
            category: v.category,
            vegetableId: v.id,
            vegetableName: v.name,
            deltaQty: addedQty,
            unit: v.unit,
            grams: Math.round(addedQty * v.gramPerUnit),
            sourceLabel: note,
          });
          return {
            ...v,
            incoming: nextIncoming,
            updatedAt: nowIso,
          };
        });

        return {
          ...prev,
          vegetables: updatedVegetables,
          usageLogs: [...prev.usageLogs, ...newLogs],
        };
      });
    },
    [commitStoreUpdate]
  );

  const handleAddShopping = useCallback(
    (record: Omit<ShoppingRecord, 'id' | 'createdAt'>) => {
      const nowIso = new Date().toISOString();
      const newRecord: ShoppingRecord = {
        ...record,
        id: `shop-${Date.now()}`,
        createdAt: nowIso,
      };

      commitStoreUpdate((prev) => {
        const extraLogs: UsageLogEntry[] = [];
        const updatedVegetables = prev.vegetables.map((v) => {
          if (!record.addedToStock || v.id !== record.vegetableId) return v;
          const convertedQty = convertUnitQty(
            record.qty,
            record.unit,
            v.unit,
            v.gramPerUnit
          );
          extraLogs.push({
            id: `log-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            timestamp: nowIso,
            date: record.date,
            type: 'shopping',
            category: v.category,
            vegetableId: v.id,
            vegetableName: v.name,
            deltaQty: convertedQty,
            unit: v.unit,
            grams: Math.round(convertedQty * v.gramPerUnit),
            sourceLabel: `Belanja: ${record.supplier}`,
          });
          return {
            ...v,
            incoming: roundNum(v.incoming + convertedQty),
            updatedAt: nowIso,
          };
        });

        return {
          ...prev,
          vegetables: updatedVegetables,
          shoppingHistory: [newRecord, ...prev.shoppingHistory],
          usageLogs: [...prev.usageLogs, ...extraLogs],
        };
      });
    },
    [commitStoreUpdate]
  );

  const handleDeleteShopping = useCallback(
    (id: string) => {
      commitStoreUpdate((prev) => ({
        ...prev,
        shoppingHistory: prev.shoppingHistory.filter((r) => r.id !== id),
      }));
    },
    [commitStoreUpdate]
  );

  const handleSavePrep = useCallback(
    (prep: Omit<PrepRecord, 'id' | 'createdAt'>) => {
      const nowIso = new Date().toISOString();
      const newPrep: PrepRecord = {
        ...prep,
        id: `prep-${Date.now()}`,
        createdAt: nowIso,
      };

      commitStoreUpdate((prev) => {
        const deductionByVegId = new Map<string, number>();
        const newLogs: UsageLogEntry[] = [];

        prep.rows.forEach((row) => {
          const qtyNum = Number(row.qty);
          if (!row.vegetableId || !qtyNum || qtyNum <= 0) return;
          const veg = prev.vegetables.find((v) => v.id === row.vegetableId);
          if (!veg) return;
          const rowUnit = row.unit || veg.unit;
          const deductedInStockUnit = convertUnitQty(qtyNum, rowUnit, veg.unit, veg.gramPerUnit);
          deductionByVegId.set(
            veg.id,
            roundNum((deductionByVegId.get(veg.id) || 0) + deductedInStockUnit)
          );

          const gramPerRowUnit =
            rowUnit === veg.unit ? veg.gramPerUnit : DEFAULT_GRAM_PER_UNIT[rowUnit];
          const gramsUsed = Math.round(convertUnitQty(qtyNum, rowUnit, 'gram', gramPerRowUnit));

          newLogs.push({
            id: `log-${Date.now()}-${row.no}-${Math.random().toString(36).slice(2, 5)}`,
            timestamp: nowIso,
            date: prep.tanggal,
            type: 'prep',
            category: veg.category,
            vegetableId: veg.id,
            vegetableName: veg.name,
            deltaQty: deductedInStockUnit,
            unit: veg.unit,
            grams: gramsUsed,
            sourceLabel: `Prep: ${prep.namaMenu}`,
          });
        });

        const updatedVegetables = prev.vegetables.map((v) => {
          const deduct = deductionByVegId.get(v.id);
          if (!deduct) return v;
          return {
            ...v,
            outgoing: roundNum(v.outgoing + deduct),
            updatedAt: nowIso,
          };
        });

        return {
          ...prev,
          vegetables: updatedVegetables,
          prepRecords: [newPrep, ...prev.prepRecords],
          usageLogs: [...prev.usageLogs, ...newLogs],
        };
      });
    },
    [commitStoreUpdate]
  );

  const handleDeletePrep = useCallback(
    (id: string) => {
      commitStoreUpdate((prev) => ({
        ...prev,
        prepRecords: prev.prepRecords.filter((p) => p.id !== id),
      }));
    },
    [commitStoreUpdate]
  );

  const handleConnectExportDirectory = useCallback(async () => {
    const win = window as WindowWithFilePickers;
    if (!win.showDirectoryPicker) {
      setLocalAutoSaveStatus(
        'HP / browser ini tidak mendukung akses folder lokal langsung; gunakan tombol "Buka di WPS HP" atau unduh langsung file terbaru.'
      );
      return;
    }

    try {
      const dirHandle = await win.showDirectoryPicker({ mode: 'readwrite' });
      exportDirHandleRef.current = dirHandle;
      setConnectedDirName(dirHandle.name);
      await saveDirectoryHandle(dirHandle);
      await writeAllToConnectedDirectory(dirHandle, latestStoreRef.current, true);
    } catch (err) {
      const name = err instanceof Error ? err.name : '';
      if (name === 'AbortError') return;
      setLocalAutoSaveStatus(
        'Akses folder dibatasi oleh mode iframe. Buka di tab browser terpisah pada PC, atau gunakan tombol "Buka di WPS HP".'
      );
    }
  }, [writeAllToConnectedDirectory]);

  const handleReconnectDirPermission = useCallback(async () => {
    const dirHandle = exportDirHandleRef.current;
    if (!dirHandle) return;
    await writeAllToConnectedDirectory(dirHandle, latestStoreRef.current, true);
  }, [writeAllToConnectedDirectory]);

  const handleDisconnectExportDirectory = useCallback(async () => {
    exportDirHandleRef.current = null;
    setConnectedDirName(null);
    setDirNeedsPermission(false);
    await clearDirectoryHandle();
  }, []);

  const handleSaveAllToConnectedDirNow = useCallback(async () => {
    const dirHandle = exportDirHandleRef.current;
    if (!dirHandle) return;
    await writeAllToConnectedDirectory(dirHandle, latestStoreRef.current, true);
  }, [writeAllToConnectedDirectory]);

  const handleConnectLocalExcelFile = useCallback(async () => {
    const win = window as WindowWithFilePickers;
    if (!win.showSaveFilePicker) {
      setLocalAutoSaveStatus(
        'Browser ini tidak mendukung tautan file tunggal; gunakan tombol "Buka di WPS HP".'
      );
      return;
    }

    try {
      const handle = await win.showSaveFilePicker({
        suggestedName: 'Tabel_Stok_Dapur_Master.xlsx',
        types: [
          {
            description: 'WPS / Excel Spreadsheet (.xlsx)',
            accept: {
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
            },
          },
        ],
      });
      localFileHandleRef.current = handle;
      setLocalFileHandleName(handle.name);
      await saveMasterFileHandle(handle);
      await writeBytesToFileHandle(
        handle,
        await buildWorkbookUint8Array(latestStoreRef.current, 'xlsx')
      );
      setLocalAutoSaveStatus(
        `Terhubung & tersimpan ke "${handle.name}" (otomatis menimpa file yang sama tanpa duplikat).`
      );
    } catch (err) {
      const name = err instanceof Error ? err.name : '';
      if (name === 'AbortError') return;
      setLocalAutoSaveStatus(
        'Akses file dibatasi di mode iframe. Gunakan tombol "Buka di WPS HP" atau unduh .XLSX.'
      );
    }
  }, []);

  const handleDisconnectLocalExcelFile = useCallback(async () => {
    localFileHandleRef.current = null;
    setLocalFileHandleName(null);
    setLocalAutoSaveStatus(null);
    await clearMasterFileHandle();
  }, []);

  const handleForceSyncNow = useCallback(async (): Promise<string> => {
    const current = latestStoreRef.current;
    persistLocalBackup(current);
    setSyncState('saving');
    try {
      const res = await fetch('/api/state', {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(current),
      });
      if (!res.ok) throw new Error('Sync failed');
      await writeToLocalTargets(current);
      hasDirtyUnsyncedRef.current = false;
      setSyncState('saved');
      return `Data & file master (.xlsx & .docx) tersimpan otomatis pada ${new Date().toLocaleTimeString('id-ID')} (tanpa download & tanpa duplikat).`;
    } catch {
      setSyncState('error');
      return 'Data aman tersimpan di memori perangkat (IndexedDB & LocalStorage) dan akan otomatis sinkron saat server terhubung.';
    }
  }, [writeToLocalTargets]);

  const handleDownloadExcel = useCallback(
    async (format: 'xlsx' | 'xls') => {
      const bytes = await buildWorkbookUint8Array(latestStoreRef.current, format);
      const mime = format === 'xls' ? 'application/vnd.ms-excel' : XLSX_MIME;
      await downloadBytesUniversal(bytes, `Tabel_Stok_Dapur_Master.${format}`, mime);
    },
    []
  );

  const handleDownloadCategoryExcel = useCallback(
    async (category: InventoryCategory, format: 'xlsx' | 'xls') => {
      const meta = CATEGORY_META[category];
      const bytes = await buildCategoryWorkbookUint8Array(
        latestStoreRef.current,
        category,
        format
      );
      const mime = format === 'xls' ? 'application/vnd.ms-excel' : XLSX_MIME;
      await downloadBytesUniversal(bytes, `Stok_${meta.fileSlug}.${format}`, mime);
    },
    []
  );

  const handleDownloadWord = useCallback(async () => {
    const bytes = await buildMasterWordUint8Array(latestStoreRef.current);
    await downloadBytesUniversal(bytes, 'Laporan_DapurStok_Master.docx', DOCX_MIME);
  }, []);

  const handleDownloadCategoryWord = useCallback(async (category: InventoryCategory) => {
    const meta = CATEGORY_META[category];
    const bytes = await buildCategoryWordUint8Array(latestStoreRef.current, category);
    await downloadBytesUniversal(bytes, `Stok_${meta.fileSlug}.docx`, DOCX_MIME);
  }, []);

  // Instant Share / Open in WPS HP or WebIntoApp APK HTTP Download
  const handleShareToWpsMobile = useCallback(
    async (target: 'master' | InventoryCategory): Promise<string> => {
      const fileName =
        target === 'master'
          ? 'Tabel_Stok_Dapur_Master.xlsx'
          : `Stok_${CATEGORY_META[target].fileSlug}.xlsx`;

      let fileToShare = cachedExcelFilesRef.current[target];
      if (!fileToShare) {
        const bytes =
          target === 'master'
            ? await buildWorkbookUint8Array(latestStoreRef.current, 'xlsx')
            : await buildCategoryWorkbookUint8Array(latestStoreRef.current, target, 'xlsx');
        fileToShare = new File([bytes.slice().buffer], fileName, { type: XLSX_MIME });
      }

      const nav = navigator as Navigator & {
        canShare?: (data: ShareData) => boolean;
      };

      // Android WebView (WebIntoApp APK) does not support navigator.share({ files }) cleanly -> use HTTP download bridge!
      if (!isWebView && nav.share && (!nav.canShare || nav.canShare({ files: [fileToShare] }))) {
        try {
          await nav.share({
            files: [fileToShare],
            title: fileName,
            text: `Laporan ${target === 'master' ? 'Master Stok Dapur' : CATEGORY_META[target].label} (DapurStok)`,
          });
          return `File "${fileName}" dikirim ke menu Bagikan — pilih aplikasi WPS Office di HP Anda.`;
        } catch (err) {
          const errName = err instanceof Error ? err.name : '';
          if (errName === 'AbortError') {
            return 'Berbagi ke WPS HP dibatalkan.';
          }
          // Fall through to universal HTTP download
        }
      }

      if (target === 'master') {
        await handleDownloadExcel('xlsx');
      } else {
        await handleDownloadCategoryExcel(target, 'xlsx');
      }
      return `File "${fileName}" diunduh — silakan buka dari folder Download / aplikasi WPS Office di HP.`;
    },
    [handleDownloadCategoryExcel, handleDownloadExcel, isWebView]
  );

  // Smart Save handler: Desktop Folder overwrite if linked, otherwise WPS HP Share / HTTP Download
  const handleSaveCategoryInPlace = useCallback(
    async (category: InventoryCategory, format: 'xlsx' | 'xls'): Promise<string> => {
      const meta = CATEGORY_META[category];
      const fileName = `Stok_${meta.fileSlug}.${format}`;
      const currentState = latestStoreRef.current;

      fetch('/api/state', {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(currentState),
      }).catch(() => {});

      const dirHandle = exportDirHandleRef.current;
      if (dirHandle) {
        const ok = await ensureHandleWritePermission(dirHandle, true);
        if (ok) {
          setDirNeedsPermission(false);
          const bytes = await buildCategoryWorkbookUint8Array(currentState, category, format);
          const fileHandle = await dirHandle.getFileHandle(fileName, { create: true });
          await writeBytesToFileHandle(fileHandle, bytes);
          return `Tersimpan menimpa "${fileName}" di folder "${dirHandle.name}" tanpa duplikat.`;
        }
      }

      const win = window as WindowWithFilePickers;
      if (supportsDesktopFsApi && !inIframe && win.showSaveFilePicker) {
        try {
          const bytes = await buildCategoryWorkbookUint8Array(currentState, category, format);
          const picked = await win.showSaveFilePicker({
            suggestedName: fileName,
            types: [
              {
                description: 'MS Excel / WPS Spreadsheet (.xlsx)',
                accept: { [XLSX_MIME]: ['.xlsx'] },
              },
            ],
          });
          await writeBytesToFileHandle(picked, bytes);
          return `Tersimpan menimpa file "${picked.name}" di PC tanpa membuat duplikat.`;
        } catch (err) {
          const name = err instanceof Error ? err.name : '';
          if (name === 'AbortError') {
            return `Penyimpanan dibatalkan.`;
          }
        }
      }

      if (supportsDesktopFsApi) {
        await handleDownloadCategoryExcel(category, format);
        return `File MS Excel "${fileName}" berhasil diunduh ke komputer Anda.`;
      }

      return handleShareToWpsMobile(category);
    },
    [handleDownloadCategoryExcel, handleShareToWpsMobile, inIframe, supportsDesktopFsApi]
  );

  const handleSaveCategoryWordInPlace = useCallback(
    async (category: InventoryCategory): Promise<string> => {
      const meta = CATEGORY_META[category];
      const fileName = `Stok_${meta.fileSlug}.docx`;
      const currentState = latestStoreRef.current;

      const dirHandle = exportDirHandleRef.current;
      if (dirHandle) {
        const ok = await ensureHandleWritePermission(dirHandle, true);
        if (ok) {
          setDirNeedsPermission(false);
          const bytes = await buildCategoryWordUint8Array(currentState, category);
          const fileHandle = await dirHandle.getFileHandle(fileName, { create: true });
          await writeBytesToFileHandle(fileHandle, bytes);
          return `MS Word "${fileName}" tersimpan menimpa folder "${dirHandle.name}" tanpa duplikat.`;
        }
      }

      const win = window as WindowWithFilePickers;
      if (supportsDesktopFsApi && !inIframe && win.showSaveFilePicker) {
        try {
          const bytes = await buildCategoryWordUint8Array(currentState, category);
          const picked = await win.showSaveFilePicker({
            suggestedName: fileName,
            types: [
              {
                description: 'Microsoft Word (.docx)',
                accept: { [DOCX_MIME]: ['.docx'] },
              },
            ],
          });
          await writeBytesToFileHandle(picked, bytes);
          return `MS Word tersimpan menimpa file "${picked.name}" tanpa duplikat.`;
        } catch (err) {
          const name = err instanceof Error ? err.name : '';
          if (name === 'AbortError') {
            return 'Penyimpanan MS Word dibatalkan.';
          }
        }
      }

      await handleDownloadCategoryWord(category);
      return `Dokumen MS Word "${fileName}" berhasil diunduh.`;
    },
    [handleDownloadCategoryWord, inIframe, supportsDesktopFsApi]
  );

  const [printPrepPair, setPrintPrepPair] = useState<{
    left: PrepRecord;
    right: PrepRecord;
  } | null>(null);

  const handleTriggerPrepPrint2Up = useCallback(
    (leftPrep: PrepRecord, rightPrep?: PrepRecord): 'apk-pdf' | 'browser-print' => {
      const pair = { left: leftPrep, right: rightPrep ?? leftPrep };
      setPrintPrepPair(pair);

      // Android WebView (WebIntoApp APK) does not implement window.print() reliably -> generate 2-up A4 Landscape PDF via HTTP download!
      if (isWebView) {
        exportPrepPrint2UpPDF(pair.left, pair.right);
        return 'apk-pdf';
      }

      document.body.classList.add('printing-prep-2up');
      let cleaned = false;
      const cleanup = () => {
        if (cleaned) return;
        cleaned = true;
        document.body.classList.remove('printing-prep-2up');
        window.removeEventListener('afterprint', cleanup);
      };
      window.addEventListener('afterprint', cleanup);

      window.setTimeout(() => {
        try {
          window.print();
        } catch {
          exportPrepPrint2UpPDF(pair.left, pair.right);
        }
        window.setTimeout(cleanup, 1500);
      }, 90);

      return 'browser-print';
    },
    [isWebView]
  );

  const stockNavItems: Array<{ id: InventoryCategory; label: string; icon: React.ReactNode }> = [
    { id: 'sayuran', label: 'Stok Sayuran', icon: <Sprout className="w-4 h-4" /> },
    { id: 'fresh_frozen', label: 'Fresh / Frozen', icon: <Package className="w-4 h-4" /> },
    { id: 'bumbu', label: 'Stok Bumbu', icon: <Flame className="w-4 h-4" /> },
    { id: 'liquid', label: 'Stok Liquid', icon: <Droplets className="w-4 h-4" /> },
  ];

  const opsNavItems: Array<{ id: WorkspaceTab; label: string; icon: React.ReactNode }> = [
    { id: 'dashboard', label: 'Dashboard & Grafik', icon: <BarChart3 className="w-4 h-4" /> },
    { id: 'prep', label: 'Form Prep Dapur', icon: <ClipboardList className="w-4 h-4" /> },
    { id: 'belanja', label: 'Riwayat Belanja', icon: <Receipt className="w-4 h-4" /> },
    { id: 'ekspor', label: 'Ekspor & WPS/XLS', icon: <FileSpreadsheet className="w-4 h-4" /> },
  ];

  const isCategoryTab = (tab: WorkspaceTab): tab is InventoryCategory =>
    tab === 'sayuran' || tab === 'fresh_frozen' || tab === 'bumbu' || tab === 'liquid';

  const currentCategoryItems = useMemo(() => {
    if (!isCategoryTab(activeTab)) return [];
    return store.vegetables.filter((v) => v.category === activeTab);
  }, [store.vegetables, activeTab]);

  return (
    <>
      <div className="min-h-screen bg-slate-50 text-slate-900 flex app-shell-root">
      {/* Desktop Sidebar */}
      <aside className="hidden lg:flex lg:flex-col lg:w-60 lg:fixed lg:inset-y-0 bg-white border-r border-slate-200 z-30">
        <div className="h-16 px-5 flex items-center border-b border-slate-200">
          <span className="text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0">
            DapurStok
          </span>
        </div>

        <nav className="flex-1 p-3 space-y-5 overflow-y-auto">
          <div>
            <div className="px-3.5 pb-1.5 text-[11px] font-semibold text-slate-400">
              Tabel Stok Terpisah
            </div>
            <div className="space-y-1">
              {stockNavItems.map((item) => {
                const active = activeTab === item.id;
                const count = store.vegetables.filter((v) => v.category === item.id).length;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => navigateTab(item.id)}
                    className={`w-full flex items-center justify-between gap-2 px-3.5 py-2 text-sm font-medium rounded-lg transition-colors whitespace-nowrap shrink-0 ${
                      active
                        ? 'bg-teal-50 text-teal-800 font-semibold'
                        : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
                    }`}
                  >
                    <span className="flex items-center gap-3 min-w-0">
                      <span className={active ? 'text-teal-700' : 'text-slate-400'}>
                        {item.icon}
                      </span>
                      <span className="truncate">{item.label}</span>
                    </span>
                    <span className="text-xs font-mono tabular-nums text-slate-400">{count}</span>
                  </button>
                );
              })}
            </div>
          </div>

          <div>
            <div className="px-3.5 pb-1.5 text-[11px] font-semibold text-slate-400">
              Operasional & Laporan
            </div>
            <div className="space-y-1">
              {opsNavItems.map((item) => {
                const active = activeTab === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => navigateTab(item.id)}
                    className={`w-full flex items-center gap-3 px-3.5 py-2 text-sm font-medium rounded-lg transition-colors whitespace-nowrap shrink-0 ${
                      active
                        ? 'bg-teal-50 text-teal-800 font-semibold'
                        : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
                    }`}
                  >
                    <span className={active ? 'text-teal-700' : 'text-slate-400'}>{item.icon}</span>
                    <span>{item.label}</span>
                  </button>
                );
              })}
            </div>
          </div>
        </nav>

        <div className="p-4 border-t border-slate-200 space-y-2 text-xs">
          <div className="font-semibold text-slate-800">Auto-Save Data & WPS</div>
          <div className="text-slate-500 leading-relaxed">
            {syncState === 'saving'
              ? 'Menyimpan otomatis...'
              : syncState === 'error'
              ? 'Tersimpan di HP (menunggu koneksi)'
              : `Tersimpan otomatis (Rev #${store.syncRevision})`}
          </div>
          {connectedDirName && (
            <div className="text-[11px] font-mono text-emerald-700 truncate">
              Folder: {connectedDirName}
            </div>
          )}
        </div>
      </aside>

      {/* Mobile Drawer */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex">
          <div
            className="fixed inset-0 bg-slate-900/40"
            onClick={() => setMobileMenuOpen(false)}
          />
          <aside className="relative w-64 max-w-[80vw] bg-white h-full border-r border-slate-200 flex flex-col z-10">
            <div className="h-16 px-5 flex items-center justify-between border-b border-slate-200">
              <span className="text-lg font-bold text-slate-900">DapurStok</span>
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                className="p-1.5 text-slate-500 hover:text-slate-900"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <nav className="flex-1 p-3 space-y-4 overflow-y-auto">
              <div className="space-y-1">
                <div className="px-3.5 pb-1 text-[11px] font-semibold text-slate-400">
                  Tabel Stok Terpisah
                </div>
                {stockNavItems.map((item) => {
                  const active = activeTab === item.id;
                  return (
                    <button
                      key={item.id}
                      type="button"
                      onClick={() => navigateTab(item.id)}
                      className={`w-full flex items-center gap-3 px-3.5 py-2.5 text-sm font-medium rounded-lg ${
                        active
                          ? 'bg-teal-50 text-teal-800 font-semibold'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      {item.icon}
                      <span>{item.label}</span>
                    </button>
                  );
                })}
              </div>
              <div className="space-y-1">
                <div className="px-3.5 pb-1 text-[11px] font-semibold text-slate-400">
                  Operasional & Laporan
                </div>
                {opsNavItems.map((item) => {
                  const active = activeTab === item.id;
                  return (
                    <button
                      key={item.id}
                      type="button"
                      onClick={() => navigateTab(item.id)}
                      className={`w-full flex items-center gap-3 px-3.5 py-2.5 text-sm font-medium rounded-lg ${
                        active
                          ? 'bg-teal-50 text-teal-800 font-semibold'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      {item.icon}
                      <span>{item.label}</span>
                    </button>
                  );
                })}
              </div>
            </nav>
            <div className="p-4 border-t border-slate-200 text-xs text-slate-600">
              {syncState === 'saving'
                ? 'Menyimpan otomatis...'
                : `Auto-Save Aktif · Rev #${store.syncRevision}`}
            </div>
          </aside>
        </div>
      )}

      {/* Main Content */}
      <div className="flex-1 lg:pl-60 flex flex-col min-w-0">
        <header className="h-16 bg-white border-b border-slate-200 px-4 sm:px-6 flex items-center justify-between gap-3 sticky top-0 z-20">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="Buka menu navigasi"
              className="lg:hidden p-2 text-slate-600 hover:text-slate-900 rounded-lg hover:bg-slate-100"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="flex items-center gap-2 text-sm min-w-0">
              <span className="text-slate-400 hidden sm:inline">DapurStok</span>
              <span className="text-slate-300 hidden sm:inline">/</span>
              <h1 className="font-bold text-slate-900 truncate">
                {TAB_META[activeTab].title}
              </h1>
            </div>
          </div>

          <div className="flex items-center gap-2 sm:gap-3 shrink-0">
            <div className="relative">
              <button
                type="button"
                onClick={() => setNotifOpen((prev) => !prev)}
                aria-label="Notifikasi stok hampir habis"
                className={`relative inline-flex items-center gap-1.5 px-2.5 sm:px-3 py-2 text-xs font-semibold rounded-lg border transition-colors whitespace-nowrap shrink-0 ${
                  lowStockItems.length > 0
                    ? 'bg-amber-50 border-amber-200 text-amber-900 hover:bg-amber-100'
                    : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                }`}
              >
                <Bell className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">Notifikasi</span>
                <span className="font-mono tabular-nums font-bold">
                  ({lowStockItems.length})
                </span>
              </button>

              {notifOpen && (
                <>
                  <div
                    className="fixed inset-0 z-30"
                    onClick={() => setNotifOpen(false)}
                  />
                  <div className="absolute right-0 mt-2 w-80 sm:w-96 bg-white border border-slate-200 rounded-xl shadow-lg z-40 overflow-hidden">
                    <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
                      <span className="text-xs font-bold text-slate-900">
                        Peringatan Persediaan Hampir Habis
                      </span>
                      <button
                        type="button"
                        onClick={() => setNotifOpen(false)}
                        className="text-slate-400 hover:text-slate-700"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    </div>
                    <div className="max-h-72 overflow-y-auto divide-y divide-slate-200">
                      {lowStockItems.length === 0 ? (
                        <div className="p-5 text-center text-xs text-slate-500">
                          Belum ada item dengan stok menipis atau habis.
                        </div>
                      ) : (
                        lowStockItems.map((item) => {
                          const s = getStockStatus(item);
                          return (
                            <div
                              key={item.id}
                              className="px-4 py-3 flex items-center justify-between gap-3"
                            >
                              <div className="min-w-0">
                                <div className="flex items-center gap-1.5 text-xs font-bold text-slate-900">
                                  <AlertTriangle
                                    className={`w-3.5 h-3.5 shrink-0 ${
                                      s === 'habis' ? 'text-red-600' : 'text-amber-600'
                                    }`}
                                  />
                                  <span className="truncate">{item.name}</span>
                                </div>
                                <div className="text-[11px] font-mono tabular-nums text-slate-500 mt-0.5">
                                  {CATEGORY_META[item.category].label} · Sisa:{' '}
                                  {formatNumber(getFinalStock(item))} {item.unit}
                                </div>
                              </div>
                              <button
                                type="button"
                                onClick={() => {
                                  handleRecordIncoming(
                                    item.id,
                                    Math.max(1, item.minStock),
                                    'Restok cepat dari notifikasi'
                                  );
                                }}
                                className="px-2.5 py-1 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-200 rounded-md hover:bg-teal-100 whitespace-nowrap shrink-0"
                              >
                                +{Math.max(1, item.minStock)} {item.unit}
                              </button>
                            </div>
                          );
                        })
                      )}
                    </div>
                  </div>
                </>
              )}
            </div>

            {supportsDesktopFsApi ? (
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => handleDownloadExcel('xlsx')}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors whitespace-nowrap shrink-0"
                >
                  <Download className="w-3.5 h-3.5" />
                  Excel (.XLSX)
                </button>
                <button
                  type="button"
                  onClick={handleDownloadWord}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-900 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
                >
                  <Download className="w-3.5 h-3.5" />
                  Word (.DOCX)
                </button>
              </div>
            ) : (
              <button
                type="button"
                onClick={() => handleShareToWpsMobile('master')}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors whitespace-nowrap shrink-0"
              >
                <Share2 className="w-3.5 h-3.5" />
                <span>{isWebView ? 'Simpan WPS/XLS' : 'Buka di WPS HP'}</span>
              </button>
            )}
          </div>
        </header>

        {/* Quick Category Switcher */}
        {isCategoryTab(activeTab) && (
          <div className="px-4 sm:px-6 pt-4 max-w-[1440px] w-full mx-auto">
            <div className="flex flex-wrap items-center gap-2">
              {stockNavItems.map((cat) => {
                const isCurrent = activeTab === cat.id;
                const count = store.vegetables.filter((v) => v.category === cat.id).length;
                return (
                  <button
                    key={cat.id}
                    type="button"
                    onClick={() => navigateTab(cat.id)}
                    className={`inline-flex items-center gap-2 px-3.5 py-2 text-xs font-semibold rounded-lg border transition-colors whitespace-nowrap shrink-0 ${
                      isCurrent
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-100'
                    }`}
                  >
                    {cat.icon}
                    <span>{cat.label}</span>
                    <span
                      className={`font-mono tabular-nums ${
                        isCurrent ? 'text-slate-300' : 'text-slate-400'
                      }`}
                    >
                      ({count})
                    </span>
                  </button>
                );
              })}
            </div>
          </div>
        )}

        {/* Low Stock Strip */}
        {lowStockItems.length > 0 && isCategoryTab(activeTab) && (
          <div className="mx-4 sm:mx-6 mt-4 px-4 py-3 bg-amber-50 border border-amber-200 rounded-xl flex flex-wrap items-center justify-between gap-3 text-xs">
            <div className="flex items-center gap-2 text-amber-950">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
              <span>
                <span className="font-bold">{lowStockItems.length} item hampir habis:</span>{' '}
                {lowStockItems
                  .slice(0, 4)
                  .map((i) => `${i.name} (${formatNumber(getFinalStock(i))} ${i.unit})`)
                  .join(', ')}
                {lowStockItems.length > 4 ? ` dan ${lowStockItems.length - 4} lainnya` : ''}.
              </span>
            </div>
            <button
              type="button"
              onClick={() => setNotifOpen(true)}
              className="font-semibold text-amber-900 underline hover:text-amber-950 whitespace-nowrap shrink-0"
            >
              Lihat & Restok Cepat
            </button>
          </div>
        )}

        <main className="flex-1 p-4 sm:p-6 max-w-[1440px] w-full mx-auto">
          {isHydrating ? (
            <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-3 animate-pulse">
              <div className="h-5 w-64 bg-slate-200 rounded" />
              <div className="h-10 w-full bg-slate-100 rounded" />
              <div className="h-10 w-full bg-slate-100 rounded" />
              <div className="h-10 w-full bg-slate-100 rounded" />
            </div>
          ) : (
            <>
              {isCategoryTab(activeTab) && (
                <StockTableView
                  category={activeTab}
                  items={currentCategoryItems}
                  supportsDesktopFsApi={supportsDesktopFsApi}
                  isWebView={isWebView}
                  onUpdateItem={handleUpdateVegetable}
                  onAddItem={handleAddVegetable}
                  onDeleteItem={handleDeleteVegetable}
                  onRecordIncoming={handleRecordIncoming}
                  onSaveCategoryInPlace={handleSaveCategoryInPlace}
                  onSaveCategoryWordInPlace={handleSaveCategoryWordInPlace}
                  onDownloadCategoryExcel={handleDownloadCategoryExcel}
                />
              )}
              {activeTab === 'dashboard' && (
                <DashboardView
                  state={store}
                  onUpdateVegetable={handleUpdateVegetable}
                  onRecordIncoming={handleRecordIncoming}
                  onNavigateTab={(t) => navigateTab(t)}
                />
              )}
              {activeTab === 'prep' && (
                <PrepFormView
                  vegetables={store.vegetables}
                  prepRecords={store.prepRecords}
                  isWebView={isWebView}
                  onSavePrep={handleSavePrep}
                  onDeletePrep={handleDeletePrep}
                  onTriggerPrint2Up={handleTriggerPrepPrint2Up}
                />
              )}
              {activeTab === 'belanja' && (
                <ShoppingHistoryView
                  vegetables={store.vegetables}
                  shoppingHistory={store.shoppingHistory}
                  fullState={store}
                  onAddShopping={handleAddShopping}
                  onDeleteShopping={handleDeleteShopping}
                />
              )}
              {activeTab === 'ekspor' && (
                <ExportSyncView
                  state={store}
                  supportsDesktopFsApi={supportsDesktopFsApi}
                  inIframe={inIframe}
                  isWebView={isWebView}
                  connectedDirName={connectedDirName}
                  dirNeedsPermission={dirNeedsPermission}
                  localFileHandleName={localFileHandleName}
                  localAutoSaveStatus={localAutoSaveStatus}
                  onForceSyncNow={handleForceSyncNow}
                  onConnectExportDirectory={handleConnectExportDirectory}
                  onReconnectDirPermission={handleReconnectDirPermission}
                  onDisconnectExportDirectory={handleDisconnectExportDirectory}
                  onSaveAllToConnectedDirNow={handleSaveAllToConnectedDirNow}
                  onConnectLocalExcelFile={handleConnectLocalExcelFile}
                  onDisconnectLocalExcelFile={handleDisconnectLocalExcelFile}
                  onSaveCategoryInPlace={handleSaveCategoryInPlace}
                  onSaveCategoryWordInPlace={handleSaveCategoryWordInPlace}
                  onShareToWpsMobile={handleShareToWpsMobile}
                  onDownloadExcel={handleDownloadExcel}
                  onDownloadCategoryExcel={handleDownloadCategoryExcel}
                  onDownloadWord={handleDownloadWord}
                  onDownloadCategoryWord={handleDownloadCategoryWord}
                />
              )}
            </>
          )}
        </main>
      </div>
    </div>

      {/* Dedicated 2-Up A4 Landscape Print Sheet Portal */}
      <div id="prep-print-2up-portal" className="hidden">
        {printPrepPair && (
          <>
            <PrepHalfForm prep={printPrepPair.left} compact />
            <PrepHalfForm prep={printPrepPair.right} compact />
          </>
        )}
      </div>
    </>
  );
}
