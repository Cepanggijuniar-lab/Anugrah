import React, { useState } from 'react';
import {
  CheckCircle2,
  Copy,
  Download,
  FileSpreadsheet,
  FileText,
  FolderCheck,
  FolderPlus,
  FolderSync,
  Image as ImageIcon,
  Info,
  RefreshCw,
  Share2,
  Smartphone,
} from 'lucide-react';
import type { AppStoreState, InventoryCategory } from '../types/inventory.ts';
import { CATEGORY_META, INVENTORY_CATEGORIES } from '../types/inventory.ts';
import {
  exportDashboardImage,
  exportPrepFormImage,
  exportStockTableImage,
} from '../utils/imageExport.ts';
import {
  exportFullReportPDF,
  exportPrepPDF,
  exportStockPDF,
} from '../utils/pdfExport.ts';

interface ExportSyncViewProps {
  state: AppStoreState;
  supportsDesktopFsApi: boolean;
  connectedDirName: string | null;
  dirNeedsPermission: boolean;
  localFileHandleName: string | null;
  localAutoSaveStatus: string | null;
  onConnectExportDirectory: () => Promise<void>;
  onReconnectDirPermission: () => Promise<void>;
  onDisconnectExportDirectory: () => Promise<void>;
  onSaveAllToConnectedDirNow: () => Promise<void>;
  onConnectLocalExcelFile: () => Promise<void>;
  onDisconnectLocalExcelFile: () => Promise<void>;
  onSaveCategoryInPlace: (category: InventoryCategory, format: 'xlsx' | 'xls') => Promise<string>;
  onShareToWpsMobile: (target: 'master' | InventoryCategory) => Promise<string>;
  onDownloadExcel: (format: 'xlsx' | 'xls') => void;
  onDownloadCategoryExcel: (category: InventoryCategory, format: 'xlsx' | 'xls') => void;
}

export const ExportSyncView: React.FC<ExportSyncViewProps> = ({
  state,
  supportsDesktopFsApi,
  connectedDirName,
  dirNeedsPermission,
  localFileHandleName,
  localAutoSaveStatus,
  onConnectExportDirectory,
  onReconnectDirPermission,
  onDisconnectExportDirectory,
  onSaveAllToConnectedDirNow,
  onConnectLocalExcelFile,
  onDisconnectLocalExcelFile,
  onSaveCategoryInPlace,
  onShareToWpsMobile,
  onDownloadExcel,
  onDownloadCategoryExcel,
}) => {
  const [selectedMonth, setSelectedMonth] = useState<string>(
    new Date().toISOString().slice(0, 7)
  );
  const [inlineMsg, setInlineMsg] = useState<string | null>(null);
  const latestPrep = state.prepRecords[0] ?? null;

  const liveMasterUrl =
    typeof window !== 'undefined'
      ? `${window.location.origin}/api/export/excel`
      : '/api/export/excel';

  const handleCopyLiveLink = async () => {
    try {
      await navigator.clipboard.writeText(liveMasterUrl);
      setInlineMsg('Link file live (.xlsx) berhasil disalin.');
    } catch {
      setInlineMsg(`Salin link berikut: ${liveMasterUrl}`);
    }
  };

  return (
    <div className="space-y-6">
      {/* Section 1: Auto-Save Status + WPS HP Workflow */}
      <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="max-w-2xl">
            <h2 className="text-base font-bold text-slate-900">
              Auto-Save Data & Buka Langsung di WPS Office HP
            </h2>
            <p className="text-sm text-slate-600 mt-1 leading-relaxed">
              Seluruh perubahan stok Anda sudah <span className="font-semibold text-slate-900">tersimpan otomatis di aplikasi & server</span> (tidak akan hilang walau halaman ditutup). Gunakan tombol di bawah untuk membuka atau menyimpan file terbaru ke <span className="font-semibold text-slate-900">WPS Office HP</span> tanpa menumpuk file duplikat di folder Unduhan.
            </p>
          </div>
          <div className="text-right text-xs text-slate-500 font-mono tabular-nums">
            <div>Revisi Data: #{state.syncRevision}</div>
            <div>{new Date(state.lastUpdated).toLocaleString('id-ID')}</div>
          </div>
        </div>

        {inlineMsg && (
          <div className="px-4 py-2.5 bg-emerald-50 border border-emerald-200 rounded-lg flex items-center justify-between gap-3 text-xs text-emerald-950">
            <div className="flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>{inlineMsg}</span>
            </div>
            <button
              type="button"
              onClick={() => setInlineMsg(null)}
              className="font-semibold text-emerald-800 hover:underline"
            >
              Tutup
            </button>
          </div>
        )}

        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {/* Card 1: WPS HP Direct Share / Open */}
          <div className="border border-slate-200 rounded-xl p-4 bg-teal-50/40 space-y-3">
            <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
              <Smartphone className="w-4 h-4 text-teal-700 shrink-0" />
              <span>Buka / Simpan ke WPS Office HP</span>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Di HP (Android / iOS), browser membatasi akses tulis langsung ke folder internal HP. Ketuk tombol di bawah untuk mengirim file langsung ke aplikasi <strong>WPS Office</strong> di HP Anda (atau WPS Cloud agar tetap 1 file tanpa duplikat).
            </p>
            <div className="flex flex-wrap gap-2 pt-1">
              <button
                type="button"
                onClick={async () => {
                  const msg = await onShareToWpsMobile('master');
                  setInlineMsg(msg);
                }}
                className="inline-flex items-center gap-1.5 px-3.5 py-2.5 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 whitespace-nowrap shrink-0"
              >
                <Share2 className="w-3.5 h-3.5" />
                Kirim Master 7 Sheet ke WPS HP
              </button>
              <button
                type="button"
                onClick={() => onDownloadExcel('xlsx')}
                className="inline-flex items-center gap-1.5 px-3.5 py-2.5 text-xs font-semibold text-slate-800 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
              >
                <Download className="w-3.5 h-3.5" />
                Unduh .XLSX
              </button>
              <button
                type="button"
                onClick={() => onDownloadExcel('xls')}
                className="inline-flex items-center gap-1.5 px-3 py-2.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
              >
                .XLS
              </button>
            </div>
          </div>

          {/* Card 2: Server Single-File Auto-Save & Live Link */}
          <div className="border border-slate-200 rounded-xl p-4 bg-slate-50/70 space-y-3">
            <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>Save Otomatis Server (Selalu Terbaru, Tanpa Duplikat)</span>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Setiap kali Anda mengetik angka atau menyimpan Prep/Belanja, server otomatis menimpa file tunggal terbaru. Anda bisa membuka atau menyalin link file live di bawah ini kapan saja.
            </p>
            <div className="flex flex-wrap items-center gap-2">
              <a
                href="/api/export/excel"
                download="Tabel_Stok_Dapur_Master.xlsx"
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-slate-900 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                Ambil File Terbaru (.XLSX)
              </a>
              <button
                type="button"
                onClick={handleCopyLiveLink}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 whitespace-nowrap shrink-0"
              >
                <Copy className="w-3.5 h-3.5" />
                Salin Link Live
              </button>
            </div>
          </div>
        </div>

        {/* Desktop-Only Folder Auto-Overwrite Section (Hidden cleanly on mobile HP so users aren't confused!) */}
        {supportsDesktopFsApi && (
          <div className="border border-slate-200 rounded-xl p-4 bg-white space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
                {connectedDirName ? (
                  <FolderCheck className="w-4 h-4 text-emerald-700 shrink-0" />
                ) : (
                  <FolderPlus className="w-4 h-4 text-teal-700 shrink-0" />
                )}
                <span>Khusus Laptop/PC (Chrome/Edge): Auto-Overwrite Folder Lokal</span>
              </div>
              {connectedDirName && (
                <span className="text-xs font-mono text-emerald-800 bg-emerald-50 px-2.5 py-1 rounded border border-emerald-200">
                  Folder: {connectedDirName}
                </span>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {connectedDirName ? (
                <>
                  {dirNeedsPermission ? (
                    <button
                      type="button"
                      onClick={onReconnectDirPermission}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-amber-600 rounded-lg hover:bg-amber-700"
                    >
                      <RefreshCw className="w-3.5 h-3.5" />
                      Aktifkan Kembali Izin Folder
                    </button>
                  ) : (
                    <button
                      type="button"
                      onClick={onSaveAllToConnectedDirNow}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800"
                    >
                      <FolderSync className="w-3.5 h-3.5" />
                      Save Semua Jenis ke Folder
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={onDisconnectExportDirectory}
                    className="px-3 py-1.5 text-xs font-medium text-red-700 bg-red-50 border border-red-200 rounded-lg hover:bg-red-100"
                  >
                    Putuskan Folder
                  </button>
                </>
              ) : (
                <button
                  type="button"
                  onClick={onConnectExportDirectory}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100"
                >
                  <FolderPlus className="w-3.5 h-3.5" />
                  Pilih Folder Save PC
                </button>
              )}

              {localFileHandleName ? (
                <button
                  type="button"
                  onClick={onDisconnectLocalExcelFile}
                  className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 rounded-lg hover:bg-slate-200"
                >
                  Putuskan File ({localFileHandleName})
                </button>
              ) : (
                <button
                  type="button"
                  onClick={onConnectLocalExcelFile}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50"
                >
                  <FolderSync className="w-3.5 h-3.5" />
                  Atau Pilih 1 File Master (.xlsx)
                </button>
              )}
            </div>
          </div>
        )}

        {localAutoSaveStatus && (
          <div className="flex items-start gap-2 px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-lg text-xs text-slate-700">
            <Info className="w-4 h-4 text-slate-500 mt-0.5 shrink-0" />
            <span>{localAutoSaveStatus}</span>
          </div>
        )}
      </div>

      {/* Section 2: Per-Category Exports (WPS HP + PNG/JPG + PDF) */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
          <div>
            <h3 className="text-base font-bold text-slate-900">
              Buka di WPS HP & Gambar Jernih (PNG / JPG)
            </h3>
            <p className="text-xs text-slate-500 mt-1">
              Kirim langsung tiap kategori ke WPS Office HP atau unduh gambar resolusi tinggi 3x.
            </p>
          </div>

          <div className="divide-y divide-slate-200">
            {INVENTORY_CATEGORIES.map((cat) => {
              const meta = CATEGORY_META[cat];
              const catItems = state.vegetables.filter((v) => v.category === cat);
              return (
                <div key={cat} className="py-3 flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <div className="text-sm font-semibold text-slate-900">
                      Tabel Stok {meta.label}
                    </div>
                    <div className="text-xs text-slate-500 font-mono">
                      Stok_{meta.fileSlug}.xlsx · {catItems.length} item
                    </div>
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      type="button"
                      onClick={async () => {
                        const msg = supportsDesktopFsApi
                          ? await onSaveCategoryInPlace(cat, 'xlsx')
                          : await onShareToWpsMobile(cat);
                        setInlineMsg(msg);
                      }}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-emerald-900 bg-emerald-50 border border-emerald-200 rounded-lg hover:bg-emerald-100"
                    >
                      {supportsDesktopFsApi ? (
                        <FileSpreadsheet className="w-3.5 h-3.5" />
                      ) : (
                        <Share2 className="w-3.5 h-3.5" />
                      )}
                      {supportsDesktopFsApi ? 'Save XLSX' : 'WPS HP'}
                    </button>
                    <button
                      type="button"
                      onClick={() => onDownloadCategoryExcel(cat, 'xlsx')}
                      title="Unduh file .xlsx"
                      className="inline-flex items-center px-2 py-1.5 text-xs font-medium text-slate-600 bg-white border border-slate-200 rounded-lg hover:bg-slate-50"
                    >
                      <Download className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => exportStockTableImage(catItems, 'png', cat)}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200"
                    >
                      <ImageIcon className="w-3.5 h-3.5" />
                      PNG
                    </button>
                    <button
                      type="button"
                      onClick={() => exportStockTableImage(catItems, 'jpg', cat)}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200"
                    >
                      JPG
                    </button>
                  </div>
                </div>
              );
            })}

            <div className="py-3 flex flex-wrap items-center justify-between gap-3">
              <div>
                <div className="text-sm font-semibold text-slate-900">
                  Form Prep Dapur Terbaru
                </div>
                <div className="text-xs text-slate-500">
                  {latestPrep ? `${latestPrep.namaMenu} (${latestPrep.tanggal})` : 'Belum ada data prep'}
                </div>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  disabled={!latestPrep}
                  onClick={() => latestPrep && exportPrepFormImage(latestPrep, 'png')}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200 disabled:opacity-40"
                >
                  <ImageIcon className="w-3.5 h-3.5" />
                  PNG
                </button>
                <button
                  type="button"
                  disabled={!latestPrep}
                  onClick={() => latestPrep && exportPrepFormImage(latestPrep, 'jpg')}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200 disabled:opacity-40"
                >
                  <ImageIcon className="w-3.5 h-3.5" />
                  JPG
                </button>
              </div>
            </div>

            <div className="py-3 flex flex-wrap items-center justify-between gap-3">
              <div>
                <div className="text-sm font-semibold text-slate-900">
                  Ringkasan Dasbor & Top Pemakaian
                </div>
                <div className="text-xs text-slate-500">
                  KPI stok, gramasi, belanja bulanan, & grafik batang
                </div>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => exportDashboardImage(state, 'png')}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200"
                >
                  <ImageIcon className="w-3.5 h-3.5" />
                  PNG
                </button>
                <button
                  type="button"
                  onClick={() => exportDashboardImage(state, 'jpg')}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200"
                >
                  <ImageIcon className="w-3.5 h-3.5" />
                  JPG
                </button>
              </div>
            </div>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
          <div>
            <h3 className="text-base font-bold text-slate-900">
              Ekspor Laporan PDF Terstruktur
            </h3>
            <p className="text-xs text-slate-500 mt-1">
              Dokumen A4 rapi siap cetak untuk seluruh kategori maupun laporan gabungan.
            </p>
          </div>

          <div className="divide-y divide-slate-200">
            <div className="py-3 flex flex-wrap items-center justify-between gap-3">
              <div>
                <div className="text-sm font-semibold text-slate-900">
                  Laporan Lengkap (4 Tabel + Belanja + Prep)
                </div>
                <div className="flex items-center gap-2 mt-1">
                  <span className="text-xs text-slate-500">Periode belanja:</span>
                  <input
                    type="month"
                    value={selectedMonth}
                    onChange={(e) => setSelectedMonth(e.target.value)}
                    className="px-2 py-0.5 text-xs font-mono border border-slate-200 rounded"
                  />
                </div>
              </div>
              <button
                type="button"
                onClick={() => exportFullReportPDF(state, selectedMonth)}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-slate-900 rounded-lg hover:bg-slate-800 whitespace-nowrap shrink-0"
              >
                <FileText className="w-3.5 h-3.5" />
                Unduh PDF Lengkap
              </button>
            </div>

            {INVENTORY_CATEGORIES.map((cat) => {
              const meta = CATEGORY_META[cat];
              const catItems = state.vegetables.filter((v) => v.category === cat);
              return (
                <div key={cat} className="py-3 flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <div className="text-sm font-semibold text-slate-900">
                      PDF Tabel Stok {meta.label}
                    </div>
                    <div className="text-xs text-slate-500">
                      Format landscape A4 ({catItems.length} item)
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => exportStockPDF(catItems, cat)}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200 whitespace-nowrap shrink-0"
                  >
                    <FileText className="w-3.5 h-3.5" />
                    PDF {meta.label}
                  </button>
                </div>
              );
            })}

            <div className="py-3 flex flex-wrap items-center justify-between gap-3">
              <div>
                <div className="text-sm font-semibold text-slate-900">
                  PDF Form Prep Terbaru
                </div>
                <div className="text-xs text-slate-500">
                  Layout cetak form prep dapur (20 baris + total gramasi)
                </div>
              </div>
              <button
                type="button"
                disabled={!latestPrep}
                onClick={() => latestPrep && exportPrepPDF(latestPrep)}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200 disabled:opacity-40 whitespace-nowrap shrink-0"
              >
                <FileText className="w-3.5 h-3.5" />
                PDF Prep
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
