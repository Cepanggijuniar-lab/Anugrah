import React, { useState } from 'react';
import {
  CheckCircle2,
  Copy,
  Download,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FolderCheck,
  FolderPlus,
  FolderSync,
  Image as ImageIcon,
  Info,
  Monitor,
  RefreshCw,
  Save,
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
import { downloadBytesUniversal } from '../utils/universalDownload.ts';
import { DOCX_MIME, buildPrepWordUint8Array } from '../utils/wordExport.ts';

interface ExportSyncViewProps {
  state: AppStoreState;
  supportsDesktopFsApi: boolean;
  inIframe: boolean;
  isWebView: boolean;
  connectedDirName: string | null;
  dirNeedsPermission: boolean;
  localFileHandleName: string | null;
  localAutoSaveStatus: string | null;
  onForceSyncNow: () => Promise<string>;
  onConnectExportDirectory: () => Promise<void>;
  onReconnectDirPermission: () => Promise<void>;
  onDisconnectExportDirectory: () => Promise<void>;
  onSaveAllToConnectedDirNow: () => Promise<void>;
  onConnectLocalExcelFile: () => Promise<void>;
  onDisconnectLocalExcelFile: () => Promise<void>;
  onSaveCategoryInPlace: (category: InventoryCategory, format: 'xlsx' | 'xls') => Promise<string>;
  onSaveCategoryWordInPlace: (category: InventoryCategory) => Promise<string>;
  onShareToWpsMobile: (target: 'master' | InventoryCategory) => Promise<string>;
  onDownloadExcel: (format: 'xlsx' | 'xls') => void;
  onDownloadCategoryExcel: (category: InventoryCategory, format: 'xlsx' | 'xls') => void;
  onDownloadWord: () => void;
  onDownloadCategoryWord: (category: InventoryCategory) => void;
}

export const ExportSyncView: React.FC<ExportSyncViewProps> = ({
  state,
  supportsDesktopFsApi,
  inIframe,
  isWebView,
  connectedDirName,
  dirNeedsPermission,
  localFileHandleName,
  localAutoSaveStatus,
  onForceSyncNow,
  onConnectExportDirectory,
  onReconnectDirPermission,
  onDisconnectExportDirectory,
  onSaveAllToConnectedDirNow,
  onConnectLocalExcelFile,
  onDisconnectLocalExcelFile,
  onSaveCategoryInPlace,
  onSaveCategoryWordInPlace,
  onShareToWpsMobile,
  onDownloadExcel,
  onDownloadCategoryExcel,
  onDownloadWord,
  onDownloadCategoryWord,
}) => {
  const [selectedMonth, setSelectedMonth] = useState<string>(
    new Date().toISOString().slice(0, 7)
  );
  const [inlineMsg, setInlineMsg] = useState<string | null>(null);
  const [isSyncingNow, setIsSyncingNow] = useState(false);
  const latestPrep = state.prepRecords[0] ?? null;

  const currentHref = typeof window !== 'undefined' ? window.location.href : '/';
  const liveExcelUrl =
    typeof window !== 'undefined'
      ? `${window.location.origin}/api/export/excel`
      : '/api/export/excel';
  const liveWordUrl =
    typeof window !== 'undefined'
      ? `${window.location.origin}/api/export/word`
      : '/api/export/word';

  const handleCopyLink = async (url: string, label: string) => {
    try {
      await navigator.clipboard.writeText(url);
      setInlineMsg(`Link file live ${label} berhasil disalin.`);
    } catch {
      setInlineMsg(`Salin link berikut: ${url}`);
    }
  };

  const handleTestAutoSaveNow = async () => {
    setIsSyncingNow(true);
    try {
      const msg = await onForceSyncNow();
      setInlineMsg(msg);
    } finally {
      setIsSyncingNow(false);
    }
  };

  return (
    <div className="space-y-6">
      {/* Section 1: Save Otomatis Tanpa Download + Status APK/PC */}
      <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="max-w-2xl">
            <h2 className="text-base font-bold text-slate-900">
              Save Otomatis Tanpa Download (Aplikasi Web, APK & PC)
            </h2>
            <p className="text-sm text-slate-600 mt-1 leading-relaxed">
              Setiap kali Anda mengisi atau mengubah angka, seluruh data langsung{' '}
              <span className="font-semibold text-slate-900">
                tersimpan otomatis di memori perangkat (IndexedDB + LocalStorage) & server
              </span>{' '}
              tanpa memicu download berulang dan tanpa kembali ke nol saat aplikasi ditutup.
            </p>
          </div>
          <div className="flex flex-col items-end gap-2">
            <div className="text-right text-xs text-slate-500 font-mono tabular-nums">
              <div>Revisi Data: #{state.syncRevision}</div>
              <div>{new Date(state.lastUpdated).toLocaleString('id-ID')}</div>
            </div>
            <button
              type="button"
              disabled={isSyncingNow}
              onClick={handleTestAutoSaveNow}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-slate-900 rounded-lg hover:bg-slate-800 disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <Save className="w-3.5 h-3.5" />
              {isSyncingNow ? 'Menyimpan...' : 'Simpan Otomatis Sekarang'}
            </button>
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
              className="font-semibold text-emerald-800 hover:underline shrink-0"
            >
              Tutup
            </button>
          </div>
        )}

        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {/* Card 1: MS Word & MS Excel untuk PC / Komputer */}
          <div className="border border-slate-200 rounded-xl p-4 bg-slate-50/70 space-y-3">
            <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
              <Monitor className="w-4 h-4 text-teal-700 shrink-0" />
              <span>Simpan MS Excel & MS Word (PC / Komputer)</span>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Ekspor file master lengkap (4 tabel stok + Form Prep + Riwayat Belanja) dalam format{' '}
              <strong>MS Word (.DOCX)</strong> atau <strong>MS Excel (.XLSX / .XLS)</strong> dengan
              warna, garis, dan perataan identik seperti web.
            </p>
            <div className="flex flex-wrap gap-2 pt-1">
              <button
                type="button"
                onClick={onDownloadWord}
                className="inline-flex items-center gap-1.5 px-3.5 py-2.5 text-xs font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 whitespace-nowrap shrink-0"
              >
                <FileText className="w-3.5 h-3.5" />
                Save MS Word (.DOCX)
              </button>
              <button
                type="button"
                onClick={() => onDownloadExcel('xlsx')}
                className="inline-flex items-center gap-1.5 px-3.5 py-2.5 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Save MS Excel (.XLSX)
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

          {/* Card 2: HP, WPS Office HP & APK WebIntoApp */}
          <div className="border border-slate-200 rounded-xl p-4 bg-teal-50/40 space-y-3">
            <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
              <Smartphone className="w-4 h-4 text-teal-700 shrink-0" />
              <span>Mode HP, WPS Office & APK (WebIntoApp)</span>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              {isWebView
                ? 'Terdeteksi mode Aplikasi Android (WebView/APK). Seluruh tombol ekspor (PNG, JPG, PDF, MS Excel, MS Word) terhubung via server HTTP agar otomatis tersimpan ke folder Download HP tanpa gagal.'
                : 'Di HP / APK WebIntoApp, ketuk tombol di bawah untuk menyimpan atau mengirim laporan ke aplikasi WPS Office, MS Word, atau MS Excel di HP Anda.'}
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
                {isWebView ? <Download className="w-3.5 h-3.5" /> : <Share2 className="w-3.5 h-3.5" />}
                {isWebView ? 'Simpan Excel ke HP / WPS' : 'Kirim Master ke WPS HP'}
              </button>
              <button
                type="button"
                onClick={() => handleCopyLink(liveExcelUrl, 'Excel (.xlsx)')}
                className="inline-flex items-center gap-1.5 px-3 py-2.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 whitespace-nowrap shrink-0"
              >
                <Copy className="w-3.5 h-3.5" />
                Salin Link Excel
              </button>
              <button
                type="button"
                onClick={() => handleCopyLink(liveWordUrl, 'Word (.docx)')}
                className="inline-flex items-center gap-1.5 px-3 py-2.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 whitespace-nowrap shrink-0"
              >
                <Copy className="w-3.5 h-3.5" />
                Salin Link Word
              </button>
            </div>
          </div>
        </div>

        {/* Desktop PC Folder Auto-Overwrite Panel (Handles iframe restriction cleanly!) */}
        {supportsDesktopFsApi && (
          <div className="border border-slate-200 rounded-xl p-4 bg-white space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
                {connectedDirName ? (
                  <FolderCheck className="w-4 h-4 text-emerald-700 shrink-0" />
                ) : (
                  <FolderPlus className="w-4 h-4 text-teal-700 shrink-0" />
                )}
                <span>Auto-Save ke Folder PC (Menimpa Excel & Word Tanpa Download & Tanpa Duplikat)</span>
              </div>
              {connectedDirName && (
                <span className="text-xs font-mono text-emerald-800 bg-emerald-50 px-2.5 py-1 rounded border border-emerald-200">
                  Folder: {connectedDirName}
                </span>
              )}
            </div>

            {inIframe ? (
              <div className="flex flex-wrap items-center justify-between gap-3 p-3 bg-amber-50 border border-amber-200 rounded-lg text-xs text-amber-950">
                <span>
                  Saat ini Anda membuka web di dalam frame pratinjau (iframe), sehingga browser
                  memblokir akses pilih folder PC. Buka di tab browser penuh agar fitur{' '}
                  <strong>Auto-Overwrite Folder PC</strong> aktif.
                </span>
                <a
                  href={currentHref}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 font-semibold text-white bg-amber-700 rounded-lg hover:bg-amber-800 whitespace-nowrap shrink-0"
                >
                  <ExternalLink className="w-3.5 h-3.5" />
                  Buka di Tab Browser PC
                </a>
              </div>
            ) : (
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
                        Timpa Semua File Excel & Word di Folder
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
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100"
                  >
                    <FolderPlus className="w-3.5 h-3.5" />
                    Pilih Folder PC (Auto-Save Excel & Word)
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
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50"
                  >
                    <FolderSync className="w-3.5 h-3.5" />
                    Atau Pilih 1 File Master (.xlsx)
                  </button>
                )}
              </div>
            )}
          </div>
        )}

        {localAutoSaveStatus && (
          <div className="flex items-start gap-2 px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-lg text-xs text-slate-700">
            <Info className="w-4 h-4 text-slate-500 mt-0.5 shrink-0" />
            <span>{localAutoSaveStatus}</span>
          </div>
        )}
      </div>

      {/* Section 2: Per-Category Exports (MS Word + MS Excel / WPS HP + PNG/JPG + PDF) */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
          <div>
            <h3 className="text-base font-bold text-slate-900">
              Ekspor MS Word, MS Excel / WPS, & Gambar (PNG / JPG)
            </h3>
            <p className="text-xs text-slate-500 mt-1">
              Berjalan penuh di PC, browser HP, maupun APK WebIntoApp untuk tiap tabel kategori.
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
                      Stok_{meta.fileSlug} (.xlsx / .docx) · {catItems.length} item
                    </div>
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      type="button"
                      onClick={async () => {
                        const msg = supportsDesktopFsApi
                          ? await onSaveCategoryWordInPlace(cat)
                          : (onDownloadCategoryWord(cat),
                            `Dokumen MS Word "Stok_${meta.fileSlug}.docx" diunduh.`);
                        setInlineMsg(msg);
                      }}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-sky-900 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100"
                    >
                      <FileText className="w-3.5 h-3.5" />
                      Word
                    </button>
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
                      <FileSpreadsheet className="w-3.5 h-3.5" />
                      {supportsDesktopFsApi ? 'Excel' : isWebView ? 'XLSX' : 'WPS HP'}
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
              <div className="flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  disabled={!latestPrep}
                  onClick={async () => {
                    if (!latestPrep) return;
                    const bytes = await buildPrepWordUint8Array(latestPrep);
                    const safeMenu = (latestPrep.namaMenu || 'Form_Prep').replace(/[^a-zA-Z0-9_-]+/g, '_');
                    await downloadBytesUniversal(
                      bytes,
                      `Form_Prep_${safeMenu}_${latestPrep.tanggal || 'hari_ini'}.docx`,
                      DOCX_MIME
                    );
                  }}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-sky-900 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 disabled:opacity-40"
                >
                  <FileText className="w-3.5 h-3.5" />
                  Word
                </button>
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
              Dokumen A4 rapi siap cetak untuk seluruh kategori, berjalan di PC, HP, maupun APK.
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
