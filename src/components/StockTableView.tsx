import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowDownToLine,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileText,
  Image as ImageIcon,
  Plus,
  Search,
  Settings2,
  Share2,
  Trash2,
} from 'lucide-react';
import type {
  InventoryCategory,
  StockStatus,
  UnitType,
  VegetableItem,
} from '../types/inventory.ts';
import {
  CATEGORY_META,
  DEFAULT_GRAM_PER_UNIT,
  UNIT_OPTIONS,
  formatNumber,
  getFinalStock,
  getStockStatus,
  getTotalGrams,
} from '../types/inventory.ts';
import { exportStockTableImage } from '../utils/imageExport.ts';
import { exportStockPDF } from '../utils/pdfExport.ts';

interface StockTableViewProps {
  category: InventoryCategory;
  items: VegetableItem[];
  supportsDesktopFsApi: boolean;
  isWebView: boolean;
  onUpdateItem: (id: string, patch: Partial<VegetableItem>) => void;
  onAddItem: (item: Omit<VegetableItem, 'id' | 'updatedAt'>) => void;
  onDeleteItem: (id: string) => void;
  onRecordIncoming: (id: string, addedQty: number, note?: string) => void;
  onSaveCategoryInPlace: (category: InventoryCategory, format: 'xlsx' | 'xls') => Promise<string>;
  onSaveCategoryWordInPlace: (category: InventoryCategory) => Promise<string>;
  onDownloadCategoryExcel: (category: InventoryCategory, format: 'xlsx' | 'xls') => void;
}

export const StockTableView: React.FC<StockTableViewProps> = ({
  category,
  items,
  supportsDesktopFsApi,
  isWebView,
  onUpdateItem,
  onAddItem,
  onDeleteItem,
  onRecordIncoming,
  onSaveCategoryInPlace,
  onSaveCategoryWordInPlace,
  onDownloadCategoryExcel,
}) => {
  const meta = CATEGORY_META[category];

  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<'all' | StockStatus>('all');
  const [showAddModal, setShowAddModal] = useState(false);
  const [showIncomingModal, setShowIncomingModal] = useState(false);
  const [editingConfigId, setEditingConfigId] = useState<string | null>(null);
  const [confirmDeleteItem, setConfirmDeleteItem] = useState<VegetableItem | null>(null);
  const [saveNotice, setSaveNotice] = useState<string | null>(null);
  const [isSavingExcel, setIsSavingExcel] = useState(false);

  const [newName, setNewName] = useState('');
  const [newUnit, setNewUnit] = useState<UnitType>(meta.defaultUnit);
  const [newQty, setNewQty] = useState('0');
  const [newIncoming, setNewIncoming] = useState('0');
  const [newGramPerUnit, setNewGramPerUnit] = useState(
    String(DEFAULT_GRAM_PER_UNIT[meta.defaultUnit])
  );
  const [newMinStock, setNewMinStock] = useState(meta.defaultUnit === 'gram' ? '100' : '1');

  const [incItemId, setIncItemId] = useState<string>(items[0]?.id ?? '');
  const [incQty, setIncQty] = useState('1');
  const [incNote, setIncNote] = useState('Barang masuk gudang');

  useEffect(() => {
    setSearchQuery('');
    setStatusFilter('all');
    setEditingConfigId(null);
    setSaveNotice(null);
    setNewUnit(meta.defaultUnit);
    setNewGramPerUnit(String(DEFAULT_GRAM_PER_UNIT[meta.defaultUnit]));
    setNewMinStock(meta.defaultUnit === 'gram' ? '100' : '1');
    setIncItemId(items[0]?.id ?? '');
  }, [category, meta.defaultUnit]);

  const filteredItems = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return items.filter((v) => {
      const matchesName = !q || v.name.toLowerCase().includes(q);
      const status = getStockStatus(v);
      const matchesStatus = statusFilter === 'all' || status === statusFilter;
      return matchesName && matchesStatus;
    });
  }, [items, searchQuery, statusFilter]);

  const totals = useMemo(() => {
    return filteredItems.reduce(
      (acc, v) => {
        acc.qty += v.qty;
        acc.incoming += v.incoming;
        acc.outgoing += v.outgoing;
        acc.final += getFinalStock(v);
        acc.grams += getTotalGrams(v);
        return acc;
      },
      { qty: 0, incoming: 0, outgoing: 0, final: 0, grams: 0 }
    );
  }, [filteredItems]);

  const countsByStatus = useMemo(() => {
    let aman = 0;
    let hampir = 0;
    let habis = 0;
    let kosong = 0;
    items.forEach((v) => {
      const s = getStockStatus(v);
      if (s === 'aman') aman++;
      else if (s === 'hampir_habis') hampir++;
      else if (s === 'habis') habis++;
      else kosong++;
    });
    return { aman, hampir, habis, kosong };
  }, [items]);

  const handleAddSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = newName.trim();
    if (!trimmed) return;
    onAddItem({
      category,
      name: trimmed,
      unit: newUnit,
      qty: Math.max(0, Number(newQty) || 0),
      incoming: Math.max(0, Number(newIncoming) || 0),
      outgoing: 0,
      gramPerUnit: Math.max(1, Number(newGramPerUnit) || DEFAULT_GRAM_PER_UNIT[newUnit]),
      minStock: Math.max(0, Number(newMinStock) || 1),
    });
    setNewName('');
    setNewQty('0');
    setNewIncoming('0');
    setShowAddModal(false);
  };

  const handleIncomingSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const targetId = incItemId || items[0]?.id;
    const qtyNum = Number(incQty) || 0;
    if (!targetId || qtyNum <= 0) return;
    onRecordIncoming(targetId, qtyNum, incNote.trim() || `Barang masuk (${meta.label})`);
    setIncQty('1');
    setShowIncomingModal(false);
  };

  const handleNumberChange = (
    id: string,
    field: 'qty' | 'incoming' | 'outgoing' | 'gramPerUnit' | 'minStock',
    raw: string
  ) => {
    const parsed = raw === '' ? 0 : Math.max(0, Number(raw));
    if (Number.isNaN(parsed)) return;
    onUpdateItem(id, { [field]: parsed });
  };

  const handleSaveWps = async () => {
    setIsSavingExcel(true);
    try {
      const msg = await onSaveCategoryInPlace(category, 'xlsx');
      setSaveNotice(msg);
    } finally {
      setIsSavingExcel(false);
    }
  };

  const handleSaveWord = async () => {
    setIsSavingExcel(true);
    try {
      const msg = await onSaveCategoryWordInPlace(category);
      setSaveNotice(msg);
    } finally {
      setIsSavingExcel(false);
    }
  };

  return (
    <div className="space-y-5">
      {/* Toolbar & Actions */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div className="flex flex-wrap items-center gap-3">
          <div className="relative w-full sm:w-64">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder={`Cari ${meta.label.toLowerCase()}...`}
              className="w-full pl-9 pr-3 py-2 text-sm bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-700"
            />
          </div>

          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg overflow-x-auto">
            <button
              type="button"
              onClick={() => setStatusFilter('all')}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                statusFilter === 'all'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Semua ({items.length})
            </button>
            <button
              type="button"
              onClick={() => setStatusFilter('aman')}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                statusFilter === 'aman'
                  ? 'bg-white text-emerald-700 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Aman ({countsByStatus.aman})
            </button>
            <button
              type="button"
              onClick={() => setStatusFilter('hampir_habis')}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                statusFilter === 'hampir_habis'
                  ? 'bg-white text-amber-700 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Hampir Habis ({countsByStatus.hampir})
            </button>
            <button
              type="button"
              onClick={() => setStatusFilter('habis')}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                statusFilter === 'habis'
                  ? 'bg-white text-red-700 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Habis ({countsByStatus.habis})
            </button>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            disabled={items.length === 0}
            onClick={() => {
              setIncItemId(items[0]?.id ?? '');
              setShowIncomingModal(true);
            }}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100 transition-colors whitespace-nowrap shrink-0 disabled:opacity-40"
          >
            <ArrowDownToLine className="w-3.5 h-3.5" />
            Catat Barang Masuk
          </button>

          <button
            type="button"
            onClick={() => {
              setNewUnit(meta.defaultUnit);
              setNewGramPerUnit(String(DEFAULT_GRAM_PER_UNIT[meta.defaultUnit]));
              setNewMinStock(meta.defaultUnit === 'gram' ? '100' : '1');
              setShowAddModal(true);
            }}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors whitespace-nowrap shrink-0"
          >
            <Plus className="w-3.5 h-3.5" />
            Tambah Item Baru
          </button>

          <div className="h-5 w-px bg-slate-200 hidden sm:block mx-1" />

          <button
            type="button"
            onClick={() => exportStockTableImage(items, 'png', category)}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            title="Unduh gambar PNG kualitas tinggi"
          >
            <ImageIcon className="w-3.5 h-3.5" />
            PNG
          </button>
          <button
            type="button"
            onClick={() => exportStockTableImage(items, 'jpg', category)}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            title="Unduh gambar JPG kualitas tinggi"
          >
            <ImageIcon className="w-3.5 h-3.5" />
            JPG
          </button>
          <button
            type="button"
            onClick={() => exportStockPDF(items, category)}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            PDF
          </button>
          <button
            type="button"
            disabled={isSavingExcel}
            onClick={handleSaveWps}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-emerald-900 bg-emerald-50 border border-emerald-200 rounded-lg hover:bg-emerald-100 transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
          >
            {supportsDesktopFsApi || isWebView ? (
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
            ) : (
              <Share2 className="w-3.5 h-3.5 text-emerald-700" />
            )}
            {isSavingExcel
              ? 'Menyiapkan...'
              : supportsDesktopFsApi
              ? 'Excel / WPS'
              : isWebView
              ? 'Simpan WPS/XLS'
              : 'Buka di WPS HP'}
          </button>
          <button
            type="button"
            disabled={isSavingExcel}
            onClick={handleSaveWord}
            title={`Simpan MS Word (Stok_${meta.fileSlug}.docx)`}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-sky-900 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
          >
            <FileText className="w-3.5 h-3.5 text-sky-700" />
            Word
          </button>
          <button
            type="button"
            onClick={() => onDownloadCategoryExcel(category, 'xlsx')}
            title={`Unduh salinan Stok_${meta.fileSlug}.xlsx`}
            className="inline-flex items-center gap-1.5 px-2.5 py-2 text-xs font-medium text-slate-600 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <Download className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {saveNotice && (
        <div className="px-4 py-2.5 bg-emerald-50 border border-emerald-200 rounded-xl flex items-center justify-between gap-3 text-xs text-emerald-950">
          <div className="flex items-center gap-2">
            <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
            <span>{saveNotice}</span>
          </div>
          <button
            type="button"
            onClick={() => setSaveNotice(null)}
            className="text-emerald-800 font-semibold hover:underline"
          >
            Tutup
          </button>
        </div>
      )}

      {/* Category Inventory Table */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
          <div>
            <h2 className="text-sm font-bold text-slate-900 tracking-tight">
              Laporan Stok & Gramasi {meta.label}
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Setiap perubahan otomatis tersimpan di memori perangkat & server (tanpa perlu download). Gunakan tombol <strong>Excel / WPS</strong> atau <strong>Word</strong> untuk menyimpan dokumen.
            </p>
          </div>
          <div className="text-xs text-slate-500 font-mono tabular-nums">
            Rumus: Hasil Akhir = Qty + Masuk - Keluar
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse min-w-[1040px]">
            <thead>
              <tr className="bg-slate-900 text-white text-xs font-semibold">
                <th className="py-3 px-3 text-center w-12 border-r border-slate-800">No</th>
                <th className="py-3 px-4 border-r border-slate-800 min-w-[210px]">
                  {meta.itemColumnLabel}
                </th>
                <th className="py-3 px-3 text-center border-r border-slate-800 w-32">Satuan</th>
                <th className="py-3 px-3 text-right border-r border-slate-800 w-28">Qty</th>
                <th className="py-3 px-3 text-right border-r border-slate-800 w-32">Barang Masuk</th>
                <th className="py-3 px-3 text-right border-r border-slate-800 w-32">Barang Keluar</th>
                <th className="py-3 px-3 text-right border-r border-slate-800 w-32">Hasil Akhir</th>
                <th className="py-3 px-4 text-right border-r border-slate-800 w-40">Total Gramasi</th>
                <th className="py-3 px-3 text-center border-r border-slate-800 w-32">Status</th>
                <th className="py-3 px-3 text-center w-24">Aksi</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200 text-sm">
              {filteredItems.length === 0 ? (
                <tr>
                  <td colSpan={10} className="py-12 text-center text-slate-500">
                    <p className="font-medium text-slate-700">
                      Tidak ada item {meta.label.toLowerCase()} yang cocok.
                    </p>
                    <p className="text-xs mt-1">
                      Ubah kata kunci pencarian/filter atau tambahkan item baru.
                    </p>
                  </td>
                </tr>
              ) : (
                filteredItems.map((item, idx) => {
                  const finalStock = getFinalStock(item);
                  const totalGrams = getTotalGrams(item);
                  const status = getStockStatus(item);
                  const isEditingConfig = editingConfigId === item.id;

                  return (
                    <React.Fragment key={item.id}>
                      <tr
                        className={`transition-colors hover:bg-teal-50/40 ${
                          idx % 2 === 0 ? 'bg-white' : 'bg-slate-50/60'
                        }`}
                      >
                        <td className="py-2 px-3 text-center font-mono text-xs text-slate-500 tabular-nums border-r border-slate-100">
                          {idx + 1}
                        </td>
                        <td className="py-2 px-4 border-r border-slate-100">
                          <input
                            type="text"
                            value={item.name}
                            onChange={(e) => onUpdateItem(item.id, { name: e.target.value })}
                            aria-label={`${meta.itemColumnLabel} baris ${idx + 1}`}
                            className="w-full bg-transparent font-medium text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600 rounded px-1.5 py-1"
                          />
                        </td>
                        <td className="py-2 px-2.5 border-r border-slate-100">
                          <select
                            value={item.unit}
                            onChange={(e) => {
                              const nextUnit = e.target.value as UnitType;
                              onUpdateItem(item.id, {
                                unit: nextUnit,
                                gramPerUnit: DEFAULT_GRAM_PER_UNIT[nextUnit],
                              });
                            }}
                            aria-label={`Satuan ${item.name}`}
                            className="w-full bg-white border border-slate-200 rounded-md px-2 py-1.5 text-xs font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-700"
                          >
                            {UNIT_OPTIONS.map((u) => (
                              <option key={u} value={u}>
                                {u}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td className="py-2 px-2.5 border-r border-slate-100">
                          <input
                            type="number"
                            min="0"
                            step="any"
                            value={item.qty}
                            onChange={(e) => handleNumberChange(item.id, 'qty', e.target.value)}
                            aria-label={`Qty awal ${item.name}`}
                            className="w-full text-right font-mono text-xs tabular-nums bg-white border border-slate-200 rounded-md px-2 py-1.5 text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-700"
                          />
                        </td>
                        <td className="py-2 px-2.5 border-r border-slate-100">
                          <input
                            type="number"
                            min="0"
                            step="any"
                            value={item.incoming}
                            onChange={(e) =>
                              handleNumberChange(item.id, 'incoming', e.target.value)
                            }
                            aria-label={`Barang masuk ${item.name}`}
                            className="w-full text-right font-mono text-xs tabular-nums bg-emerald-50/40 border border-emerald-200 rounded-md px-2 py-1.5 text-emerald-900 focus:outline-none focus:ring-2 focus:ring-emerald-600/20 focus:border-emerald-700"
                          />
                        </td>
                        <td className="py-2 px-2.5 border-r border-slate-100">
                          <input
                            type="number"
                            min="0"
                            step="any"
                            value={item.outgoing}
                            onChange={(e) =>
                              handleNumberChange(item.id, 'outgoing', e.target.value)
                            }
                            aria-label={`Barang keluar ${item.name}`}
                            className="w-full text-right font-mono text-xs tabular-nums bg-amber-50/40 border border-amber-200 rounded-md px-2 py-1.5 text-amber-900 focus:outline-none focus:ring-2 focus:ring-amber-600/20 focus:border-amber-700"
                          />
                        </td>
                        <td className="py-2 px-3 text-right font-mono text-sm font-bold tabular-nums border-r border-slate-100 text-slate-900">
                          {formatNumber(finalStock)}
                          <span className="ml-1 text-[11px] font-sans font-normal text-slate-500">
                            {item.unit}
                          </span>
                        </td>
                        <td className="py-2 px-4 text-right font-mono text-sm font-semibold tabular-nums border-r border-slate-100 text-slate-900">
                          {formatNumber(totalGrams)} g
                        </td>
                        <td className="py-2 px-3 text-center border-r border-slate-100">
                          {status === 'kosong' ? (
                            <span className="text-xs font-medium text-slate-400">Belum Diisi</span>
                          ) : status === 'habis' ? (
                            <span className="inline-flex items-center gap-1 text-xs font-semibold text-red-700">
                              <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                              Stok Habis
                            </span>
                          ) : status === 'hampir_habis' ? (
                            <span className="inline-flex items-center gap-1 text-xs font-semibold text-amber-700">
                              <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                              Hampir Habis
                            </span>
                          ) : (
                            <span className="text-xs font-medium text-emerald-700">Stok Aman</span>
                          )}
                        </td>
                        <td className="py-2 px-2 text-center">
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() =>
                                setEditingConfigId(isEditingConfig ? null : item.id)
                              }
                              title="Atur konversi gramasi & batas minimum stok"
                              className={`p-1.5 rounded-md transition-colors ${
                                isEditingConfig
                                  ? 'bg-teal-100 text-teal-800'
                                  : 'text-slate-500 hover:bg-slate-100 hover:text-slate-900'
                              }`}
                            >
                              <Settings2 className="w-4 h-4" />
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteItem(item)}
                              title={`Hapus ${item.name}`}
                              className="p-1.5 rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 transition-colors"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </div>
                        </td>
                      </tr>

                      {isEditingConfig && (
                        <tr className="bg-slate-50 border-y border-slate-200">
                          <td colSpan={10} className="px-6 py-3">
                            <div className="flex flex-wrap items-center gap-6 text-xs">
                              <div className="font-semibold text-slate-800">
                                Pengaturan {item.name}:
                              </div>
                              <label className="flex items-center gap-2 text-slate-600">
                                <span>Gramasi per 1 {item.unit}:</span>
                                <input
                                  type="number"
                                  min="1"
                                  value={item.gramPerUnit}
                                  onChange={(e) =>
                                    handleNumberChange(item.id, 'gramPerUnit', e.target.value)
                                  }
                                  className="w-24 px-2 py-1 font-mono tabular-nums bg-white border border-slate-300 rounded text-slate-900"
                                />
                                <span className="text-slate-500">gram</span>
                              </label>
                              <label className="flex items-center gap-2 text-slate-600">
                                <span>Notifikasi jika stok &le;:</span>
                                <input
                                  type="number"
                                  min="0"
                                  step="any"
                                  value={item.minStock}
                                  onChange={(e) =>
                                    handleNumberChange(item.id, 'minStock', e.target.value)
                                  }
                                  className="w-20 px-2 py-1 font-mono tabular-nums bg-white border border-slate-300 rounded text-slate-900"
                                />
                                <span className="text-slate-500">{item.unit}</span>
                              </label>
                              <button
                                type="button"
                                onClick={() => setEditingConfigId(null)}
                                className="ml-auto px-3 py-1 font-medium text-teal-800 bg-teal-50 border border-teal-200 rounded hover:bg-teal-100"
                              >
                                Tutup
                              </button>
                            </div>
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  );
                })
              )}
            </tbody>
            <tfoot>
              <tr className="bg-sky-50 border-t-2 border-slate-300 font-bold text-slate-900 text-sm">
                <td className="py-3 px-3 text-center" />
                <td className="py-3 px-4">TOTAL</td>
                <td className="py-3 px-3 text-center text-xs text-slate-500">-</td>
                <td className="py-3 px-3 text-right font-mono tabular-nums">
                  {formatNumber(totals.qty)}
                </td>
                <td className="py-3 px-3 text-right font-mono tabular-nums text-emerald-800">
                  {formatNumber(totals.incoming)}
                </td>
                <td className="py-3 px-3 text-right font-mono tabular-nums text-amber-800">
                  {formatNumber(totals.outgoing)}
                </td>
                <td className="py-3 px-3 text-right font-mono tabular-nums">
                  {formatNumber(totals.final)}
                </td>
                <td className="py-3 px-4 text-right font-mono tabular-nums">
                  {formatNumber(totals.grams)} g
                  <span className="block text-[11px] font-normal text-slate-500">
                    ({(totals.grams / 1000).toFixed(2)} Kg)
                  </span>
                </td>
                <td colSpan={2} className="py-3 px-3 text-center text-xs text-slate-500">
                  {filteredItems.length} Item
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>

      {/* Add New Item Modal */}
      {showAddModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4">
          <div className="bg-white border border-slate-200 rounded-xl w-full max-w-md p-6 shadow-lg">
            <h3 className="text-base font-bold text-slate-900">
              Tambah Item {meta.label} Baru
            </h3>
            <p className="text-xs text-slate-500 mt-1">
              Item baru akan langsung masuk ke daftar tabel {meta.label} dan terhubung ke Form Prep maupun Riwayat Belanja.
            </p>
            <form onSubmit={handleAddSubmit} className="mt-4 space-y-3.5">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  {meta.itemColumnLabel}
                </label>
                <input
                  type="text"
                  required
                  value={newName}
                  onChange={(e) => setNewName(e.target.value)}
                  placeholder={`Masukkan nama ${meta.label.toLowerCase()}...`}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-700"
                />
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Satuan
                  </label>
                  <select
                    value={newUnit}
                    onChange={(e) => {
                      const u = e.target.value as UnitType;
                      setNewUnit(u);
                      setNewGramPerUnit(String(DEFAULT_GRAM_PER_UNIT[u]));
                    }}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                  >
                    {UNIT_OPTIONS.map((u) => (
                      <option key={u} value={u}>
                        {u}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Gramasi per 1 {newUnit}
                  </label>
                  <input
                    type="number"
                    min="1"
                    required
                    value={newGramPerUnit}
                    onChange={(e) => setNewGramPerUnit(e.target.value)}
                    className="w-full px-3 py-2 text-sm font-mono tabular-nums border border-slate-300 rounded-lg"
                  />
                </div>
              </div>

              <div className="grid grid-cols-3 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Qty Awal
                  </label>
                  <input
                    type="number"
                    min="0"
                    step="any"
                    value={newQty}
                    onChange={(e) => setNewQty(e.target.value)}
                    className="w-full px-3 py-2 text-sm font-mono tabular-nums border border-slate-300 rounded-lg"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Barang Masuk
                  </label>
                  <input
                    type="number"
                    min="0"
                    step="any"
                    value={newIncoming}
                    onChange={(e) => setNewIncoming(e.target.value)}
                    className="w-full px-3 py-2 text-sm font-mono tabular-nums border border-slate-300 rounded-lg"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">
                    Batas Min
                  </label>
                  <input
                    type="number"
                    min="0"
                    step="any"
                    value={newMinStock}
                    onChange={(e) => setNewMinStock(e.target.value)}
                    className="w-full px-3 py-2 text-sm font-mono tabular-nums border border-slate-300 rounded-lg"
                  />
                </div>
              </div>

              <div className="flex justify-end gap-2 pt-3 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setShowAddModal(false)}
                  className="px-4 py-2 text-xs font-medium text-slate-700 bg-slate-100 rounded-lg hover:bg-slate-200"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800"
                >
                  Simpan Item
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Quick Record Incoming Stock Modal */}
      {showIncomingModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4">
          <div className="bg-white border border-slate-200 rounded-xl w-full max-w-md p-6 shadow-lg">
            <h3 className="text-base font-bold text-slate-900">
              Catat Barang Masuk ({meta.label})
            </h3>
            <p className="text-xs text-slate-500 mt-1">
              Jumlah barang masuk otomatis ditambahkan ke stok utama dan tercatat di grafik tren real-time.
            </p>
            <form onSubmit={handleIncomingSubmit} className="mt-4 space-y-3.5">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Pilih Item {meta.label}
                </label>
                <select
                  value={incItemId}
                  onChange={(e) => setIncItemId(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  {items.map((v) => (
                    <option key={v.id} value={v.id}>
                      {v.name} (Stok saat ini: {formatNumber(getFinalStock(v))} {v.unit})
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Jumlah Masuk (
                  {items.find((v) => v.id === incItemId)?.unit ?? meta.defaultUnit})
                </label>
                <input
                  type="number"
                  min="0.01"
                  step="any"
                  required
                  value={incQty}
                  onChange={(e) => setIncQty(e.target.value)}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Keterangan
                </label>
                <input
                  type="text"
                  value={incNote}
                  onChange={(e) => setIncNote(e.target.value)}
                  placeholder="Contoh: Kiriman supplier pagi"
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                />
              </div>
              <div className="flex justify-end gap-2 pt-3 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setShowIncomingModal(false)}
                  className="px-4 py-2 text-xs font-medium text-slate-700 bg-slate-100 rounded-lg hover:bg-slate-200"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 text-xs font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800"
                >
                  Tambahkan ke Stok
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Delete Confirmation Modal */}
      {confirmDeleteItem && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4">
          <div className="bg-white border border-slate-200 rounded-xl w-full max-w-sm p-6 shadow-lg">
            <h3 className="text-base font-bold text-slate-900">Hapus Item?</h3>
            <p className="text-sm text-slate-600 mt-2">
              Item <span className="font-semibold text-slate-900">{confirmDeleteItem.name}</span> akan dihapus dari daftar stok {meta.label}.
            </p>
            <div className="flex justify-end gap-2 mt-5">
              <button
                type="button"
                onClick={() => setConfirmDeleteItem(null)}
                className="px-4 py-2 text-xs font-medium text-slate-700 bg-slate-100 rounded-lg hover:bg-slate-200"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={() => {
                  onDeleteItem(confirmDeleteItem.id);
                  setConfirmDeleteItem(null);
                }}
                className="px-4 py-2 text-xs font-semibold text-white bg-red-600 rounded-lg hover:bg-red-700"
              >
                Ya, Hapus Item
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
