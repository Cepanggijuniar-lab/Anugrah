import React, { useMemo, useState } from 'react';
import {
  CheckCircle2,
  ClipboardList,
  Eye,
  FileText,
  Image as ImageIcon,
  Plus,
  Printer,
  RotateCcw,
  Trash2,
  X,
} from 'lucide-react';
import { createEmptyPrepRows } from '../data/initialData.ts';
import type { PrepRecord, PrepRow, UnitType, VegetableItem } from '../types/inventory.ts';
import {
  CATEGORY_META,
  DEFAULT_GRAM_PER_UNIT,
  INVENTORY_CATEGORIES,
  UNIT_OPTIONS,
  convertUnitQty,
  formatNumber,
  getFinalStock,
} from '../types/inventory.ts';
import { exportPrepFormImage, exportPrepPrint2UpImage } from '../utils/imageExport.ts';
import { exportPrepPDF, exportPrepPrint2UpPDF } from '../utils/pdfExport.ts';
import { downloadBytesUniversal } from '../utils/universalDownload.ts';
import { DOCX_MIME, buildPrepWordUint8Array } from '../utils/wordExport.ts';
import { PrepHalfForm } from './PrepPrintSheet.tsx';

interface PrepFormViewProps {
  vegetables: VegetableItem[];
  prepRecords: PrepRecord[];
  isWebView: boolean;
  onSavePrep: (prep: Omit<PrepRecord, 'id' | 'createdAt'>) => void;
  onDeletePrep: (id: string) => void;
  onTriggerPrint2Up: (leftPrep: PrepRecord, rightPrep?: PrepRecord) => 'apk-pdf' | 'browser-print';
}

export const PrepFormView: React.FC<PrepFormViewProps> = ({
  vegetables,
  prepRecords,
  isWebView,
  onSavePrep,
  onDeletePrep,
  onTriggerPrint2Up,
}) => {
  const today = new Date().toISOString().slice(0, 10);

  const [divisi, setDivisi] = useState('Hot Kitchen');
  const [tanggal, setTanggal] = useState(today);
  const [namaMenu, setNamaMenu] = useState('');
  const [nama, setNama] = useState('');
  const [rows, setRows] = useState<PrepRow[]>(() => createEmptyPrepRows(20));
  const [manualFinalGrams, setManualFinalGrams] = useState<string>('');
  const [totalPack, setTotalPack] = useState<string>('1');
  const [note, setNote] = useState('');
  const [selectedHistoryId, setSelectedHistoryId] = useState<string | null>(null);
  const [feedbackMsg, setFeedbackMsg] = useState<string | null>(null);
  const [printModalLeft, setPrintModalLeft] = useState<PrepRecord | null>(null);
  const [rightPairId, setRightPairId] = useState<string>('__same__');

  const groupedItems = useMemo(() => {
    return INVENTORY_CATEGORIES.map((cat) => ({
      category: cat,
      label: CATEGORY_META[cat].label,
      items: vegetables.filter((v) => v.category === cat),
    })).filter((g) => g.items.length > 0);
  }, [vegetables]);

  const computedTotalGrams = useMemo(() => {
    return rows.reduce((sum, r) => {
      const qtyNum = Number(r.qty);
      if (!r.materialName || !qtyNum || qtyNum <= 0) return sum;
      const veg = vegetables.find((v) => v.id === r.vegetableId);
      const rowUnit = (r.unit || veg?.unit || 'gram') as UnitType;
      const gramPerUnit = veg ? veg.gramPerUnit : DEFAULT_GRAM_PER_UNIT[rowUnit];
      const grams = convertUnitQty(qtyNum, rowUnit, 'gram', gramPerUnit);
      return sum + grams;
    }, 0);
  }, [rows, vegetables]);

  const effectiveFinalGrams =
    manualFinalGrams !== '' ? Math.max(0, Number(manualFinalGrams) || 0) : Math.round(computedTotalGrams);
  const effectivePacks = Math.max(1, Number(totalPack) || 1);
  const gramsPerPack = Math.round((effectiveFinalGrams / effectivePacks) * 100) / 100;

  const activeDraftRecord: PrepRecord = {
    id: selectedHistoryId ?? 'draft',
    divisi,
    tanggal,
    namaMenu: namaMenu || 'Draft Prep',
    nama,
    rows,
    totalFinalGrams: effectiveFinalGrams,
    totalPack: effectivePacks,
    gramsPerPack,
    note,
    stockDeducted: false,
    createdAt: new Date().toISOString(),
  };

  const handleExportPrepWord = async (rec: PrepRecord) => {
    const bytes = await buildPrepWordUint8Array(rec);
    const safeMenu = (rec.namaMenu || 'Form_Prep').replace(/[^a-zA-Z0-9_-]+/g, '_');
    await downloadBytesUniversal(
      bytes,
      `Form_Prep_${safeMenu}_${rec.tanggal || 'hari_ini'}.docx`,
      DOCX_MIME
    );
  };

  const handlePrint2UpDirect = (leftRec: PrepRecord, rightRec?: PrepRecord) => {
    const mode = onTriggerPrint2Up(leftRec, rightRec);
    if (mode === 'apk-pdf') {
      setFeedbackMsg(
        'PDF Siap Cetak A4 Landscape (2 Tabel) disimpan ke folder Download HP — buka file lalu tekan Cetak/Print di HP atau aplikasi printer Anda.'
      );
    }
  };

  const openPrintPreview2Up = (rec: PrepRecord) => {
    setPrintModalLeft(rec);
    setRightPairId('__same__');
  };

  const resolvedRightPrep = useMemo(() => {
    if (!printModalLeft) return null;
    if (rightPairId === '__same__') return printModalLeft;
    return prepRecords.find((p) => p.id === rightPairId) ?? printModalLeft;
  }, [printModalLeft, rightPairId, prepRecords]);

  const handleSelectMaterial = (index: number, vegId: string) => {
    setRows((prev) => {
      const next = [...prev];
      if (!vegId) {
        next[index] = { ...next[index], vegetableId: null, materialName: '', unit: '' };
        return next;
      }
      const veg = vegetables.find((v) => v.id === vegId);
      if (!veg) return prev;
      next[index] = {
        ...next[index],
        vegetableId: veg.id,
        materialName: veg.name,
        unit: veg.unit,
      };
      return next;
    });
  };

  const handleRowChange = (index: number, patch: Partial<PrepRow>) => {
    setRows((prev) => {
      const next = [...prev];
      next[index] = { ...next[index], ...patch };
      return next;
    });
  };

  const handleAddExtraRow = () => {
    setRows((prev) => [
      ...prev,
      {
        no: prev.length + 1,
        vegetableId: null,
        materialName: '',
        qty: '',
        unit: '',
      },
    ]);
  };

  const handleResetForm = () => {
    setSelectedHistoryId(null);
    setDivisi('Hot Kitchen');
    setTanggal(today);
    setNamaMenu('');
    setNama('');
    setRows(createEmptyPrepRows(20));
    setManualFinalGrams('');
    setTotalPack('1');
    setNote('');
    setFeedbackMsg(null);
  };

  const handleLoadHistory = (rec: PrepRecord) => {
    setSelectedHistoryId(rec.id);
    setDivisi(rec.divisi);
    setTanggal(rec.tanggal);
    setNamaMenu(rec.namaMenu);
    setNama(rec.nama);
    const padded = [...rec.rows];
    while (padded.length < 20) {
      padded.push({
        no: padded.length + 1,
        vegetableId: null,
        materialName: '',
        qty: '',
        unit: '',
      });
    }
    setRows(padded);
    setManualFinalGrams(String(rec.totalFinalGrams));
    setTotalPack(String(rec.totalPack));
    setNote(rec.note);
    setFeedbackMsg(null);
  };

  const handleSubmitPrep = (e: React.FormEvent) => {
    e.preventDefault();
    const filledCount = rows.filter((r) => r.materialName && Number(r.qty) > 0).length;
    if (filledCount === 0) {
      setFeedbackMsg('Isi minimal 1 bahan dan Qty sebelum menyimpan prep.');
      return;
    }

    onSavePrep({
      divisi: divisi.trim() || 'Kitchen',
      tanggal,
      namaMenu: namaMenu.trim() || 'Prep Harian',
      nama: nama.trim() || 'Chef',
      rows,
      totalFinalGrams: effectiveFinalGrams,
      totalPack: effectivePacks,
      gramsPerPack,
      note: note.trim(),
      stockDeducted: true,
    });

    setFeedbackMsg(
      `Prep "${namaMenu || 'Prep Harian'}" berhasil disimpan & otomatis memotong ${filledCount} bahan (Sayuran, Fresh/Frozen, Bumbu, atau Liquid) dari stok utama.`
    );
    setRows(createEmptyPrepRows(20));
    setNamaMenu('');
    setManualFinalGrams('');
    setNote('');
    setSelectedHistoryId(null);
  };

  return (
    <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-start">
      <div className="xl:col-span-8 bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50/70 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-sm font-bold text-slate-900">
              Form Prep Produksi Dapur
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Terhubung ke seluruh kategori (Sayuran, Fresh/Frozen, Bumbu, Liquid) dan otomatis memotong stok utama saat disimpan.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => handlePrint2UpDirect(activeDraftRecord)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-slate-900 rounded-lg hover:bg-slate-800 whitespace-nowrap shrink-0"
              title="Cetak langsung 2 tabel berdampingan di kertas A4 Landscape"
            >
              <Printer className="w-3.5 h-3.5" />
              Print A4 (2 Tabel)
            </button>
            <button
              type="button"
              onClick={() => openPrintPreview2Up(activeDraftRecord)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-teal-900 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100 whitespace-nowrap shrink-0"
              title="Pratinjau & unduh layout A4 Landscape 2 Tabel (PDF/PNG/JPG)"
            >
              <Eye className="w-3.5 h-3.5 text-teal-700" />
              Pratinjau 2 Tabel
            </button>
            <button
              type="button"
              onClick={handleResetForm}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Form Baru
            </button>
            <button
              type="button"
              onClick={() => exportPrepFormImage(activeDraftRecord, 'png')}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <ImageIcon className="w-3.5 h-3.5" />
              PNG
            </button>
            <button
              type="button"
              onClick={() => exportPrepFormImage(activeDraftRecord, 'jpg')}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <ImageIcon className="w-3.5 h-3.5" />
              JPG
            </button>
            <button
              type="button"
              onClick={() => handleExportPrepWord(activeDraftRecord)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-sky-900 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 whitespace-nowrap shrink-0"
            >
              <FileText className="w-3.5 h-3.5 text-sky-700" />
              Word
            </button>
            <button
              type="button"
              onClick={() => exportPrepPDF(activeDraftRecord)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              PDF
            </button>
          </div>
        </div>

        <form onSubmit={handleSubmitPrep} className="p-5 sm:p-6 space-y-5">
          {feedbackMsg && (
            <div className="flex items-center gap-2.5 px-4 py-3 text-xs font-medium bg-emerald-50 text-emerald-900 border border-emerald-200 rounded-lg">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>{feedbackMsg}</span>
            </div>
          )}

          <div className="bg-slate-200/80 border border-slate-400 py-2.5 px-4 text-center">
            <span className="text-sm font-bold tracking-wide text-slate-900 uppercase">
              Form Prep Produksi & Pemakaian Bahan
            </span>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-x-8 gap-y-3 px-2">
            <label className="grid grid-cols-[110px_1fr] items-center gap-2 text-sm">
              <span className="font-bold text-slate-800">Divisi :</span>
              <input
                type="text"
                value={divisi}
                onChange={(e) => setDivisi(e.target.value)}
                placeholder="Hot Kitchen / Cold Kitchen"
                className="px-3 py-1.5 text-sm border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-700"
              />
            </label>

            <label className="grid grid-cols-[110px_1fr] items-center gap-2 text-sm">
              <span className="font-bold text-slate-800">Tanggal :</span>
              <input
                type="date"
                value={tanggal}
                onChange={(e) => setTanggal(e.target.value)}
                className="px-3 py-1.5 text-sm font-mono tabular-nums border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-700"
              />
            </label>

            <label className="grid grid-cols-[110px_1fr] items-center gap-2 text-sm">
              <span className="font-bold text-slate-800">Nama Menu :</span>
              <input
                type="text"
                required
                value={namaMenu}
                onChange={(e) => setNamaMenu(e.target.value)}
                placeholder="Contoh: Bumbu Dasar Kuning / Ayam Ungkep"
                className="px-3 py-1.5 text-sm border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-700"
              />
            </label>

            <label className="grid grid-cols-[110px_1fr] items-center gap-2 text-sm">
              <span className="font-bold text-slate-800">Nama :</span>
              <input
                type="text"
                required
                value={nama}
                onChange={(e) => setNama(e.target.value)}
                placeholder="Nama PIC / Chef"
                className="px-3 py-1.5 text-sm border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-700"
              />
            </label>
          </div>

          <div className="border border-slate-400 overflow-x-auto">
            <table className="w-full border-collapse text-sm min-w-[620px]">
              <thead>
                <tr className="bg-slate-300/80 border-b border-slate-400 text-slate-900 font-bold text-xs">
                  <th className="py-2.5 px-3 text-center w-16 border-r border-slate-400">No.</th>
                  <th className="py-2.5 px-4 text-left border-r border-slate-400">Nama Bahan</th>
                  <th className="py-2.5 px-3 text-center w-36 border-r border-slate-400">Qty</th>
                  <th className="py-2.5 px-3 text-center w-36">Unit</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-300">
                {rows.map((row, idx) => {
                  const matchedVeg = vegetables.find((v) => v.id === row.vegetableId);
                  const available = matchedVeg ? getFinalStock(matchedVeg) : null;

                  return (
                    <tr key={row.no} className={idx % 2 === 0 ? 'bg-white' : 'bg-slate-50/70'}>
                      <td className="py-1.5 px-3 text-center font-mono text-xs text-slate-700 border-r border-slate-300 tabular-nums">
                        {row.no}
                      </td>
                      <td className="py-1 px-2 border-r border-slate-300">
                        <div className="flex items-center gap-2">
                          <select
                            value={row.vegetableId ?? ''}
                            onChange={(e) => handleSelectMaterial(idx, e.target.value)}
                            aria-label={`Bahan baris ${row.no}`}
                            className="w-full bg-transparent text-xs font-medium text-slate-900 py-1 px-1.5 rounded focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                          >
                            <option value="">— Pilih bahan dari stok —</option>
                            {groupedItems.map((group) => (
                              <optgroup key={group.category} label={group.label}>
                                {group.items.map((v) => (
                                  <option key={v.id} value={v.id}>
                                    {v.name} (Sisa: {formatNumber(getFinalStock(v))} {v.unit})
                                  </option>
                                ))}
                              </optgroup>
                            ))}
                          </select>
                          {matchedVeg && available !== null && (
                            <span className="text-[11px] font-mono tabular-nums text-slate-500 whitespace-nowrap shrink-0">
                              Stok: {formatNumber(available)}
                            </span>
                          )}
                        </div>
                      </td>
                      <td className="py-1 px-2 border-r border-slate-300">
                        <input
                          type="number"
                          min="0"
                          step="any"
                          value={row.qty}
                          onChange={(e) =>
                            handleRowChange(idx, {
                              qty: e.target.value === '' ? '' : Math.max(0, Number(e.target.value)),
                            })
                          }
                          placeholder="0"
                          aria-label={`Qty baris ${row.no}`}
                          className="w-full text-center font-mono text-xs tabular-nums bg-transparent py-1 px-2 rounded focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                        />
                      </td>
                      <td className="py-1 px-2">
                        <select
                          value={row.unit}
                          onChange={(e) =>
                            handleRowChange(idx, { unit: e.target.value as UnitType | '' })
                          }
                          aria-label={`Unit baris ${row.no}`}
                          className="w-full text-center text-xs bg-transparent py-1 px-1 rounded focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                        >
                          <option value="">-</option>
                          {UNIT_OPTIONS.map((u) => (
                            <option key={u} value={u}>
                              {u}
                            </option>
                          ))}
                        </select>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot className="bg-slate-200/80 border-t border-slate-400 text-xs font-bold text-slate-900">
                <tr className="border-b border-slate-400">
                  <td className="py-2 px-3 border-r border-slate-400" />
                  <td className="py-2 px-4 text-center border-r border-slate-400">
                    Total hasil akhir (gramasi total)
                  </td>
                  <td colSpan={2} className="py-1.5 px-3">
                    <div className="flex items-center justify-center gap-2">
                      <input
                        type="number"
                        min="0"
                        step="any"
                        value={manualFinalGrams !== '' ? manualFinalGrams : Math.round(computedTotalGrams)}
                        onChange={(e) => setManualFinalGrams(e.target.value)}
                        aria-label="Total hasil akhir gramasi total"
                        className="w-32 text-center font-mono tabular-nums bg-white border border-slate-300 rounded px-2 py-1 text-slate-900"
                      />
                      <span className="font-mono text-slate-700">gram</span>
                    </div>
                  </td>
                </tr>
                <tr className="border-b border-slate-400">
                  <td className="py-2 px-3 border-r border-slate-400" />
                  <td className="py-2 px-4 text-center border-r border-slate-400">Total pack</td>
                  <td colSpan={2} className="py-1.5 px-3">
                    <div className="flex items-center justify-center gap-2">
                      <input
                        type="number"
                        min="1"
                        step="1"
                        value={totalPack}
                        onChange={(e) => setTotalPack(e.target.value)}
                        aria-label="Total pack"
                        className="w-32 text-center font-mono tabular-nums bg-white border border-slate-300 rounded px-2 py-1 text-slate-900"
                      />
                      <span className="font-mono text-slate-700">pack</span>
                    </div>
                  </td>
                </tr>
                <tr>
                  <td className="py-2 px-3 border-r border-slate-400" />
                  <td className="py-2 px-4 text-center border-r border-slate-400">
                    Gramasi per pack
                  </td>
                  <td colSpan={2} className="py-2 px-3 text-center font-mono tabular-nums">
                    {formatNumber(gramsPerPack)} gram / pack
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3">
            <button
              type="button"
              onClick={handleAddExtraRow}
              className="inline-flex items-center gap-1.5 text-xs font-medium text-teal-800 hover:text-teal-950"
            >
              <Plus className="w-3.5 h-3.5" />
              Tambah Baris Bahan
            </button>
            <span className="text-xs text-slate-500 font-mono tabular-nums">
              Kalkulasi otomatis bahan masuk: {formatNumber(Math.round(computedTotalGrams))} gram
            </span>
          </div>

          <div className="pt-1">
            <label className="block text-xs font-bold text-slate-800 mb-1.5">Note :</label>
            <textarea
              rows={2}
              value={note}
              onChange={(e) => setNote(e.target.value)}
              placeholder="Catatan produksi, penyimpanan chiller, atau penyusutan bahan..."
              className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-600/20 focus:border-teal-700"
            />
          </div>

          <div className="flex justify-end pt-2">
            <button
              type="submit"
              className="px-5 py-2.5 text-sm font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors"
            >
              Simpan Prep & Potong Stok Utama
            </button>
          </div>
        </form>
      </div>

      {/* Right: Riwayat Prep Tersimpan */}
      <div className="xl:col-span-4 bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50/70">
          <h3 className="text-sm font-bold text-slate-900">Riwayat Prep Dapur</h3>
          <p className="text-xs text-slate-500 mt-0.5">
            Klik riwayat untuk melihat, mencetak PDF, atau mengunduh gambar PNG/JPG.
          </p>
        </div>
        <div className="divide-y divide-slate-200 max-h-[780px] overflow-y-auto">
          {prepRecords.length === 0 ? (
            <div className="p-8 text-center text-slate-500">
              <ClipboardList className="w-8 h-8 mx-auto text-slate-300 mb-2" />
              <p className="text-sm font-medium text-slate-700">Belum ada riwayat prep</p>
              <p className="text-xs mt-1">
                Simpan Form Prep pertama Anda untuk memotong stok otomatis.
              </p>
            </div>
          ) : (
            prepRecords.map((rec) => {
              const usedCount = rec.rows.filter((r) => r.materialName && Number(r.qty) > 0).length;
              const isSelected = selectedHistoryId === rec.id;
              return (
                <div
                  key={rec.id}
                  className={`p-4 transition-colors ${
                    isSelected ? 'bg-teal-50/60' : 'hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-start justify-between gap-2">
                    <button
                      type="button"
                      onClick={() => handleLoadHistory(rec)}
                      className="text-left flex-1 min-w-0"
                    >
                      <div className="text-sm font-bold text-slate-900 truncate">
                        {rec.namaMenu}
                      </div>
                      <div className="text-xs text-slate-500 mt-0.5 flex flex-wrap items-center gap-1.5">
                        <span>{rec.divisi}</span>
                        <span aria-hidden="true">·</span>
                        <span className="font-mono tabular-nums">{rec.tanggal}</span>
                        <span aria-hidden="true">·</span>
                        <span>{rec.nama}</span>
                      </div>
                    </button>
                    <button
                      type="button"
                      onClick={() => onDeletePrep(rec.id)}
                      title="Hapus riwayat prep"
                      className="p-1.5 text-slate-400 hover:text-red-600 rounded-md hover:bg-red-50"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>

                  <div className="mt-2.5 flex items-center justify-between text-xs font-mono tabular-nums text-slate-700 bg-slate-100/80 rounded-lg px-3 py-2">
                    <span>{usedCount} bahan</span>
                    <span>{formatNumber(rec.totalFinalGrams)} g</span>
                    <span>
                      {rec.totalPack} pack ({formatNumber(rec.gramsPerPack)} g/pack)
                    </span>
                  </div>

                  <div className="mt-2.5 flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() => handleLoadHistory(rec)}
                      className="text-xs font-semibold text-teal-800 hover:underline"
                    >
                      Muat ke Form
                    </button>
                    <span className="text-slate-300">|</span>
                    <button
                      type="button"
                      onClick={() => openPrintPreview2Up(rec)}
                      className="inline-flex items-center gap-1 text-xs font-semibold text-slate-900 hover:underline"
                    >
                      <Printer className="w-3 h-3" />
                      Print 2-Up A4
                    </button>
                    <span className="text-slate-300">|</span>
                    <button
                      type="button"
                      onClick={() => exportPrepFormImage(rec, 'png')}
                      className="text-xs font-medium text-slate-600 hover:text-slate-900"
                    >
                      PNG
                    </button>
                    <button
                      type="button"
                      onClick={() => exportPrepFormImage(rec, 'jpg')}
                      className="text-xs font-medium text-slate-600 hover:text-slate-900"
                    >
                      JPG
                    </button>
                    <button
                      type="button"
                      onClick={() => handleExportPrepWord(rec)}
                      className="text-xs font-medium text-sky-700 hover:text-sky-900"
                    >
                      Word
                    </button>
                    <button
                      type="button"
                      onClick={() => exportPrepPDF(rec)}
                      className="text-xs font-medium text-slate-600 hover:text-slate-900"
                    >
                      PDF
                    </button>
                  </div>
                </div>
              );
            })
          )}
        </div>
      </div>

      {/* Modal Pratinjau & Cetak A4 Landscape (2 Tabel Berdampingan) */}
      {printModalLeft && resolvedRightPrep && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-3 sm:p-5 overflow-y-auto">
          <div className="bg-white border border-slate-200 rounded-xl w-full max-w-6xl max-h-[94vh] flex flex-col shadow-xl overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 className="text-sm font-bold text-slate-900">
                  Pratinjau Cetak A4 Landscape (2 Tabel Berdampingan)
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  {isWebView
                    ? 'Mode APK Android: pilih PDF atau Gambar PNG/JPG A4 (2 Tabel) agar bisa langsung dicetak via aplikasi printer atau dibagikan di HP.'
                    : 'Format 2 kolom berdampingan di 1 lembar kertas A4 Landscape siap cetak & potong.'}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setPrintModalLeft(null)}
                className="p-1.5 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-200/70"
                aria-label="Tutup pratinjau cetak"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Control strip */}
            <div className="px-5 py-3 border-b border-slate-200 bg-white flex flex-wrap items-center justify-between gap-3">
              <label className="flex items-center gap-2 text-xs text-slate-700">
                <span className="font-semibold">Isi Tabel Kanan:</span>
                <select
                  value={rightPairId}
                  onChange={(e) => setRightPairId(e.target.value)}
                  className="px-2.5 py-1.5 border border-slate-300 rounded-lg bg-white text-xs font-medium text-slate-900"
                >
                  <option value="__same__">Duplikat Form Ini (2x Identik)</option>
                  {prepRecords.map((p) => (
                    <option key={p.id} value={p.id}>
                      {p.namaMenu} ({p.tanggal})
                    </option>
                  ))}
                </select>
              </label>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => handlePrint2UpDirect(printModalLeft, resolvedRightPrep)}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-slate-900 rounded-lg hover:bg-slate-800 whitespace-nowrap shrink-0"
                >
                  <Printer className="w-3.5 h-3.5" />
                  {isWebView ? 'Cetak / PDF A4 (APK)' : 'Print Langsung (A4)'}
                </button>
                <button
                  type="button"
                  onClick={() => exportPrepPrint2UpPDF(printModalLeft, resolvedRightPrep)}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-teal-900 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100 whitespace-nowrap shrink-0"
                >
                  <FileText className="w-3.5 h-3.5 text-teal-700" />
                  PDF A4 (2 Tabel)
                </button>
                <button
                  type="button"
                  onClick={() => exportPrepPrint2UpImage(printModalLeft, 'png', resolvedRightPrep)}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200 whitespace-nowrap shrink-0"
                >
                  <ImageIcon className="w-3.5 h-3.5" />
                  PNG A4 (2 Tabel)
                </button>
                <button
                  type="button"
                  onClick={() => exportPrepPrint2UpImage(printModalLeft, 'jpg', resolvedRightPrep)}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-800 bg-slate-100 rounded-lg hover:bg-slate-200 whitespace-nowrap shrink-0"
                >
                  JPG A4 (2 Tabel)
                </button>
              </div>
            </div>

            {/* Simulated A4 Landscape Sheet Canvas */}
            <div className="flex-1 overflow-auto bg-slate-200/80 p-4 sm:p-6">
              <div className="bg-white shadow-md border border-slate-300 mx-auto p-4 sm:p-6 min-w-[780px] max-w-[1120px] grid grid-cols-2 gap-6 sm:gap-8">
                <PrepHalfForm prep={printModalLeft} compact />
                <PrepHalfForm prep={resolvedRightPrep} compact />
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
