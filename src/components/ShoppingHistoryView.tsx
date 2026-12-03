import React, { useMemo, useState } from 'react';
import { Calendar, Plus, Receipt, Search, Trash2 } from 'lucide-react';
import type { AppStoreState, ShoppingRecord, UnitType, VegetableItem } from '../types/inventory.ts';
import {
  CATEGORY_META,
  INVENTORY_CATEGORIES,
  UNIT_OPTIONS,
  formatNumber,
  formatRupiah,
} from '../types/inventory.ts';
import { exportFullReportPDF } from '../utils/pdfExport.ts';

interface ShoppingHistoryViewProps {
  vegetables: VegetableItem[];
  shoppingHistory: ShoppingRecord[];
  fullState: AppStoreState;
  onAddShopping: (record: Omit<ShoppingRecord, 'id' | 'createdAt'>) => void;
  onDeleteShopping: (id: string) => void;
}

export const ShoppingHistoryView: React.FC<ShoppingHistoryViewProps> = ({
  vegetables,
  shoppingHistory,
  fullState,
  onAddShopping,
  onDeleteShopping,
}) => {
  const today = new Date().toISOString().slice(0, 10);
  const currentMonth = today.slice(0, 7);

  const [selectedMonth, setSelectedMonth] = useState<string>(currentMonth);
  const [searchQuery, setSearchQuery] = useState('');

  const [date, setDate] = useState(today);
  const [supplier, setSupplier] = useState('');
  const [selectedVegId, setSelectedVegId] = useState<string>(vegetables[0]?.id ?? '');
  const [customItemName, setCustomItemName] = useState('');
  const [qty, setQty] = useState('1');
  const [unit, setUnit] = useState<UnitType>(vegetables[0]?.unit ?? 'Kg');
  const [unitPrice, setUnitPrice] = useState('0');
  const [addedToStock, setAddedToStock] = useState(true);
  const [notes, setNotes] = useState('');

  const groupedItems = useMemo(() => {
    return INVENTORY_CATEGORIES.map((cat) => ({
      category: cat,
      label: CATEGORY_META[cat].label,
      items: vegetables.filter((v) => v.category === cat),
    })).filter((g) => g.items.length > 0);
  }, [vegetables]);

  const availableMonths = useMemo(() => {
    const set = new Set<string>([currentMonth]);
    shoppingHistory.forEach((r) => {
      if (r.date && r.date.length >= 7) {
        set.add(r.date.slice(0, 7));
      }
    });
    return Array.from(set).sort((a, b) => b.localeCompare(a));
  }, [shoppingHistory, currentMonth]);

  const filteredRecords = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return shoppingHistory
      .filter((r) => {
        const matchesMonth = selectedMonth === 'all' || r.date.startsWith(selectedMonth);
        const matchesSearch =
          !q ||
          r.itemName.toLowerCase().includes(q) ||
          r.supplier.toLowerCase().includes(q) ||
          r.notes.toLowerCase().includes(q);
        return matchesMonth && matchesSearch;
      })
      .sort((a, b) => b.date.localeCompare(a.date));
  }, [shoppingHistory, selectedMonth, searchQuery]);

  const summary = useMemo(() => {
    const totalSpent = filteredRecords.reduce((s, r) => s + r.totalPrice, 0);
    const txCount = filteredRecords.length;
    const avgSpent = txCount > 0 ? Math.round(totalSpent / txCount) : 0;

    const byItem = new Map<string, number>();
    filteredRecords.forEach((r) => {
      byItem.set(r.itemName, (byItem.get(r.itemName) || 0) + r.totalPrice);
    });
    const topItems = Array.from(byItem.entries())
      .map(([name, total]) => ({ name, total }))
      .sort((a, b) => b.total - a.total)
      .slice(0, 6);

    return { totalSpent, txCount, avgSpent, topItems };
  }, [filteredRecords]);

  const handleSelectVeg = (vegId: string) => {
    setSelectedVegId(vegId);
    const veg = vegetables.find((v) => v.id === vegId);
    if (veg) {
      setUnit(veg.unit);
    }
  };

  const calculatedTotal = Math.round((Number(qty) || 0) * (Number(unitPrice) || 0));

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const isCustom = selectedVegId === '__custom__';
    const veg = isCustom ? null : vegetables.find((v) => v.id === selectedVegId) ?? null;
    const itemName = isCustom ? customItemName.trim() : veg?.name ?? '';
    const qtyNum = Number(qty) || 0;
    const priceNum = Number(unitPrice) || 0;

    if (!itemName || qtyNum <= 0) return;

    onAddShopping({
      date,
      supplier: supplier.trim() || 'Pasar / Supplier',
      vegetableId: veg ? veg.id : null,
      itemName,
      qty: qtyNum,
      unit,
      unitPrice: priceNum,
      totalPrice: Math.round(qtyNum * priceNum),
      addedToStock: Boolean(veg && addedToStock),
      notes: notes.trim(),
    });

    setQty('1');
    setNotes('');
    setCustomItemName('');
  };

  const formatMonthLabel = (ym: string): string => {
    if (ym === 'all') return 'Semua Bulan';
    const [y, m] = ym.split('-').map(Number);
    const d = new Date(y, (m || 1) - 1, 1);
    return d.toLocaleDateString('id-ID', { month: 'long', year: 'numeric' });
  };

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        <div className="bg-white border border-slate-200 rounded-xl p-5">
          <div className="text-xs font-semibold text-slate-500">
            Total Pengeluaran ({formatMonthLabel(selectedMonth)})
          </div>
          <div className="mt-2 text-2xl font-bold font-mono tabular-nums text-slate-900">
            {formatRupiah(summary.totalSpent)}
          </div>
          <div className="mt-1 text-xs text-slate-500">
            Akumulasi sistematis berdasarkan catatan belanja
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-5">
          <div className="text-xs font-semibold text-slate-500">Jumlah Transaksi</div>
          <div className="mt-2 text-2xl font-bold font-mono tabular-nums text-slate-900">
            {summary.txCount}
          </div>
          <div className="mt-1 text-xs text-slate-500">Catatan pembelian bahan dapur</div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-5">
          <div className="text-xs font-semibold text-slate-500">Rata-Rata per Pembelian</div>
          <div className="mt-2 text-2xl font-bold font-mono tabular-nums text-slate-900">
            {formatRupiah(summary.avgSpent)}
          </div>
          <div className="mt-1 text-xs text-slate-500">Nilai rata-rata tiap item belanja</div>
        </div>
      </div>

      <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-start">
        <div className="xl:col-span-4 bg-white border border-slate-200 rounded-xl p-5 space-y-4">
          <div>
            <h3 className="text-sm font-bold text-slate-900">Catat Belanja Baru</h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Terhubung ke Sayuran, Fresh/Frozen, Bumbu, dan Liquid. Otomatis menambah stok utama.
            </p>
          </div>

          <form onSubmit={handleSubmit} className="space-y-3.5">
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Tanggal</label>
                <input
                  type="date"
                  required
                  value={date}
                  onChange={(e) => setDate(e.target.value)}
                  className="w-full px-3 py-2 text-xs font-mono tabular-nums border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Supplier / Toko
                </label>
                <input
                  type="text"
                  value={supplier}
                  onChange={(e) => setSupplier(e.target.value)}
                  placeholder="Pasar Induk / CV..."
                  className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Pilih Bahan Gudang
              </label>
              <select
                value={selectedVegId}
                onChange={(e) => handleSelectVeg(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
              >
                {groupedItems.map((group) => (
                  <optgroup key={group.category} label={group.label}>
                    {group.items.map((v) => (
                      <option key={v.id} value={v.id}>
                        {v.name} ({v.unit})
                      </option>
                    ))}
                  </optgroup>
                ))}
                <option value="__custom__">+ Item Lainnya (Non-Daftar)</option>
              </select>
            </div>

            {selectedVegId === '__custom__' && (
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Nama Item Belanja
                </label>
                <input
                  type="text"
                  required
                  value={customItemName}
                  onChange={(e) => setCustomItemName(e.target.value)}
                  placeholder="Nama bahan atau kebutuhan dapur"
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                />
              </div>
            )}

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Qty</label>
                <input
                  type="number"
                  min="0.01"
                  step="any"
                  required
                  value={qty}
                  onChange={(e) => setQty(e.target.value)}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Satuan</label>
                <select
                  value={unit}
                  onChange={(e) => setUnit(e.target.value as UnitType)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  {UNIT_OPTIONS.map((u) => (
                    <option key={u} value={u}>
                      {u}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Harga Satuan (Rp)
              </label>
              <input
                type="number"
                min="0"
                step="100"
                required
                value={unitPrice}
                onChange={(e) => setUnitPrice(e.target.value)}
                className="w-full px-3 py-2 text-sm font-mono tabular-nums border border-slate-300 rounded-lg"
              />
              <div className="mt-1.5 flex items-center justify-between text-xs text-slate-600">
                <span>Total Pembelian:</span>
                <span className="font-mono font-bold text-slate-900 tabular-nums">
                  {formatRupiah(calculatedTotal)}
                </span>
              </div>
            </div>

            {selectedVegId !== '__custom__' && (
              <label className="flex items-start gap-2.5 p-3 bg-teal-50/70 border border-teal-200 rounded-lg cursor-pointer">
                <input
                  type="checkbox"
                  checked={addedToStock}
                  onChange={(e) => setAddedToStock(e.target.checked)}
                  className="mt-0.5 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                />
                <span className="text-xs text-teal-950 leading-relaxed">
                  Otomatis tambahkan jumlah ini ke <span className="font-semibold">Barang Masuk</span> & Stok Utama
                </span>
              </label>
            )}

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Catatan</label>
              <input
                type="text"
                value={notes}
                onChange={(e) => setNotes(e.target.value)}
                placeholder="Keterangan kualitas / nomor nota"
                className="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg"
              />
            </div>

            <button
              type="submit"
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 text-sm font-semibold text-white bg-teal-700 rounded-lg hover:bg-teal-800 transition-colors"
            >
              <Plus className="w-4 h-4" />
              Simpan Catatan Belanja
            </button>
          </form>

          {summary.topItems.length > 0 && (
            <div className="pt-4 border-t border-slate-200 space-y-2.5">
              <div className="text-xs font-bold text-slate-800">
                Pengeluaran Terbesar ({formatMonthLabel(selectedMonth)})
              </div>
              {summary.topItems.map((it) => {
                const pct = summary.totalSpent > 0 ? Math.round((it.total / summary.totalSpent) * 100) : 0;
                return (
                  <div key={it.name} className="space-y-1">
                    <div className="flex items-center justify-between text-xs">
                      <span className="font-medium text-slate-700 truncate">{it.name}</span>
                      <span className="font-mono tabular-nums text-slate-900 font-semibold">
                        {formatRupiah(it.total)}
                      </span>
                    </div>
                    <div className="h-1.5 bg-slate-100 rounded-full overflow-hidden">
                      <div
                        className="h-full bg-teal-700 rounded-full"
                        style={{ width: `${Math.max(4, pct)}%` }}
                      />
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>

        <div className="xl:col-span-8 bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50/70 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-3">
              <div className="flex items-center gap-2">
                <Calendar className="w-4 h-4 text-slate-500" />
                <select
                  value={selectedMonth}
                  onChange={(e) => setSelectedMonth(e.target.value)}
                  className="px-3 py-1.5 text-xs font-semibold bg-white border border-slate-200 rounded-lg text-slate-800"
                >
                  <option value="all">Semua Bulan</option>
                  {availableMonths.map((m) => (
                    <option key={m} value={m}>
                      {formatMonthLabel(m)}
                    </option>
                  ))}
                </select>
              </div>

              <div className="relative w-56">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Cari bahan atau supplier..."
                  className="w-full pl-8 pr-3 py-1.5 text-xs bg-white border border-slate-200 rounded-lg"
                />
              </div>
            </div>

            <button
              type="button"
              onClick={() => exportFullReportPDF(fullState, selectedMonth)}
              className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              Ekspor PDF Bulanan
            </button>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse min-w-[720px]">
              <thead>
                <tr className="bg-slate-900 text-white text-xs font-semibold">
                  <th className="py-3 px-4">Tanggal</th>
                  <th className="py-3 px-4">Nama Bahan</th>
                  <th className="py-3 px-4">Supplier / Toko</th>
                  <th className="py-3 px-3 text-right">Qty</th>
                  <th className="py-3 px-3 text-right">Harga Satuan</th>
                  <th className="py-3 px-4 text-right">Total Harga</th>
                  <th className="py-3 px-3 text-center">Stok</th>
                  <th className="py-3 px-3 text-center w-14">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 text-sm">
                {filteredRecords.length === 0 ? (
                  <tr>
                    <td colSpan={8} className="py-12 text-center text-slate-500">
                      <Receipt className="w-8 h-8 mx-auto text-slate-300 mb-2" />
                      <p className="font-medium text-slate-700">Belum ada riwayat belanja pada periode ini</p>
                      <p className="text-xs mt-1">Gunakan formulir di samping untuk mencatat pembelian baru.</p>
                    </td>
                  </tr>
                ) : (
                  filteredRecords.map((rec, idx) => (
                    <tr
                      key={rec.id}
                      className={idx % 2 === 0 ? 'bg-white hover:bg-slate-50' : 'bg-slate-50/50 hover:bg-slate-100/60'}
                    >
                      <td className="py-2.5 px-4 font-mono text-xs tabular-nums text-slate-600">
                        {rec.date}
                      </td>
                      <td className="py-2.5 px-4">
                        <div className="font-semibold text-slate-900 text-xs">{rec.itemName}</div>
                        {rec.notes && (
                          <div className="text-[11px] text-slate-500 truncate max-w-[200px]">
                            {rec.notes}
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-4 text-xs text-slate-700">{rec.supplier}</td>
                      <td className="py-2.5 px-3 text-right font-mono text-xs tabular-nums text-slate-800">
                        {formatNumber(rec.qty)} {rec.unit}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono text-xs tabular-nums text-slate-600">
                        {formatRupiah(rec.unitPrice)}
                      </td>
                      <td className="py-2.5 px-4 text-right font-mono text-xs font-bold tabular-nums text-slate-900">
                        {formatRupiah(rec.totalPrice)}
                      </td>
                      <td className="py-2.5 px-3 text-center text-xs">
                        {rec.addedToStock ? (
                          <span className="text-emerald-700 font-medium">Masuk Stok</span>
                        ) : (
                          <span className="text-slate-400">Non-Stok</span>
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center">
                        <button
                          type="button"
                          onClick={() => onDeleteShopping(rec.id)}
                          title="Hapus catatan belanja"
                          className="p-1.5 text-slate-400 hover:text-red-600 rounded-md hover:bg-red-50"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
              {filteredRecords.length > 0 && (
                <tfoot>
                  <tr className="bg-sky-50 border-t-2 border-slate-300 font-bold text-slate-900 text-xs">
                    <td colSpan={5} className="py-3 px-4 text-right">
                      TOTAL PENGELUARAN ({formatMonthLabel(selectedMonth)})
                    </td>
                    <td className="py-3 px-4 text-right font-mono tabular-nums text-sm">
                      {formatRupiah(summary.totalSpent)}
                    </td>
                    <td colSpan={2} />
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>
      </div>
    </div>
  );
};
