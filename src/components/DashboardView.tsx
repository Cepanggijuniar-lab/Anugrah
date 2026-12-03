import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowDownToLine,
  Image as ImageIcon,
  Search,
} from 'lucide-react';
import type {
  AppStoreState,
  InventoryCategory,
  UnitType,
  VegetableItem,
} from '../types/inventory.ts';
import {
  CATEGORY_META,
  DEFAULT_GRAM_PER_UNIT,
  INVENTORY_CATEGORIES,
  UNIT_OPTIONS,
  formatNumber,
  formatRupiah,
  getFinalStock,
  getStockStatus,
  getTotalGrams,
} from '../types/inventory.ts';
import { exportDashboardImage } from '../utils/imageExport.ts';

interface DashboardViewProps {
  state: AppStoreState;
  onUpdateVegetable: (id: string, patch: Partial<VegetableItem>) => void;
  onRecordIncoming: (id: string, addedQty: number, note?: string) => void;
  onNavigateTab: (tab: InventoryCategory | 'prep' | 'belanja') => void;
}

export const DashboardView: React.FC<DashboardViewProps> = ({
  state,
  onUpdateVegetable,
  onRecordIncoming,
  onNavigateTab,
}) => {
  const [selectedCategory, setSelectedCategory] = useState<'all' | InventoryCategory>('all');
  const [quickSearch, setQuickSearch] = useState('');
  const [hoveredDayIndex, setHoveredDayIndex] = useState<number | null>(null);
  const [hoveredVegIndex, setHoveredVegIndex] = useState<number | null>(null);

  const today = new Date().toISOString().slice(0, 10);
  const currentMonth = today.slice(0, 7);

  const scopedItems = useMemo(() => {
    if (selectedCategory === 'all') return state.vegetables;
    return state.vegetables.filter((v) => v.category === selectedCategory);
  }, [state.vegetables, selectedCategory]);

  const kpis = useMemo(() => {
    const totalTypes = scopedItems.length;
    const totalFinalGrams = scopedItems.reduce((s, v) => s + getTotalGrams(v), 0);
    const totalOutGrams = scopedItems.reduce(
      (s, v) => s + Math.round(v.outgoing * v.gramPerUnit),
      0
    );
    const totalInGrams = scopedItems.reduce(
      (s, v) => s + Math.round(v.incoming * v.gramPerUnit),
      0
    );
    const lowStockItems = scopedItems.filter((v) => {
      const st = getStockStatus(v);
      return st === 'hampir_habis' || st === 'habis';
    });
    const monthlySpend = state.shoppingHistory
      .filter((r) => r.date.startsWith(currentMonth))
      .reduce((s, r) => s + r.totalPrice, 0);

    return {
      totalTypes,
      totalFinalGrams,
      totalOutGrams,
      totalInGrams,
      lowStockItems,
      monthlySpend,
    };
  }, [scopedItems, state.shoppingHistory, currentMonth]);

  const trendSeries = useMemo(() => {
    const days: { date: string; label: string; incomingG: number; outgoingG: number }[] = [];
    for (let offset = -6; offset <= 0; offset++) {
      const d = new Date();
      d.setDate(d.getDate() + offset);
      const iso = d.toISOString().slice(0, 10);
      const label = d.toLocaleDateString('id-ID', { day: '2-digit', month: 'short' });
      days.push({ date: iso, label, incomingG: 0, outgoingG: 0 });
    }

    const scopedIds = new Set(scopedItems.map((i) => i.id));
    const scopedLogs = state.usageLogs.filter(
      (l) => selectedCategory === 'all' || l.category === selectedCategory || scopedIds.has(l.vegetableId)
    );

    scopedLogs.forEach((log) => {
      const slot = days.find((d) => d.date === log.date);
      if (!slot) return;
      if (log.type === 'incoming' || log.type === 'shopping') {
        slot.incomingG += Math.abs(log.grams);
      } else if (log.type === 'outgoing' || log.type === 'prep') {
        slot.outgoingG += Math.abs(log.grams);
      }
    });

    const loggedIn = scopedLogs
      .filter((l) => l.type === 'incoming' || l.type === 'shopping')
      .reduce((s, l) => s + Math.abs(l.grams), 0);
    const loggedOut = scopedLogs
      .filter((l) => l.type === 'outgoing' || l.type === 'prep')
      .reduce((s, l) => s + Math.abs(l.grams), 0);

    const todaySlot = days[days.length - 1];
    if (kpis.totalInGrams > loggedIn) {
      todaySlot.incomingG += kpis.totalInGrams - loggedIn;
    }
    if (kpis.totalOutGrams > loggedOut) {
      todaySlot.outgoingG += kpis.totalOutGrams - loggedOut;
    }

    return days;
  }, [state.usageLogs, scopedItems, selectedCategory, kpis.totalInGrams, kpis.totalOutGrams]);

  const topUsageBars = useMemo(() => {
    return [...scopedItems]
      .map((v) => ({
        id: v.id,
        name: v.name,
        categoryLabel: CATEGORY_META[v.category].label,
        outGrams: Math.round(v.outgoing * v.gramPerUnit),
        inGrams: Math.round(v.incoming * v.gramPerUnit),
        finalGrams: getTotalGrams(v),
      }))
      .sort((a, b) => b.outGrams - a.outGrams)
      .slice(0, 8);
  }, [scopedItems]);

  const monthlySpendSeries = useMemo(() => {
    const map = new Map<string, number>();
    state.shoppingHistory.forEach((r) => {
      const ym = r.date.slice(0, 7);
      map.set(ym, (map.get(ym) || 0) + r.totalPrice);
    });
    if (!map.has(currentMonth)) map.set(currentMonth, 0);
    return Array.from(map.entries())
      .sort(([a], [b]) => a.localeCompare(b))
      .slice(-6)
      .map(([ym, total]) => {
        const [y, m] = ym.split('-').map(Number);
        const label = new Date(y, (m || 1) - 1, 1).toLocaleDateString('id-ID', {
          month: 'short',
          year: '2-digit',
        });
        return { ym, label, total };
      });
  }, [state.shoppingHistory, currentMonth]);

  const quickEditItems = useMemo(() => {
    const q = quickSearch.trim().toLowerCase();
    const list = q
      ? scopedItems.filter((v) => v.name.toLowerCase().includes(q))
      : scopedItems;
    return list.slice(0, 10);
  }, [scopedItems, quickSearch]);

  const svgW = 640;
  const svgH = 240;
  const padL = 56;
  const padR = 20;
  const padT = 20;
  const padB = 34;
  const plotW = svgW - padL - padR;
  const plotH = svgH - padT - padB;
  const maxTrendVal = Math.max(
    1000,
    ...trendSeries.map((d) => Math.max(d.incomingG, d.outgoingG))
  );

  const getPointX = (idx: number) =>
    padL + (trendSeries.length <= 1 ? plotW / 2 : (idx / (trendSeries.length - 1)) * plotW);
  const getPointY = (val: number) => padT + plotH - (val / maxTrendVal) * plotH;

  const incomingPath = trendSeries
    .map((d, i) => `${i === 0 ? 'M' : 'L'} ${getPointX(i).toFixed(1)} ${getPointY(d.incomingG).toFixed(1)}`)
    .join(' ');
  const outgoingPath = trendSeries
    .map((d, i) => `${i === 0 ? 'M' : 'L'} ${getPointX(i).toFixed(1)} ${getPointY(d.outgoingG).toFixed(1)}`)
    .join(' ');
  const outgoingArea = `${outgoingPath} L ${getPointX(trendSeries.length - 1).toFixed(1)} ${(padT + plotH).toFixed(1)} L ${getPointX(0).toFixed(1)} ${(padT + plotH).toFixed(1)} Z`;

  const maxBarGrams = Math.max(
    100,
    ...topUsageBars.map((b) => Math.max(b.outGrams, b.inGrams))
  );

  return (
    <div className="space-y-6">
      {/* Header + Category Filter Strip */}
      <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div>
          <h2 className="text-base font-bold text-slate-900">
            Ringkasan Stok & Grafik Tren Penggunaan Bahan (Real-Time)
          </h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Ubah angka stok di bawah atau di tabel kategori—seluruh grafik diperbarui seketika tanpa memuat ulang halaman.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg overflow-x-auto">
            <button
              type="button"
              onClick={() => setSelectedCategory('all')}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                selectedCategory === 'all'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Semua Kategori
            </button>
            {INVENTORY_CATEGORIES.map((cat) => (
              <button
                key={cat}
                type="button"
                onClick={() => setSelectedCategory(cat)}
                className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  selectedCategory === cat
                    ? 'bg-white text-teal-800 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {CATEGORY_META[cat].label}
              </button>
            ))}
          </div>

          <button
            type="button"
            onClick={() => exportDashboardImage(state, 'png')}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            <ImageIcon className="w-3.5 h-3.5" />
            PNG
          </button>
          <button
            type="button"
            onClick={() => exportDashboardImage(state, 'jpg')}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            <ImageIcon className="w-3.5 h-3.5" />
            JPG
          </button>
        </div>
      </div>

      {/* 4 KPI Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
        <div className="bg-white border border-slate-200 rounded-xl p-5">
          <div className="text-xs font-semibold text-slate-500">Total Gramasi Stok Aktif</div>
          <div className="mt-2 text-2xl font-bold font-mono tabular-nums text-slate-900">
            {formatNumber(kpis.totalFinalGrams)} g
          </div>
          <div className="mt-1 text-xs text-slate-500 font-mono tabular-nums">
            {(kpis.totalFinalGrams / 1000).toFixed(2)} Kg · {kpis.totalTypes} item
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-5">
          <div className="text-xs font-semibold text-slate-500">Total Pemakaian (Keluar)</div>
          <div className="mt-2 text-2xl font-bold font-mono tabular-nums text-teal-800">
            {formatNumber(kpis.totalOutGrams)} g
          </div>
          <div className="mt-1 text-xs text-slate-500 font-mono tabular-nums">
            Masuk: {formatNumber(kpis.totalInGrams)} g · {state.prepRecords.length} batch prep
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-5">
          <div className="text-xs font-semibold text-slate-500">Peringatan Stok Menipis</div>
          <div
            className={`mt-2 text-2xl font-bold font-mono tabular-nums ${
              kpis.lowStockItems.length > 0 ? 'text-amber-700' : 'text-emerald-700'
            }`}
          >
            {kpis.lowStockItems.length} Item
          </div>
          <div className="mt-1 text-xs text-slate-500">
            {kpis.lowStockItems.length > 0
              ? 'Perlu segera restok sebelum produksi'
              : 'Belum ada stok menipis'}
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-5">
          <div className="text-xs font-semibold text-slate-500">Pengeluaran Bulan Ini</div>
          <div className="mt-2 text-2xl font-bold font-mono tabular-nums text-slate-900">
            {formatRupiah(kpis.monthlySpend)}
          </div>
          <div className="mt-1 text-xs text-slate-500">
            <button
              type="button"
              onClick={() => onNavigateTab('belanja')}
              className="text-teal-700 font-semibold hover:underline"
            >
              Lihat riwayat belanja
            </button>
          </div>
        </div>
      </div>

      {/* Main Real-Time Visual Charts Grid */}
      <div className="grid grid-cols-1 xl:grid-cols-12 gap-6">
        <div className="xl:col-span-7 bg-white border border-slate-200 rounded-xl p-5">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-4">
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Tren Penggunaan Bahan vs Barang Masuk (7 Hari Terakhir)
              </h3>
              <p className="text-xs text-slate-500">
                Otomatis terupdate saat Anda mengubah angka di dasbor, tabel stok, atau form prep.
              </p>
            </div>
            <div className="flex items-center gap-4 text-xs">
              <span className="inline-flex items-center gap-1.5 text-slate-700 font-medium">
                <span className="w-3 h-1 bg-teal-700 inline-block rounded" />
                Pemakaian / Prep
              </span>
              <span className="inline-flex items-center gap-1.5 text-slate-700 font-medium">
                <span className="w-3 h-1 bg-sky-600 inline-block rounded" />
                Barang Masuk
              </span>
            </div>
          </div>

          <div className="relative">
            <svg viewBox={`0 0 ${svgW} ${svgH}`} className="w-full h-auto overflow-visible">
              {[0, 0.25, 0.5, 0.75, 1].map((ratio) => {
                const y = padT + plotH * (1 - ratio);
                const val = Math.round(maxTrendVal * ratio);
                return (
                  <g key={ratio}>
                    <line
                      x1={padL}
                      y1={y}
                      x2={svgW - padR}
                      y2={y}
                      stroke="#E2E8F0"
                      strokeDasharray="3 3"
                    />
                    <text
                      x={padL - 8}
                      y={y + 4}
                      textAnchor="end"
                      className="fill-slate-400 text-[10px] font-mono"
                    >
                      {val >= 1000 ? `${(val / 1000).toFixed(1)}k` : val}g
                    </text>
                  </g>
                );
              })}

              <path d={outgoingArea} fill="rgba(15, 118, 110, 0.10)" />
              <path
                d={incomingPath}
                fill="none"
                stroke="#0284C7"
                strokeWidth="2.5"
                strokeLinejoin="round"
                strokeLinecap="round"
              />
              <path
                d={outgoingPath}
                fill="none"
                stroke="#0F766E"
                strokeWidth="2.75"
                strokeLinejoin="round"
                strokeLinecap="round"
              />

              {trendSeries.map((pt, idx) => {
                const x = getPointX(idx);
                const yIn = getPointY(pt.incomingG);
                const yOut = getPointY(pt.outgoingG);
                const isHovered = hoveredDayIndex === idx;
                return (
                  <g
                    key={pt.date}
                    onMouseEnter={() => setHoveredDayIndex(idx)}
                    onMouseLeave={() => setHoveredDayIndex(null)}
                    className="cursor-pointer"
                  >
                    <rect
                      x={x - plotW / 14}
                      y={padT}
                      width={plotW / 7}
                      height={plotH}
                      fill="transparent"
                    />
                    {isHovered && (
                      <line
                        x1={x}
                        y1={padT}
                        x2={x}
                        y2={padT + plotH}
                        stroke="#94A3B8"
                        strokeWidth="1"
                      />
                    )}
                    <circle
                      cx={x}
                      cy={yIn}
                      r={isHovered ? 5 : 3.5}
                      fill="#0284C7"
                      stroke="#FFFFFF"
                      strokeWidth="1.5"
                    />
                    <circle
                      cx={x}
                      cy={yOut}
                      r={isHovered ? 5.5 : 4}
                      fill="#0F766E"
                      stroke="#FFFFFF"
                      strokeWidth="1.5"
                    />
                    <text
                      x={x}
                      y={svgH - 10}
                      textAnchor="middle"
                      className="fill-slate-500 text-[10.5px] font-medium"
                    >
                      {pt.label}
                    </text>
                  </g>
                );
              })}
            </svg>

            {hoveredDayIndex !== null && trendSeries[hoveredDayIndex] && (
              <div className="mt-2 px-3 py-2 bg-slate-900 text-white rounded-lg text-xs flex flex-wrap items-center justify-between gap-4">
                <span className="font-semibold">{trendSeries[hoveredDayIndex].date}</span>
                <div className="flex items-center gap-4 font-mono tabular-nums">
                  <span className="text-sky-300">
                    Masuk: {formatNumber(trendSeries[hoveredDayIndex].incomingG)} g
                  </span>
                  <span className="text-teal-300">
                    Pemakaian: {formatNumber(trendSeries[hoveredDayIndex].outgoingG)} g
                  </span>
                </div>
              </div>
            )}
          </div>
        </div>

        <div className="xl:col-span-5 bg-white border border-slate-200 rounded-xl p-5">
          <div className="mb-4">
            <h3 className="text-sm font-bold text-slate-900">
              Top Pemakaian Bahan (Gramasi Keluar)
            </h3>
            <p className="text-xs text-slate-500">
              Peringkat bahan dengan tingkat penggunaan tertinggi saat ini.
            </p>
          </div>

          <div className="space-y-3">
            {topUsageBars.map((bar, idx) => {
              const outPct = bar.outGrams > 0 ? Math.max(2, (bar.outGrams / maxBarGrams) * 100) : 0;
              const isHover = hoveredVegIndex === idx;
              return (
                <div
                  key={bar.id}
                  onMouseEnter={() => setHoveredVegIndex(idx)}
                  onMouseLeave={() => setHoveredVegIndex(null)}
                  className="space-y-1"
                >
                  <div className="flex items-center justify-between text-xs">
                    <span className="font-medium text-slate-800 truncate pr-2">
                      {idx + 1}. {bar.name}{' '}
                      <span className="text-slate-400 font-normal">· {bar.categoryLabel}</span>
                    </span>
                    <span className="font-mono tabular-nums font-semibold text-slate-900 shrink-0">
                      {formatNumber(bar.outGrams)} g
                    </span>
                  </div>
                  <div className="h-2.5 bg-slate-100 rounded-full overflow-hidden">
                    <div
                      className={`h-full rounded-full transition-all duration-150 ${
                        isHover ? 'bg-teal-600' : 'bg-teal-700'
                      }`}
                      style={{ width: `${outPct}%` }}
                    />
                  </div>
                  {isHover && (
                    <div className="text-[11px] font-mono tabular-nums text-slate-500 flex justify-between">
                      <span>Masuk: {formatNumber(bar.inGrams)} g</span>
                      <span>Sisa stok: {formatNumber(bar.finalGrams)} g</span>
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* Bottom Grid: Live Quick-Edit Panel + Low Stock Alerts + Monthly Spend */}
      <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-start">
        <div className="xl:col-span-7 bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50/70 flex flex-wrap items-center justify-between gap-3">
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Ubah Data Cepat di Dasbor (Sinkron Otomatis ke Grafik)
              </h3>
              <p className="text-xs text-slate-500">
                Edit Qty, Barang Masuk, atau Barang Keluar langsung di sini tanpa berpindah halaman.
              </p>
            </div>
            <div className="relative w-52">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={quickSearch}
                onChange={(e) => setQuickSearch(e.target.value)}
                placeholder="Filter item..."
                className="w-full pl-8 pr-3 py-1.5 text-xs bg-white border border-slate-200 rounded-lg"
              />
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse min-w-[600px]">
              <thead>
                <tr className="bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
                  <th className="py-2.5 px-4">Nama Bahan</th>
                  <th className="py-2.5 px-2 text-center w-24">Satuan</th>
                  <th className="py-2.5 px-2 text-right w-24">Qty</th>
                  <th className="py-2.5 px-2 text-right w-24">Masuk</th>
                  <th className="py-2.5 px-2 text-right w-24">Keluar</th>
                  <th className="py-2.5 px-4 text-right w-28">Hasil Akhir</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 text-xs">
                {quickEditItems.map((item) => (
                  <tr key={item.id} className="hover:bg-slate-50">
                    <td className="py-2 px-4">
                      <div className="font-semibold text-slate-900">{item.name}</div>
                      <div className="text-[11px] text-slate-400">
                        {CATEGORY_META[item.category].label}
                      </div>
                    </td>
                    <td className="py-2 px-2">
                      <select
                        value={item.unit}
                        onChange={(e) => {
                          const u = e.target.value as UnitType;
                          onUpdateVegetable(item.id, {
                            unit: u,
                            gramPerUnit: DEFAULT_GRAM_PER_UNIT[u],
                          });
                        }}
                        className="w-full px-1.5 py-1 border border-slate-200 rounded bg-white text-xs"
                      >
                        {UNIT_OPTIONS.map((u) => (
                          <option key={u} value={u}>
                            {u}
                          </option>
                        ))}
                      </select>
                    </td>
                    <td className="py-2 px-2">
                      <input
                        type="number"
                        min="0"
                        step="any"
                        value={item.qty}
                        onChange={(e) =>
                          onUpdateVegetable(item.id, {
                            qty: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        className="w-full text-right font-mono tabular-nums px-2 py-1 border border-slate-200 rounded"
                      />
                    </td>
                    <td className="py-2 px-2">
                      <input
                        type="number"
                        min="0"
                        step="any"
                        value={item.incoming}
                        onChange={(e) =>
                          onUpdateVegetable(item.id, {
                            incoming: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        className="w-full text-right font-mono tabular-nums px-2 py-1 border border-emerald-200 bg-emerald-50/40 rounded"
                      />
                    </td>
                    <td className="py-2 px-2">
                      <input
                        type="number"
                        min="0"
                        step="any"
                        value={item.outgoing}
                        onChange={(e) =>
                          onUpdateVegetable(item.id, {
                            outgoing: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        className="w-full text-right font-mono tabular-nums px-2 py-1 border border-amber-200 bg-amber-50/40 rounded"
                      />
                    </td>
                    <td className="py-2 px-4 text-right font-mono font-bold tabular-nums text-slate-900">
                      {formatNumber(getFinalStock(item))} {item.unit}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="px-5 py-3 border-t border-slate-200 bg-slate-50/70 flex justify-between items-center text-xs">
            <span className="text-slate-500">
              Menampilkan {quickEditItems.length} dari {scopedItems.length} item
            </span>
            <button
              type="button"
              onClick={() =>
                onNavigateTab(selectedCategory === 'all' ? 'sayuran' : selectedCategory)
              }
              className="font-semibold text-teal-700 hover:underline"
            >
              Buka Tabel Lengkap
            </button>
          </div>
        </div>

        <div className="xl:col-span-5 space-y-6">
          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50/70 flex items-center justify-between">
              <h3 className="text-sm font-bold text-slate-900">Notifikasi Stok Menipis</h3>
              <span className="text-xs font-mono font-semibold text-amber-700 tabular-nums">
                {kpis.lowStockItems.length} item
              </span>
            </div>

            <div className="divide-y divide-slate-200 max-h-64 overflow-y-auto">
              {kpis.lowStockItems.length === 0 ? (
                <div className="p-6 text-center text-xs text-slate-500">
                  Belum ada stok menipis atau habis pada kategori ini.
                </div>
              ) : (
                kpis.lowStockItems.map((item) => {
                  const s = getStockStatus(item);
                  const remaining = getFinalStock(item);
                  return (
                    <div
                      key={item.id}
                      className="px-5 py-3 flex items-center justify-between gap-3"
                    >
                      <div className="min-w-0">
                        <div className="flex items-center gap-2">
                          <AlertTriangle
                            className={`w-3.5 h-3.5 shrink-0 ${
                              s === 'habis' ? 'text-red-600' : 'text-amber-600'
                            }`}
                          />
                          <span className="text-xs font-bold text-slate-900 truncate">
                            {item.name}
                          </span>
                        </div>
                        <div className="text-[11px] text-slate-500 font-mono tabular-nums mt-0.5">
                          {CATEGORY_META[item.category].label} · Sisa: {formatNumber(remaining)}{' '}
                          {item.unit}
                        </div>
                      </div>

                      <button
                        type="button"
                        onClick={() =>
                          onRecordIncoming(
                            item.id,
                            Math.max(1, item.minStock),
                            'Restok cepat dari dasbor'
                          )
                        }
                        className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-200 rounded-lg hover:bg-teal-100 whitespace-nowrap shrink-0"
                      >
                        <ArrowDownToLine className="w-3 h-3" />
                        +{Math.max(1, item.minStock)} {item.unit}
                      </button>
                    </div>
                  );
                })
              )}
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-xl p-5">
            <div className="flex items-center justify-between mb-3">
              <h3 className="text-sm font-bold text-slate-900">Pengeluaran Belanja Bulanan</h3>
              <button
                type="button"
                onClick={() => onNavigateTab('belanja')}
                className="text-xs font-semibold text-teal-700 hover:underline"
              >
                Kelola Belanja
              </button>
            </div>
            <div className="space-y-2.5">
              {monthlySpendSeries.map((m) => {
                const maxSpend = Math.max(1, ...monthlySpendSeries.map((x) => x.total));
                const pct = m.total > 0 ? Math.max(4, Math.round((m.total / maxSpend) * 100)) : 0;
                return (
                  <div key={m.ym} className="space-y-1">
                    <div className="flex items-center justify-between text-xs">
                      <span className="font-medium text-slate-700">{m.label}</span>
                      <span className="font-mono tabular-nums font-bold text-slate-900">
                        {formatRupiah(m.total)}
                      </span>
                    </div>
                    <div className="h-2 bg-slate-100 rounded-full overflow-hidden">
                      <div
                        className="h-full bg-slate-800 rounded-full"
                        style={{ width: `${pct}%` }}
                      />
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
