import React from 'react';
import type { PrepRecord } from '../types/inventory.ts';
import { formatNumber } from '../types/inventory.ts';

interface PrepHalfFormProps {
  prep: PrepRecord;
  compact?: boolean;
}

export const PrepHalfForm: React.FC<PrepHalfFormProps> = ({ prep, compact = false }) => {
  const rowCount = Math.max(20, prep.rows.length);
  const cellPy = compact ? 'py-[2px]' : 'py-[3px]';
  const textSz = compact ? 'text-[10px]' : 'text-[11px]';

  return (
    <div className="bg-white text-slate-950 w-full flex flex-col">
      {/* Top grey banner matching reference layout */}
      <div className="bg-[#D4D7DD] border border-slate-800 py-1.5 px-3 text-center">
        <span className="text-xs font-bold tracking-wide uppercase text-slate-950">
          FORM PREPAREAN DAPUR
        </span>
      </div>

      {/* Metadata block */}
      <div className={`px-6 py-2.5 space-y-0.5 ${textSz}`}>
        <div className="grid grid-cols-[88px_12px_1fr]">
          <span>Divisi</span>
          <span>:</span>
          <span className="font-semibold">{prep.divisi || ''}</span>
        </div>
        <div className="grid grid-cols-[88px_12px_1fr]">
          <span>Tanggal</span>
          <span>:</span>
          <span className="font-mono font-semibold">{prep.tanggal || ''}</span>
        </div>
        <div className="grid grid-cols-[88px_12px_1fr]">
          <span>Nama Menu</span>
          <span>:</span>
          <span className="font-semibold">{prep.namaMenu || '-'}</span>
        </div>
        <div className="grid grid-cols-[88px_12px_1fr]">
          <span>Nama</span>
          <span>:</span>
          <span className="font-semibold">{prep.nama || ''}</span>
        </div>
      </div>

      {/* 20-Row Prep Table */}
      <table className={`w-full border-collapse border border-slate-800 ${textSz}`}>
        <thead>
          <tr className="bg-[#D4D7DD] text-slate-950 font-bold">
            <th className="border border-slate-800 py-1 px-1 text-center w-10">No.</th>
            <th className="border border-slate-800 py-1 px-2 text-center">Nama Bahan</th>
            <th className="border border-slate-800 py-1 px-2 text-center w-20">Qty</th>
            <th className="border border-slate-800 py-1 px-2 text-center w-20">Unit</th>
          </tr>
        </thead>
        <tbody>
          {Array.from({ length: rowCount }, (_, idx) => {
            const r = prep.rows[idx];
            return (
              <tr key={idx} className="bg-white">
                <td className={`border border-slate-700 ${cellPy} px-1 text-center font-mono tabular-nums`}>
                  {idx + 1}
                </td>
                <td className={`border border-slate-700 ${cellPy} px-2 text-left`}>
                  {r?.materialName || ''}
                </td>
                <td className={`border border-slate-700 ${cellPy} px-2 text-center font-mono tabular-nums`}>
                  {r && r.qty !== '' ? formatNumber(Number(r.qty)) : ''}
                </td>
                <td className={`border border-slate-700 ${cellPy} px-2 text-center`}>
                  {r?.unit || ''}
                </td>
              </tr>
            );
          })}
        </tbody>
        <tfoot>
          <tr className="bg-[#D4D7DD] font-semibold">
            <td className={`border border-slate-800 ${cellPy} px-1`} />
            <td className={`border border-slate-800 ${cellPy} px-2 text-center`}>
              Total hasil akhir (gramasi total)
            </td>
            <td
              colSpan={2}
              className={`border border-slate-800 ${cellPy} px-2 text-center font-mono tabular-nums`}
            >
              {prep.totalFinalGrams > 0 ? `${formatNumber(prep.totalFinalGrams)} gram` : ''}
            </td>
          </tr>
          <tr className="bg-[#D4D7DD] font-semibold">
            <td className={`border border-slate-800 ${cellPy} px-1`} />
            <td className={`border border-slate-800 ${cellPy} px-2 text-center`}>Total pack</td>
            <td
              colSpan={2}
              className={`border border-slate-800 ${cellPy} px-2 text-center font-mono tabular-nums`}
            >
              {prep.totalPack > 0 && prep.totalFinalGrams > 0
                ? `${formatNumber(prep.totalPack)} pack`
                : ''}
            </td>
          </tr>
          <tr className="bg-[#D4D7DD] font-semibold">
            <td className={`border border-slate-800 ${cellPy} px-1`} />
            <td className={`border border-slate-800 ${cellPy} px-2 text-center`}>
              Gramasi per pack
            </td>
            <td
              colSpan={2}
              className={`border border-slate-800 ${cellPy} px-2 text-center font-mono tabular-nums`}
            >
              {prep.gramsPerPack > 0 ? `${formatNumber(prep.gramsPerPack)} gram/pack` : ''}
            </td>
          </tr>
        </tfoot>
      </table>

      {/* Note lines matching paper form */}
      <div className={`px-6 pt-3 space-y-2 ${textSz}`}>
        <div className="flex items-end gap-2">
          <span className="shrink-0">Note :</span>
          <div className="flex-1 border-b border-slate-800 min-h-[14px] px-1">
            {prep.note || ''}
          </div>
        </div>
        <div className="border-b border-slate-800 h-3" />
      </div>
    </div>
  );
};
