import type {
  AppStoreState,
  InventoryCategory,
  PrepRecord,
  VegetableItem,
} from '../types/inventory.ts';
import {
  CATEGORY_META,
  formatNumber,
  formatRupiah,
  getFinalStock,
  getStockStatus,
  getTotalGrams,
} from '../types/inventory.ts';

import { downloadCanvasUniversal } from './universalDownload.ts';

export type ImageExportFormat = 'png' | 'jpg';

function triggerCanvasDownload(canvas: HTMLCanvasElement, filename: string, format: ImageExportFormat): void {
  downloadCanvasUniversal(canvas, filename, format);
}

function drawTextEllipsis(
  ctx: CanvasRenderingContext2D,
  text: string,
  x: number,
  y: number,
  maxWidth: number,
  align: CanvasTextAlign = 'left'
): void {
  ctx.textAlign = align;
  let str = text;
  if (ctx.measureText(str).width <= maxWidth) {
    ctx.fillText(str, x, y);
    return;
  }
  while (str.length > 1 && ctx.measureText(`${str}…`).width > maxWidth) {
    str = str.slice(0, -1);
  }
  ctx.fillText(`${str}…`, x, y);
}

export function exportStockTableImage(
  items: VegetableItem[],
  format: ImageExportFormat,
  category: InventoryCategory = 'sayuran'
): void {
  const meta = CATEGORY_META[category];
  const scale = 3;
  const width = 1280;
  const paddingX = 40;
  const headerAreaH = 108;
  const tableHeaderH = 44;
  const rowH = 36;
  const totalRowH = 42;
  const footerH = 44;
  const effectiveRows = Math.max(1, items.length);
  const height = headerAreaH + tableHeaderH + effectiveRows * rowH + totalRowH + footerH + 30;

  const canvas = document.createElement('canvas');
  canvas.width = width * scale;
  canvas.height = height * scale;
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

  ctx.scale(scale, scale);

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, width, height);

  ctx.fillStyle = '#0F766E';
  ctx.fillRect(0, 0, width, 6);

  ctx.fillStyle = '#0F172A';
  ctx.font = '700 22px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText(meta.reportTitle, paddingX, 48);

  ctx.fillStyle = '#475569';
  ctx.font = '500 13px "Plus Jakarta Sans", system-ui, sans-serif';
  const dateLabel = new Date().toLocaleString('id-ID', {
    dateStyle: 'full',
    timeStyle: 'short',
  });
  ctx.fillText(`Dicetak: ${dateLabel}  •  Total Item: ${items.length} ${meta.label}`, paddingX, 74);

  const tableW = width - paddingX * 2;
  const cols = [
    { label: 'No', w: 54, align: 'center' as CanvasTextAlign },
    { label: meta.itemColumnLabel, w: 266, align: 'left' as CanvasTextAlign },
    { label: 'Satuan', w: 100, align: 'center' as CanvasTextAlign },
    { label: 'Qty', w: 105, align: 'right' as CanvasTextAlign },
    { label: 'Barang Masuk', w: 125, align: 'right' as CanvasTextAlign },
    { label: 'Barang Keluar', w: 125, align: 'right' as CanvasTextAlign },
    { label: 'Hasil Akhir', w: 125, align: 'right' as CanvasTextAlign },
    { label: 'Total Gramasi', w: 165, align: 'right' as CanvasTextAlign },
    { label: 'Status', w: 135, align: 'center' as CanvasTextAlign },
  ];

  const startY = headerAreaH;
  ctx.fillStyle = '#0F172A';
  ctx.fillRect(paddingX, startY, tableW, tableHeaderH);

  ctx.fillStyle = '#FFFFFF';
  ctx.font = '700 12.5px "Plus Jakarta Sans", system-ui, sans-serif';
  let curX = paddingX;
  cols.forEach((col) => {
    const textX =
      col.align === 'center'
        ? curX + col.w / 2
        : col.align === 'right'
        ? curX + col.w - 12
        : curX + 12;
    drawTextEllipsis(ctx, col.label, textX, startY + 27, col.w - 16, col.align);
    curX += col.w;
  });

  if (items.length === 0) {
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(paddingX, startY + tableHeaderH, tableW, rowH);
    ctx.fillStyle = '#64748B';
    ctx.font = '500 13px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText('Belum ada item pada kategori ini.', width / 2, startY + tableHeaderH + 22);
  } else {
    items.forEach((item, idx) => {
      const rowY = startY + tableHeaderH + idx * rowH;
      ctx.fillStyle = idx % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
      ctx.fillRect(paddingX, rowY, tableW, rowH);

      const finalStock = getFinalStock(item);
      const totalGrams = getTotalGrams(item);
      const status = getStockStatus(item);
      const statusText =
        status === 'kosong'
          ? 'Belum Diisi'
          : status === 'habis'
          ? 'Habis'
          : status === 'hampir_habis'
          ? 'Hampir Habis'
          : 'Aman';

      const cells = [
        String(idx + 1),
        item.name,
        item.unit,
        formatNumber(item.qty),
        formatNumber(item.incoming),
        formatNumber(item.outgoing),
        formatNumber(finalStock),
        `${formatNumber(totalGrams)} g`,
        statusText,
      ];

      curX = paddingX;
      cells.forEach((val, cIdx) => {
        const col = cols[cIdx];
        const textX =
          col.align === 'center'
            ? curX + col.w / 2
            : col.align === 'right'
            ? curX + col.w - 12
            : curX + 12;

        if (cIdx === 8) {
          ctx.fillStyle =
            status === 'kosong'
              ? '#64748B'
              : status === 'habis'
              ? '#DC2626'
              : status === 'hampir_habis'
              ? '#D97706'
              : '#0F766E';
          ctx.font = '700 12px "Plus Jakarta Sans", system-ui, sans-serif';
        } else if (cIdx >= 3 && cIdx <= 7) {
          ctx.fillStyle = cIdx === 6 || cIdx === 7 ? '#0F172A' : '#334155';
          ctx.font = `${cIdx === 6 || cIdx === 7 ? '700' : '500'} 12.5px "JetBrains Mono", monospace`;
        } else {
          ctx.fillStyle = '#0F172A';
          ctx.font = `${cIdx === 1 ? '600' : '500'} 13px "Plus Jakarta Sans", system-ui, sans-serif`;
        }

        drawTextEllipsis(ctx, val, textX, rowY + 23, col.w - 16, col.align);

        ctx.strokeStyle = '#E2E8F0';
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(curX, rowY);
        ctx.lineTo(curX, rowY + rowH);
        ctx.stroke();

        curX += col.w;
      });

      ctx.strokeStyle = '#E2E8F0';
      ctx.beginPath();
      ctx.moveTo(paddingX, rowY + rowH);
      ctx.lineTo(paddingX + tableW, rowY + rowH);
      ctx.stroke();
    });
  }

  const totalY = startY + tableHeaderH + effectiveRows * rowH;
  ctx.fillStyle = '#E0F2FE';
  ctx.fillRect(paddingX, totalY, tableW, totalRowH);

  const sumQty = items.reduce((s, v) => s + v.qty, 0);
  const sumIn = items.reduce((s, v) => s + v.incoming, 0);
  const sumOut = items.reduce((s, v) => s + v.outgoing, 0);
  const sumFinal = items.reduce((s, v) => s + getFinalStock(v), 0);
  const sumGrams = items.reduce((s, v) => s + getTotalGrams(v), 0);

  const totalCells = [
    '',
    'TOTAL KESELURUHAN',
    '-',
    formatNumber(sumQty),
    formatNumber(sumIn),
    formatNumber(sumOut),
    formatNumber(sumFinal),
    `${formatNumber(sumGrams)} g`,
    `${(sumGrams / 1000).toFixed(2)} Kg`,
  ];

  curX = paddingX;
  totalCells.forEach((val, cIdx) => {
    const col = cols[cIdx];
    const textX =
      col.align === 'center'
        ? curX + col.w / 2
        : col.align === 'right'
        ? curX + col.w - 12
        : curX + 12;
    ctx.fillStyle = '#0F172A';
    ctx.font =
      cIdx >= 3 && cIdx <= 8
        ? '700 13px "JetBrains Mono", monospace'
        : '700 13px "Plus Jakarta Sans", system-ui, sans-serif';
    drawTextEllipsis(ctx, val, textX, totalY + 26, col.w - 16, col.align);
    curX += col.w;
  });

  ctx.strokeStyle = '#94A3B8';
  ctx.lineWidth = 1.5;
  ctx.strokeRect(
    paddingX,
    startY,
    tableW,
    tableHeaderH + effectiveRows * rowH + totalRowH
  );

  ctx.fillStyle = '#64748B';
  ctx.font = '500 11.5px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText(`DapurStok · Laporan Inventaris & Gramasi ${meta.label}`, paddingX, height - 18);

  triggerCanvasDownload(
    canvas,
    `Stok_${meta.fileSlug}_${new Date().toISOString().slice(0, 10)}`,
    format
  );
}

export function exportPrepFormImage(prep: PrepRecord, format: ImageExportFormat): void {
  const scale = 3;
  const width = 960;
  const paddingX = 48;
  const rowsToDraw = Math.max(20, prep.rows.length);
  const rowH = 30;
  const summaryRows = 3;
  const headerBoxH = 44;
  const metaH = 122;
  const tableHeaderH = 34;
  const noteH = 74;
  const height = 40 + headerBoxH + metaH + tableHeaderH + rowsToDraw * rowH + summaryRows * rowH + noteH + 40;

  const canvas = document.createElement('canvas');
  canvas.width = width * scale;
  canvas.height = height * scale;
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

  ctx.scale(scale, scale);
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, width, height);

  const innerW = width - paddingX * 2;

  ctx.fillStyle = '#E2E8F0';
  ctx.fillRect(paddingX, 34, innerW, headerBoxH);
  ctx.strokeStyle = '#334155';
  ctx.lineWidth = 1.25;
  ctx.strokeRect(paddingX, 34, innerW, headerBoxH);

  ctx.fillStyle = '#0F172A';
  ctx.font = '700 18px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText('FORM PREP PRODUKSI DAPUR', width / 2, 62);

  const metaStartY = 98;
  const metaItems = [
    ['Divisi', prep.divisi || '-'],
    ['Tanggal', prep.tanggal || '-'],
    ['Nama Menu', prep.namaMenu || '-'],
    ['Nama', prep.nama || '-'],
  ];

  ctx.textAlign = 'left';
  metaItems.forEach(([label, val], idx) => {
    const y = metaStartY + idx * 26;
    ctx.fillStyle = '#1E293B';
    ctx.font = '700 14px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.fillText(label, paddingX + 100, y);
    ctx.fillText(':', paddingX + 230, y);
    ctx.font = '500 14px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.fillText(val, paddingX + 248, y);
  });

  const tableStartY = 34 + headerBoxH + metaH;
  const cols = [
    { label: 'No.', w: 96, align: 'center' as CanvasTextAlign },
    { label: 'Nama Bahan', w: 384, align: 'left' as CanvasTextAlign },
    { label: 'Qty', w: 192, align: 'center' as CanvasTextAlign },
    { label: 'Unit', w: 192, align: 'center' as CanvasTextAlign },
  ];

  ctx.fillStyle = '#CBD5E1';
  ctx.fillRect(paddingX, tableStartY, innerW, tableHeaderH);
  ctx.fillStyle = '#0F172A';
  ctx.font = '700 13px "Plus Jakarta Sans", system-ui, sans-serif';
  let cx = paddingX;
  cols.forEach((c) => {
    const tx = c.align === 'center' ? cx + c.w / 2 : cx + 14;
    drawTextEllipsis(ctx, c.label, tx, tableStartY + 22, c.w - 16, c.align);
    cx += c.w;
  });

  for (let i = 0; i < rowsToDraw; i++) {
    const r = prep.rows[i];
    const ry = tableStartY + tableHeaderH + i * rowH;
    ctx.fillStyle = i % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
    ctx.fillRect(paddingX, ry, innerW, rowH);

    const vals = [
      String(i + 1),
      r?.materialName || '',
      r?.qty !== undefined && r?.qty !== '' ? formatNumber(Number(r.qty)) : '',
      r?.unit || '',
    ];

    cx = paddingX;
    vals.forEach((v, ci) => {
      const c = cols[ci];
      const tx = c.align === 'center' ? cx + c.w / 2 : cx + 14;
      ctx.fillStyle = '#0F172A';
      ctx.font =
        ci === 2
          ? '600 13px "JetBrains Mono", monospace'
          : '500 13px "Plus Jakarta Sans", system-ui, sans-serif';
      drawTextEllipsis(ctx, v, tx, ry + 20, c.w - 16, c.align);

      ctx.strokeStyle = '#64748B';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(cx, ry);
      ctx.lineTo(cx, ry + rowH);
      ctx.stroke();
      cx += c.w;
    });

    ctx.strokeStyle = '#64748B';
    ctx.beginPath();
    ctx.moveTo(paddingX, ry + rowH);
    ctx.lineTo(paddingX + innerW, ry + rowH);
    ctx.stroke();
  }

  const sumStartY = tableStartY + tableHeaderH + rowsToDraw * rowH;
  const summaryDefs = [
    ['Total hasil akhir (gramasi total)', `${formatNumber(prep.totalFinalGrams)} gram`],
    ['Total pack', `${formatNumber(prep.totalPack)} pack`],
    ['Gramasi per pack', `${formatNumber(prep.gramsPerPack)} gram/pack`],
  ];

  summaryDefs.forEach(([label, value], sIdx) => {
    const sy = sumStartY + sIdx * rowH;
    ctx.fillStyle = '#E2E8F0';
    ctx.fillRect(paddingX, sy, innerW, rowH);

    ctx.strokeStyle = '#64748B';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(paddingX + cols[0].w, sy);
    ctx.lineTo(paddingX + cols[0].w, sy + rowH);
    ctx.moveTo(paddingX + cols[0].w + cols[1].w, sy);
    ctx.lineTo(paddingX + cols[0].w + cols[1].w, sy + rowH);
    ctx.moveTo(paddingX, sy + rowH);
    ctx.lineTo(paddingX + innerW, sy + rowH);
    ctx.stroke();

    ctx.fillStyle = '#0F172A';
    ctx.font = '700 12.5px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText(label, paddingX + cols[0].w + cols[1].w / 2, sy + 20);

    ctx.font = '700 13px "JetBrains Mono", monospace';
    ctx.fillText(
      value,
      paddingX + cols[0].w + cols[1].w + (cols[2].w + cols[3].w) / 2,
      sy + 20
    );
  });

  ctx.strokeStyle = '#334155';
  ctx.lineWidth = 1.5;
  ctx.strokeRect(
    paddingX,
    tableStartY,
    innerW,
    tableHeaderH + (rowsToDraw + summaryRows) * rowH
  );

  const noteY = sumStartY + summaryRows * rowH + 28;
  ctx.fillStyle = '#0F172A';
  ctx.font = '700 13px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText(`Note : ${prep.note || '-'}`, paddingX + 80, noteY);

  const safeMenu = (prep.namaMenu || 'Form_Prep').replace(/[^a-zA-Z0-9_-]+/g, '_');
  triggerCanvasDownload(canvas, `Form_Prep_${safeMenu}_${prep.tanggal || 'hari_ini'}`, format);
}

function drawCanvasHalfA4Prep(
  ctx: CanvasRenderingContext2D,
  prep: PrepRecord,
  offsetX: number,
  halfW: number
): void {
  const topY = 44;
  const bannerH = 38;

  // Grey banner "FORM PREPAREAN DAPUR"
  ctx.fillStyle = '#D4D7DD';
  ctx.fillRect(offsetX, topY, halfW, bannerH);
  ctx.strokeStyle = '#1E293B';
  ctx.lineWidth = 1.4;
  ctx.strokeRect(offsetX, topY, halfW, bannerH);

  ctx.fillStyle = '#0F172A';
  ctx.font = '700 15px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText('FORM PREPAREAN DAPUR', offsetX + halfW / 2, topY + 24);

  // Metadata rows
  const metaRows: Array<[string, string]> = [
    ['Divisi', prep.divisi || ''],
    ['Tanggal', prep.tanggal || ''],
    ['Nama Menu', prep.namaMenu || '-'],
    ['Nama', prep.nama || ''],
  ];
  ctx.textAlign = 'left';
  metaRows.forEach(([label, val], idx) => {
    const y = topY + bannerH + 26 + idx * 24;
    ctx.fillStyle = '#0F172A';
    ctx.font = '500 13px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.fillText(label, offsetX + 92, y);
    ctx.fillText(':', offsetX + 245, y);
    ctx.font = '600 13px "Plus Jakarta Sans", system-ui, sans-serif';
    drawTextEllipsis(ctx, val, offsetX + 260, y, halfW - 270, 'left');
  });

  // Table geometry
  const tableStartY = topY + bannerH + 116;
  const tableHeaderH = 32;
  const rowH = 29;
  const rowsToDraw = Math.max(20, prep.rows.length);
  const cNo = 72;
  const cQty = 140;
  const cUnit = 140;
  const cName = halfW - cNo - cQty - cUnit;
  const cols = [
    { label: 'No.', w: cNo, align: 'center' as CanvasTextAlign },
    { label: 'Nama Bahan', w: cName, align: 'left' as CanvasTextAlign },
    { label: 'Qty', w: cQty, align: 'center' as CanvasTextAlign },
    { label: 'Unit', w: cUnit, align: 'center' as CanvasTextAlign },
  ];

  // Table header
  ctx.fillStyle = '#D4D7DD';
  ctx.fillRect(offsetX, tableStartY, halfW, tableHeaderH);
  ctx.fillStyle = '#0F172A';
  ctx.font = '700 12.5px "Plus Jakarta Sans", system-ui, sans-serif';
  let cx = offsetX;
  cols.forEach((c) => {
    const tx = c.align === 'center' ? cx + c.w / 2 : cx + 10;
    drawTextEllipsis(ctx, c.label, tx, tableStartY + 21, c.w - 14, c.align);
    ctx.strokeStyle = '#1E293B';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(cx, tableStartY);
    ctx.lineTo(cx, tableStartY + tableHeaderH);
    ctx.stroke();
    cx += c.w;
  });

  // 20 rows
  for (let i = 0; i < rowsToDraw; i++) {
    const r = prep.rows[i];
    const ry = tableStartY + tableHeaderH + i * rowH;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(offsetX, ry, halfW, rowH);

    const vals = [
      String(i + 1),
      r?.materialName || '',
      r?.qty !== undefined && r?.qty !== '' ? formatNumber(Number(r.qty)) : '',
      r?.unit || '',
    ];

    cx = offsetX;
    vals.forEach((v, ci) => {
      const c = cols[ci];
      const tx = c.align === 'center' ? cx + c.w / 2 : cx + 10;
      ctx.fillStyle = '#0F172A';
      ctx.font =
        ci === 2
          ? '600 12.5px "JetBrains Mono", monospace'
          : '500 12.5px "Plus Jakarta Sans", system-ui, sans-serif';
      drawTextEllipsis(ctx, v, tx, ry + 19, c.w - 14, c.align);

      ctx.strokeStyle = '#334155';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(cx, ry);
      ctx.lineTo(cx, ry + rowH);
      ctx.stroke();
      cx += c.w;
    });

    ctx.strokeStyle = '#334155';
    ctx.beginPath();
    ctx.moveTo(offsetX, ry + rowH);
    ctx.lineTo(offsetX + halfW, ry + rowH);
    ctx.stroke();
  }

  // 3 Grey summary footer rows
  const sumStartY = tableStartY + tableHeaderH + rowsToDraw * rowH;
  const summaryDefs = [
    [
      'Total hasil akhir (gramasi total)',
      prep.totalFinalGrams > 0 ? `${formatNumber(prep.totalFinalGrams)} gram` : '',
    ],
    [
      'Total pack',
      prep.totalPack > 0 && prep.totalFinalGrams > 0 ? `${formatNumber(prep.totalPack)} pack` : '',
    ],
    [
      'Gramasi per pack',
      prep.gramsPerPack > 0 ? `${formatNumber(prep.gramsPerPack)} gram/pack` : '',
    ],
  ];

  summaryDefs.forEach(([label, value], sIdx) => {
    const sy = sumStartY + sIdx * rowH;
    ctx.fillStyle = '#D4D7DD';
    ctx.fillRect(offsetX, sy, halfW, rowH);

    ctx.strokeStyle = '#334155';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(offsetX + cols[0].w, sy);
    ctx.lineTo(offsetX + cols[0].w, sy + rowH);
    ctx.moveTo(offsetX + cols[0].w + cols[1].w, sy);
    ctx.lineTo(offsetX + cols[0].w + cols[1].w, sy + rowH);
    ctx.moveTo(offsetX, sy + rowH);
    ctx.lineTo(offsetX + halfW, sy + rowH);
    ctx.stroke();

    ctx.fillStyle = '#0F172A';
    ctx.font = '700 12px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText(label, offsetX + cols[0].w + cols[1].w / 2, sy + 19);

    ctx.font = '700 12.5px "JetBrains Mono", monospace';
    ctx.fillText(
      value,
      offsetX + cols[0].w + cols[1].w + (cols[2].w + cols[3].w) / 2,
      sy + 19
    );
  });

  // Outer crisp border around table
  ctx.strokeStyle = '#0F172A';
  ctx.lineWidth = 1.5;
  ctx.strokeRect(
    offsetX,
    tableStartY,
    halfW,
    tableHeaderH + (rowsToDraw + 3) * rowH
  );

  // Note lines below table
  const noteY = sumStartY + 3 * rowH + 34;
  ctx.fillStyle = '#0F172A';
  ctx.font = '500 13px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText('Note :', offsetX + 92, noteY);

  ctx.strokeStyle = '#0F172A';
  ctx.lineWidth = 1.1;
  ctx.beginPath();
  ctx.moveTo(offsetX + 138, noteY + 3);
  ctx.lineTo(offsetX + 410, noteY + 3);
  ctx.moveTo(offsetX + 92, noteY + 28);
  ctx.lineTo(offsetX + 410, noteY + 28);
  ctx.stroke();

  if (prep.note) {
    ctx.font = '500 12.5px "Plus Jakarta Sans", system-ui, sans-serif';
    drawTextEllipsis(ctx, prep.note, offsetX + 144, noteY - 1, 260, 'left');
  }
}

export function exportPrepPrint2UpImage(
  leftPrep: PrepRecord,
  format: ImageExportFormat,
  rightPrep?: PrepRecord
): void {
  const scale = 2; // 2x on 1680x1188 = 3360x2376 ultra-crisp A4 Landscape 300dpi equivalent
  const width = 1680;
  const height = 1188;
  const marginX = 48;
  const gap = 84;
  const halfW = (width - marginX * 2 - gap) / 2;

  const canvas = document.createElement('canvas');
  canvas.width = width * scale;
  canvas.height = height * scale;
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

  ctx.scale(scale, scale);
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, width, height);

  drawCanvasHalfA4Prep(ctx, leftPrep, marginX, halfW);
  drawCanvasHalfA4Prep(ctx, rightPrep ?? leftPrep, marginX + halfW + gap, halfW);

  const safeMenu = (leftPrep.namaMenu || 'Form_Prep').replace(/[^a-zA-Z0-9_-]+/g, '_');
  triggerCanvasDownload(
    canvas,
    `Print_Prep_2Up_A4_${safeMenu}_${leftPrep.tanggal || 'hari_ini'}`,
    format
  );
}

export function exportDashboardImage(state: AppStoreState, format: ImageExportFormat): void {
  const scale = 3;
  const width = 1200;
  const height = 740;

  const canvas = document.createElement('canvas');
  canvas.width = width * scale;
  canvas.height = height * scale;
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

  ctx.scale(scale, scale);
  ctx.fillStyle = '#F8FAFC';
  ctx.fillRect(0, 0, width, height);

  ctx.fillStyle = '#0F766E';
  ctx.fillRect(0, 0, width, 6);

  ctx.fillStyle = '#0F172A';
  ctx.font = '700 24px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText('RINGKASAN ANALITIK & TREN PENGGUNAAN BAHAN', 44, 52);

  ctx.fillStyle = '#475569';
  ctx.font = '500 13px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.fillText(`Pembaruan Real-Time: ${new Date(state.lastUpdated).toLocaleString('id-ID')}`, 44, 76);

  const totalItems = state.vegetables.length;
  const totalGrams = state.vegetables.reduce((s, v) => s + getTotalGrams(v), 0);
  const lowItems = state.vegetables.filter((v) => {
    const st = getStockStatus(v);
    return st === 'hampir_habis' || st === 'habis';
  }).length;
  const currentMonth = new Date().toISOString().slice(0, 7);
  const monthlySpend = state.shoppingHistory
    .filter((r) => r.date.startsWith(currentMonth))
    .reduce((s, r) => s + r.totalPrice, 0);

  const kpis = [
    { label: 'Total Item Gudang', value: `${totalItems} Item`, sub: '4 kategori terpisah' },
    { label: 'Total Gramasi Stok', value: `${formatNumber(totalGrams)} g`, sub: `${(totalGrams / 1000).toFixed(2)} Kg ekuivalen` },
    { label: 'Stok Hampir Habis', value: `${lowItems} Item`, sub: lowItems > 0 ? 'Perlu restok segera' : 'Semua aman' },
    { label: 'Belanja Bulan Ini', value: formatRupiah(monthlySpend), sub: `${state.prepRecords.length} batch prep tercatat` },
  ];

  const cardW = 264;
  const gap = 18;
  kpis.forEach((k, idx) => {
    const cx = 44 + idx * (cardW + gap);
    const cy = 104;
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(cx, cy, cardW, 102);
    ctx.strokeStyle = '#E2E8F0';
    ctx.lineWidth = 1;
    ctx.strokeRect(cx, cy, cardW, 102);

    ctx.fillStyle = '#64748B';
    ctx.font = '600 12px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.fillText(k.label, cx + 18, cy + 28);

    ctx.fillStyle = '#0F172A';
    ctx.font = '700 21px "JetBrains Mono", monospace';
    drawTextEllipsis(ctx, k.value, cx + 18, cy + 60, cardW - 36, 'left');

    ctx.fillStyle = '#475569';
    ctx.font = '500 11.5px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.fillText(k.sub, cx + 18, cy + 84);
  });

  const chartX = 44;
  const chartY = 232;
  const chartW = width - 88;
  const chartH = 460;

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(chartX, chartY, chartW, chartH);
  ctx.strokeStyle = '#E2E8F0';
  ctx.strokeRect(chartX, chartY, chartW, chartH);

  ctx.fillStyle = '#0F172A';
  ctx.font = '700 16px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.fillText('Top 10 Penggunaan Bahan Tertinggi (Barang Keluar dalam Gramasi)', chartX + 24, chartY + 34);

  const sorted = [...state.vegetables]
    .map((v) => ({
      name: v.name,
      outGrams: Math.round(v.outgoing * v.gramPerUnit),
      inGrams: Math.round(v.incoming * v.gramPerUnit),
    }))
    .sort((a, b) => b.outGrams - a.outGrams)
    .slice(0, 10);

  const maxG = Math.max(1, ...sorted.map((s) => Math.max(s.outGrams, s.inGrams)));
  const barAreaX = chartX + 210;
  const barMaxW = chartW - 360;

  sorted.forEach((row, i) => {
    const ry = chartY + 68 + i * 36;
    ctx.fillStyle = '#1E293B';
    ctx.font = '600 13px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.textAlign = 'left';
    drawTextEllipsis(ctx, `${i + 1}. ${row.name}`, chartX + 24, ry + 16, 175, 'left');

    ctx.fillStyle = '#F1F5F9';
    ctx.fillRect(barAreaX, ry + 4, barMaxW, 18);

    const bw = row.outGrams > 0 ? Math.max(4, (row.outGrams / maxG) * barMaxW) : 0;
    ctx.fillStyle = '#0F766E';
    ctx.fillRect(barAreaX, ry + 4, bw, 18);

    ctx.fillStyle = '#0F172A';
    ctx.font = '600 12.5px "JetBrains Mono", monospace';
    ctx.textAlign = 'left';
    ctx.fillText(`${formatNumber(row.outGrams)} g`, barAreaX + barMaxW + 16, ry + 17);
  });

  triggerCanvasDownload(canvas, `Dashboard_DapurStok_${new Date().toISOString().slice(0, 10)}`, format);
}
