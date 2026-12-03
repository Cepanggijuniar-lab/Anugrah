import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import type {
  AppStoreState,
  InventoryCategory,
  PrepRecord,
  VegetableItem,
} from '../types/inventory.ts';
import {
  CATEGORY_META,
  INVENTORY_CATEGORIES,
  formatNumber,
  formatRupiah,
  getFinalStock,
  getStockStatus,
  getTotalGrams,
} from '../types/inventory.ts';

import { downloadBytesUniversal } from './universalDownload.ts';

function savePdfUniversal(doc: jsPDF, filename: string): void {
  const arrayBuf = doc.output('arraybuffer');
  void downloadBytesUniversal(new Uint8Array(arrayBuf), filename, 'application/pdf');
}

function getStatusText(item: VegetableItem): string {
  const s = getStockStatus(item);
  if (s === 'kosong') return 'Belum Diisi';
  if (s === 'habis') return 'Stok Habis';
  if (s === 'hampir_habis') return 'Hampir Habis';
  return 'Aman';
}

export function exportStockPDF(
  items: VegetableItem[],
  category: InventoryCategory = 'sayuran'
): void {
  const meta = CATEGORY_META[category];
  const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
  const pageWidth = doc.internal.pageSize.getWidth();

  doc.setFillColor(15, 23, 42);
  doc.rect(0, 0, pageWidth, 24, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFontSize(15);
  doc.setFont('helvetica', 'bold');
  doc.text(meta.reportTitle, 14, 11);

  doc.setFontSize(9.5);
  doc.setFont('helvetica', 'normal');
  doc.text(
    `Tanggal Cetak: ${new Date().toLocaleString('id-ID')}  |  Total Item: ${items.length}`,
    14,
    18
  );

  const body = items.map((item, idx) => [
    String(idx + 1),
    item.name,
    item.unit,
    formatNumber(item.qty),
    formatNumber(item.incoming),
    formatNumber(item.outgoing),
    formatNumber(getFinalStock(item)),
    `${formatNumber(getTotalGrams(item))} g`,
    getStatusText(item),
  ]);

  const sumQty = items.reduce((s, v) => s + v.qty, 0);
  const sumIn = items.reduce((s, v) => s + v.incoming, 0);
  const sumOut = items.reduce((s, v) => s + v.outgoing, 0);
  const sumFinal = items.reduce((s, v) => s + getFinalStock(v), 0);
  const sumGrams = items.reduce((s, v) => s + getTotalGrams(v), 0);

  autoTable(doc, {
    startY: 30,
    head: [
      [
        'No',
        meta.itemColumnLabel,
        'Satuan',
        'Qty',
        'Barang Masuk',
        'Barang Keluar',
        'Hasil Akhir',
        'Total Gramasi',
        'Status',
      ],
    ],
    body,
    foot: [
      [
        '',
        'TOTAL',
        '',
        formatNumber(sumQty),
        formatNumber(sumIn),
        formatNumber(sumOut),
        formatNumber(sumFinal),
        `${formatNumber(sumGrams)} g`,
        `${(sumGrams / 1000).toFixed(2)} Kg`,
      ],
    ],
    theme: 'grid',
    headStyles: { fillColor: [15, 118, 110], textColor: 255, fontStyle: 'bold', halign: 'center' },
    footStyles: { fillColor: [224, 242, 254], textColor: [15, 23, 42], fontStyle: 'bold' },
    styles: { fontSize: 9, cellPadding: 2.5 },
    columnStyles: {
      0: { halign: 'center', cellWidth: 12 },
      1: { halign: 'left', cellWidth: 52 },
      2: { halign: 'center', cellWidth: 22 },
      3: { halign: 'right' },
      4: { halign: 'right' },
      5: { halign: 'right' },
      6: { halign: 'right', fontStyle: 'bold' },
      7: { halign: 'right', fontStyle: 'bold' },
      8: { halign: 'center', cellWidth: 28 },
    },
  });

  savePdfUniversal(doc, `Laporan_Stok_${meta.fileSlug}_${new Date().toISOString().slice(0, 10)}.pdf`);
}

export function exportPrepPDF(prep: PrepRecord): void {
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const pageWidth = doc.internal.pageSize.getWidth();

  doc.setFillColor(226, 232, 240);
  doc.rect(14, 14, pageWidth - 28, 14, 'FD');
  doc.setTextColor(15, 23, 42);
  doc.setFontSize(13);
  doc.setFont('helvetica', 'bold');
  doc.text('FORM PREP PRODUKSI DAPUR', pageWidth / 2, 23, { align: 'center' });

  doc.setFontSize(10);
  const metaRows = [
    ['Divisi', ':', prep.divisi || '-'],
    ['Tanggal', ':', prep.tanggal || '-'],
    ['Nama Menu', ':', prep.namaMenu || '-'],
    ['Nama', ':', prep.nama || '-'],
  ];
  let y = 36;
  metaRows.forEach(([k, sep, v]) => {
    doc.setFont('helvetica', 'bold');
    doc.text(k, 32, y);
    doc.text(sep, 64, y);
    doc.setFont('helvetica', 'normal');
    doc.text(v, 68, y);
    y += 6.5;
  });

  const rowsCount = Math.max(20, prep.rows.length);
  const body = Array.from({ length: rowsCount }, (_, idx) => {
    const r = prep.rows[idx];
    return [
      String(idx + 1),
      r?.materialName || '',
      r?.qty !== undefined && r?.qty !== '' ? formatNumber(Number(r.qty)) : '',
      r?.unit || '',
    ];
  });

  autoTable(doc, {
    startY: 64,
    head: [['No.', 'Nama Bahan', 'Qty', 'Unit']],
    body,
    foot: [
      ['', 'Total hasil akhir (gramasi total)', `${formatNumber(prep.totalFinalGrams)} gram`, ''],
      ['', 'Total pack', `${formatNumber(prep.totalPack)} pack`, ''],
      ['', 'Gramasi per pack', `${formatNumber(prep.gramsPerPack)} gram/pack`, ''],
    ],
    theme: 'grid',
    headStyles: { fillColor: [203, 213, 225], textColor: [15, 23, 42], fontStyle: 'bold', halign: 'center' },
    footStyles: { fillColor: [226, 232, 240], textColor: [15, 23, 42], fontStyle: 'bold' },
    styles: { fontSize: 9, cellPadding: 2.2, lineColor: [100, 116, 139], lineWidth: 0.25 },
    columnStyles: {
      0: { halign: 'center', cellWidth: 18 },
      1: { halign: 'left', cellWidth: 88 },
      2: { halign: 'center', cellWidth: 38 },
      3: { halign: 'center', cellWidth: 38 },
    },
  });

  const finalY = (doc as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? 250;
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.text(`Note : ${prep.note || '-'}`, 24, Math.min(282, finalY + 10));

  const safeMenu = (prep.namaMenu || 'Prep').replace(/[^a-zA-Z0-9_-]+/g, '_');
  savePdfUniversal(doc, `Form_Prep_${safeMenu}_${prep.tanggal || 'hari_ini'}.pdf`);
}

function drawHalfA4PrepForm(
  doc: jsPDF,
  prep: PrepRecord,
  offsetX: number,
  halfWidth: number
): void {
  // Top grey title box matching "FORM PREPAREAN DAPUR"
  doc.setFillColor(212, 215, 221);
  doc.setDrawColor(30, 41, 59);
  doc.setLineWidth(0.3);
  doc.rect(offsetX, 8, halfWidth, 8.5, 'FD');
  doc.setTextColor(15, 23, 42);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.text('FORM PREPAREAN DAPUR', offsetX + halfWidth / 2, 13.6, { align: 'center' });

  // 4 metadata lines matching aligned colons in reference image
  const metaRows: Array<[string, string]> = [
    ['Divisi', prep.divisi || ''],
    ['Tanggal', prep.tanggal || ''],
    ['Nama Menu', prep.namaMenu || '-'],
    ['Nama', prep.nama || ''],
  ];
  doc.setFontSize(8.2);
  let y = 21.5;
  metaRows.forEach(([label, val]) => {
    doc.setFont('helvetica', 'normal');
    doc.text(label, offsetX + 18, y);
    doc.text(':', offsetX + 44, y);
    doc.setFont('helvetica', 'bold');
    doc.text(val, offsetX + 47, y);
    y += 4.6;
  });

  const rowsCount = Math.max(20, prep.rows.length);
  const body = Array.from({ length: rowsCount }, (_, idx) => {
    const r = prep.rows[idx];
    return [
      String(idx + 1),
      r?.materialName || '',
      r?.qty !== undefined && r?.qty !== '' ? formatNumber(Number(r.qty)) : '',
      r?.unit || '',
    ];
  });

  const cNo = 13;
  const cUnit = 26;
  const cQty = 26;
  const cName = halfWidth - cNo - cQty - cUnit;

  autoTable(doc, {
    startY: 40,
    margin: { left: offsetX, right: doc.internal.pageSize.getWidth() - (offsetX + halfWidth) },
    tableWidth: halfWidth,
    head: [['No.', 'Nama Bahan', 'Qty', 'Unit']],
    body,
    foot: [
      [
        '',
        'Total hasil akhir (gramasi total)',
        {
          content: prep.totalFinalGrams > 0 ? `${formatNumber(prep.totalFinalGrams)} gram` : '',
          colSpan: 2,
          styles: { halign: 'center' },
        },
      ],
      [
        '',
        'Total pack',
        {
          content: prep.totalPack > 0 && prep.totalFinalGrams > 0 ? `${formatNumber(prep.totalPack)} pack` : '',
          colSpan: 2,
          styles: { halign: 'center' },
        },
      ],
      [
        '',
        'Gramasi per pack',
        {
          content: prep.gramsPerPack > 0 ? `${formatNumber(prep.gramsPerPack)} gram/pack` : '',
          colSpan: 2,
          styles: { halign: 'center' },
        },
      ],
    ],
    theme: 'grid',
    headStyles: {
      fillColor: [212, 215, 221],
      textColor: [15, 23, 42],
      fontStyle: 'bold',
      halign: 'center',
      lineColor: [30, 41, 59],
      lineWidth: 0.25,
    },
    footStyles: {
      fillColor: [212, 215, 221],
      textColor: [15, 23, 42],
      fontStyle: 'bold',
      halign: 'center',
      lineColor: [30, 41, 59],
      lineWidth: 0.25,
    },
    styles: {
      fontSize: 7.6,
      cellPadding: 1.25,
      lineColor: [30, 41, 59],
      lineWidth: 0.22,
      textColor: [15, 23, 42],
      fillColor: [255, 255, 255],
    },
    columnStyles: {
      0: { halign: 'center', cellWidth: cNo },
      1: { halign: 'left', cellWidth: cName },
      2: { halign: 'center', cellWidth: cQty },
      3: { halign: 'center', cellWidth: cUnit },
    },
  });

  const tableBottom =
    (doc as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? 182;
  const noteY = Math.min(194, tableBottom + 6.5);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.2);
  doc.setTextColor(15, 23, 42);
  doc.text('Note :', offsetX + 18, noteY);

  doc.setDrawColor(30, 41, 59);
  doc.setLineWidth(0.25);
  const lineStart = offsetX + 29;
  const lineEnd = offsetX + 84;
  doc.line(lineStart, noteY + 0.6, lineEnd, noteY + 0.6);
  doc.line(offsetX + 18, noteY + 5.6, lineEnd, noteY + 5.6);

  if (prep.note) {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.8);
    doc.text(prep.note.slice(0, 60), lineStart + 1, noteY - 0.5);
  }
}

export function exportPrepPrint2UpPDF(
  leftPrep: PrepRecord,
  rightPrep?: PrepRecord
): void {
  const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
  const pageWidth = doc.internal.pageSize.getWidth(); // 297mm
  const marginX = 9;
  const centerGap = 13;
  const halfWidth = (pageWidth - marginX * 2 - centerGap) / 2; // ~133mm each

  drawHalfA4PrepForm(doc, leftPrep, marginX, halfWidth);
  drawHalfA4PrepForm(doc, rightPrep ?? leftPrep, marginX + halfWidth + centerGap, halfWidth);

  const safeMenu = (leftPrep.namaMenu || 'Prep').replace(/[^a-zA-Z0-9_-]+/g, '_');
  savePdfUniversal(
    doc,
    `Print_Prep_2Up_A4_${safeMenu}_${leftPrep.tanggal || 'hari_ini'}.pdf`
  );
}

export function exportFullReportPDF(state: AppStoreState, monthFilter: string): void {
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const pageWidth = doc.internal.pageSize.getWidth();

  doc.setFillColor(15, 23, 42);
  doc.rect(0, 0, pageWidth, 28, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFontSize(15.5);
  doc.setFont('helvetica', 'bold');
  doc.text('LAPORAN LENGKAP INVENTARIS, PREP & BELANJA DAPUR', 14, 12);
  doc.setFontSize(9.5);
  doc.setFont('helvetica', 'normal');
  doc.text(
    `DapurStok  |  Periode: ${monthFilter === 'all' ? 'Semua Periode' : monthFilter}  |  Dicetak: ${new Date().toLocaleString('id-ID')}`,
    14,
    20
  );

  const totalGrams = state.vegetables.reduce((s, v) => s + getTotalGrams(v), 0);
  const lowCount = state.vegetables.filter((v) => {
    const st = getStockStatus(v);
    return st === 'hampir_habis' || st === 'habis';
  }).length;
  const filteredShop =
    monthFilter === 'all'
      ? state.shoppingHistory
      : state.shoppingHistory.filter((r) => r.date.startsWith(monthFilter));
  const totalSpend = filteredShop.reduce((s, r) => s + r.totalPrice, 0);

  autoTable(doc, {
    startY: 34,
    head: [['Total Item Gudang', 'Total Gramasi Aktif', 'Perlu Restok', 'Total Belanja', 'Total Form Prep']],
    body: [[
      `${state.vegetables.length} Item`,
      `${formatNumber(totalGrams)} g (${(totalGrams / 1000).toFixed(2)} Kg)`,
      `${lowCount} Item`,
      formatRupiah(totalSpend),
      `${state.prepRecords.length} Batch`,
    ]],
    theme: 'grid',
    headStyles: { fillColor: [15, 118, 110], textColor: 255, fontSize: 8.5, halign: 'center' },
    bodyStyles: { fontSize: 9.5, fontStyle: 'bold', halign: 'center' },
  });

  // Render all 4 category tables cleanly
  let cursorY = ((doc as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? 55) + 8;

  INVENTORY_CATEGORIES.forEach((cat, catIdx) => {
    const meta = CATEGORY_META[cat];
    const items = state.vegetables.filter((v) => v.category === cat);
    if (cursorY > 235) {
      doc.addPage();
      cursorY = 18;
    }
    doc.setTextColor(15, 23, 42);
    doc.setFontSize(11);
    doc.setFont('helvetica', 'bold');
    doc.text(`${catIdx + 1}. Tabel Stok ${meta.label}`, 14, cursorY);

    autoTable(doc, {
      startY: cursorY + 3,
      head: [['No', meta.itemColumnLabel, 'Satuan', 'Qty', 'Masuk', 'Keluar', 'Akhir', 'Gramasi', 'Status']],
      body: items.map((v, i) => [
        String(i + 1),
        v.name,
        v.unit,
        formatNumber(v.qty),
        formatNumber(v.incoming),
        formatNumber(v.outgoing),
        formatNumber(getFinalStock(v)),
        `${formatNumber(getTotalGrams(v))} g`,
        getStatusText(v),
      ]),
      theme: 'striped',
      headStyles: { fillColor: [30, 41, 59], textColor: 255, fontSize: 8 },
      styles: { fontSize: 8, cellPadding: 2 },
    });

    cursorY = ((doc as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? cursorY + 40) + 10;
  });

  // Riwayat Belanja Bulanan
  doc.addPage();
  doc.setTextColor(15, 23, 42);
  doc.setFontSize(11.5);
  doc.setFont('helvetica', 'bold');
  doc.text('5. Rekapitulasi Riwayat Belanja Bulanan', 14, 18);

  autoTable(doc, {
    startY: 22,
    head: [['Tanggal', 'Supplier / Toko', 'Nama Bahan', 'Qty', 'Harga Satuan', 'Total Harga']],
    body: filteredShop.map((r) => [
      r.date,
      r.supplier,
      r.itemName,
      `${formatNumber(r.qty)} ${r.unit}`,
      formatRupiah(r.unitPrice),
      formatRupiah(r.totalPrice),
    ]),
    foot: [['', 'TOTAL PENGELUARAN', '', '', '', formatRupiah(totalSpend)]],
    theme: 'grid',
    headStyles: { fillColor: [15, 118, 110], textColor: 255, fontSize: 8.5 },
    footStyles: { fillColor: [224, 242, 254], textColor: [15, 23, 42], fontStyle: 'bold' },
    styles: { fontSize: 8.5, cellPadding: 2.2 },
  });

  // Ringkasan Prep Produksi
  const secPrepY = ((doc as unknown as { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY ?? 60) + 12;
  doc.setTextColor(15, 23, 42);
  doc.setFontSize(11.5);
  doc.setFont('helvetica', 'bold');
  doc.text('6. Ringkasan Batch Prep Dapur', 14, secPrepY);

  autoTable(doc, {
    startY: secPrepY + 4,
    head: [['Tanggal', 'Divisi', 'Nama Menu', 'PIC', 'Gramasi Total', 'Total Pack', 'Gram/Pack']],
    body: state.prepRecords.map((p) => [
      p.tanggal,
      p.divisi,
      p.namaMenu,
      p.nama,
      `${formatNumber(p.totalFinalGrams)} g`,
      `${formatNumber(p.totalPack)} pack`,
      `${formatNumber(p.gramsPerPack)} g`,
    ]),
    theme: 'grid',
    headStyles: { fillColor: [30, 41, 59], textColor: 255, fontSize: 8.5 },
    styles: { fontSize: 8.5, cellPadding: 2.2 },
  });

  savePdfUniversal(doc, `Laporan_Lengkap_DapurStok_${new Date().toISOString().slice(0, 10)}.pdf`);
}
