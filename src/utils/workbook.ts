import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import type {
  AppStoreState,
  InventoryCategory,
  VegetableItem,
} from '../types/inventory.ts';
import {
  CATEGORY_META,
  INVENTORY_CATEGORIES,
  getFinalStock,
  getStockStatus,
  getTotalGrams,
} from '../types/inventory.ts';

function getStatusLabel(status: ReturnType<typeof getStockStatus>): string {
  if (status === 'kosong') return 'Belum Diisi';
  if (status === 'habis') return 'Stok Habis';
  if (status === 'hampir_habis') return 'Hampir Habis';
  return 'Stok Aman';
}

function getStatusArgb(status: ReturnType<typeof getStockStatus>): string {
  if (status === 'kosong') return 'FF64748B';
  if (status === 'habis') return 'FFB91C1C';
  if (status === 'hampir_habis') return 'FFB45309';
  return 'FF047857';
}

const THIN_GRID_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
};

const HEADER_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'medium', color: { argb: 'FF0F172A' } },
  left: { style: 'thin', color: { argb: 'FF1E293B' } },
  bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
  right: { style: 'thin', color: { argb: 'FF1E293B' } },
};

const TOTAL_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'medium', color: { argb: 'FF94A3B8' } },
  left: { style: 'thin', color: { argb: 'FF94A3B8' } },
  bottom: { style: 'medium', color: { argb: 'FF64748B' } },
  right: { style: 'thin', color: { argb: 'FF94A3B8' } },
};

function addStyledCategoryWorksheet(
  wb: ExcelJS.Workbook,
  items: VegetableItem[],
  category: InventoryCategory,
  stateMeta: { lastUpdated: string; syncRevision: number }
): void {
  const meta = CATEGORY_META[category];
  const ws = wb.addWorksheet(meta.sheetName, {
    views: [{ state: 'frozen', ySplit: 3 }],
  });

  // Column widths & layout matching Master Stok Web (9 Columns: A..I)
  ws.columns = [
    { key: 'no', width: 7 },
    { key: 'name', width: 30 },
    { key: 'unit', width: 13 },
    { key: 'qty', width: 14 },
    { key: 'incoming', width: 16 },
    { key: 'outgoing', width: 16 },
    { key: 'final', width: 16 },
    { key: 'grams', width: 20 },
    { key: 'status', width: 17 },
  ];

  // Row 1: Title Banner (matching web report header + teal top accent bar)
  ws.mergeCells('A1:I1');
  const titleRow = ws.getRow(1);
  titleRow.height = 34;
  const titleCell = ws.getCell('A1');
  titleCell.value = meta.reportTitle;
  titleCell.font = {
    name: 'Plus Jakarta Sans',
    size: 14,
    bold: true,
    color: { argb: 'FF0F172A' },
  };
  titleCell.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  for (let c = 1; c <= 9; c++) {
    const cell = titleRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
    cell.border = {
      top: { style: 'thick', color: { argb: 'FF0F766E' } },
      bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    };
  }

  // Row 2: Metadata Subtitle + Formula Reminder
  ws.mergeCells('A2:F2');
  ws.mergeCells('G2:I2');
  const subRow = ws.getRow(2);
  subRow.height = 22;

  const subLeft = ws.getCell('A2');
  subLeft.value = `Terakhir Diperbarui: ${new Date(stateMeta.lastUpdated).toLocaleString('id-ID')}  •  Total Item: ${items.length} ${meta.label}  •  Revisi #${stateMeta.syncRevision}`;
  subLeft.font = {
    name: 'Plus Jakarta Sans',
    size: 9.5,
    color: { argb: 'FF475569' },
  };
  subLeft.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

  const subRight = ws.getCell('G2');
  subRight.value = 'Rumus: Hasil Akhir = Qty + Masuk - Keluar';
  subRight.font = {
    name: 'JetBrains Mono',
    size: 9,
    color: { argb: 'FF64748B' },
  };
  subRight.alignment = { horizontal: 'right', vertical: 'middle' };

  for (let c = 1; c <= 9; c++) {
    const cell = subRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
    cell.border = {
      bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  }

  // Row 3: Table Column Headers (Dark Slate #0F172A, White Bold Text)
  const headers = [
    'No',
    meta.itemColumnLabel,
    'Satuan',
    'Qty',
    'Barang Masuk',
    'Barang Keluar',
    'Hasil Akhir',
    'Total Gramasi',
    'Status',
  ];
  const headerAlignments: Array<'center' | 'left' | 'right'> = [
    'center',
    'left',
    'center',
    'right',
    'right',
    'right',
    'right',
    'right',
    'center',
  ];

  const headerRow = ws.getRow(3);
  headerRow.height = 30;
  headers.forEach((h, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = h;
    cell.font = {
      name: 'Plus Jakarta Sans',
      size: 10.5,
      bold: true,
      color: { argb: 'FFFFFFFF' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF0F172A' },
    };
    cell.alignment = {
      horizontal: headerAlignments[i],
      vertical: 'middle',
      indent: headerAlignments[i] === 'left' ? 1 : 0,
    };
    cell.border = HEADER_BORDER;
  });

  // Rows 4..N: Item Data Rows matching web table colors, zebra stripes, fonts & alignments
  items.forEach((item, idx) => {
    const excelRowNum = idx + 4;
    const finalStock = getFinalStock(item);
    const totalGrams = getTotalGrams(item);
    const status = getStockStatus(item);
    const statusLabel = getStatusLabel(status);
    const statusArgb = getStatusArgb(status);
    const zebraFill = idx % 2 === 0 ? 'FFFFFFFF' : 'FFF8FAFC';

    const row = ws.getRow(excelRowNum);
    row.height = 25;

    // 1. No
    const cNo = row.getCell(1);
    cNo.value = idx + 1;
    cNo.font = { name: 'JetBrains Mono', size: 10, color: { argb: 'FF64748B' } };
    cNo.alignment = { horizontal: 'center', vertical: 'middle' };
    cNo.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraFill } };
    cNo.border = THIN_GRID_BORDER;

    // 2. Nama Item
    const cName = row.getCell(2);
    cName.value = item.name;
    cName.font = { name: 'Plus Jakarta Sans', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    cName.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
    cName.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraFill } };
    cName.border = THIN_GRID_BORDER;

    // 3. Satuan
    const cUnit = row.getCell(3);
    cUnit.value = item.unit;
    cUnit.font = { name: 'Plus Jakarta Sans', size: 10, color: { argb: 'FF1E293B' } };
    cUnit.alignment = { horizontal: 'center', vertical: 'middle' };
    cUnit.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraFill } };
    cUnit.border = THIN_GRID_BORDER;

    // 4. Qty
    const cQty = row.getCell(4);
    cQty.value = item.qty;
    cQty.numFmt = '#,##0.###';
    cQty.font = { name: 'JetBrains Mono', size: 10, color: { argb: 'FF0F172A' } };
    cQty.alignment = { horizontal: 'right', vertical: 'middle' };
    cQty.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraFill } };
    cQty.border = THIN_GRID_BORDER;

    // 5. Barang Masuk (soft emerald tint matching web bg-emerald-50/40)
    const cIn = row.getCell(5);
    cIn.value = item.incoming;
    cIn.numFmt = '#,##0.###';
    cIn.font = { name: 'JetBrains Mono', size: 10, color: { argb: 'FF064E3B' } };
    cIn.alignment = { horizontal: 'right', vertical: 'middle' };
    cIn.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFDF5' } };
    cIn.border = THIN_GRID_BORDER;

    // 6. Barang Keluar (soft amber tint matching web bg-amber-50/40)
    const cOut = row.getCell(6);
    cOut.value = item.outgoing;
    cOut.numFmt = '#,##0.###';
    cOut.font = { name: 'JetBrains Mono', size: 10, color: { argb: 'FF78350F' } };
    cOut.alignment = { horizontal: 'right', vertical: 'middle' };
    cOut.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFBEB' } };
    cOut.border = THIN_GRID_BORDER;

    // 7. Hasil Akhir (live Excel formula =D4+E4-F4)
    const cFinal = row.getCell(7);
    cFinal.value = { formula: `D${excelRowNum}+E${excelRowNum}-F${excelRowNum}`, result: finalStock };
    cFinal.numFmt = '#,##0.###';
    cFinal.font = { name: 'JetBrains Mono', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    cFinal.alignment = { horizontal: 'right', vertical: 'middle' };
    cFinal.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraFill } };
    cFinal.border = THIN_GRID_BORDER;

    // 8. Total Gramasi (live formula =MAX(0,G4)*gramPerUnit formatted with " g")
    const cGrams = row.getCell(8);
    cGrams.value = { formula: `MAX(0,G${excelRowNum})*${item.gramPerUnit}`, result: totalGrams };
    cGrams.numFmt = '#,##0" g"';
    cGrams.font = { name: 'JetBrains Mono', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    cGrams.alignment = { horizontal: 'right', vertical: 'middle' };
    cGrams.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraFill } };
    cGrams.border = THIN_GRID_BORDER;

    // 9. Status (matching web status colors & bold label)
    const cStatus = row.getCell(9);
    cStatus.value = statusLabel;
    cStatus.font = {
      name: 'Plus Jakarta Sans',
      size: 10,
      bold: status !== 'kosong',
      color: { argb: statusArgb },
    };
    cStatus.alignment = { horizontal: 'center', vertical: 'middle' };
    cStatus.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraFill } };
    cStatus.border = THIN_GRID_BORDER;
  });

  // Footer Row: TOTAL (Sky Blue #E0F2FE matching Web bg-sky-50)
  const totalRowNum = items.length + 4;
  const lastDataRow = items.length + 3;
  const totalRow = ws.getRow(totalRowNum);
  totalRow.height = 28;

  const sumQty = items.reduce((s, v) => s + v.qty, 0);
  const sumIn = items.reduce((s, v) => s + v.incoming, 0);
  const sumOut = items.reduce((s, v) => s + v.outgoing, 0);
  const sumFinal = items.reduce((s, v) => s + getFinalStock(v), 0);
  const sumGrams = items.reduce((s, v) => s + getTotalGrams(v), 0);

  for (let c = 1; c <= 9; c++) {
    const cell = totalRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE0F2FE' } };
    cell.border = TOTAL_BORDER;
  }

  totalRow.getCell(2).value = 'TOTAL';
  totalRow.getCell(2).font = {
    name: 'Plus Jakarta Sans',
    size: 10.5,
    bold: true,
    color: { argb: 'FF0F172A' },
  };
  totalRow.getCell(2).alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

  totalRow.getCell(3).value = '-';
  totalRow.getCell(3).font = { name: 'Plus Jakarta Sans', size: 10, color: { argb: 'FF64748B' } };
  totalRow.getCell(3).alignment = { horizontal: 'center', vertical: 'middle' };

  if (items.length > 0) {
    const fQty = totalRow.getCell(4);
    fQty.value = { formula: `SUM(D4:D${lastDataRow})`, result: sumQty };
    fQty.numFmt = '#,##0.###';
    fQty.font = { name: 'JetBrains Mono', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    fQty.alignment = { horizontal: 'right', vertical: 'middle' };

    const fIn = totalRow.getCell(5);
    fIn.value = { formula: `SUM(E4:E${lastDataRow})`, result: sumIn };
    fIn.numFmt = '#,##0.###';
    fIn.font = { name: 'JetBrains Mono', size: 10.5, bold: true, color: { argb: 'FF065F46' } };
    fIn.alignment = { horizontal: 'right', vertical: 'middle' };

    const fOut = totalRow.getCell(6);
    fOut.value = { formula: `SUM(F4:F${lastDataRow})`, result: sumOut };
    fOut.numFmt = '#,##0.###';
    fOut.font = { name: 'JetBrains Mono', size: 10.5, bold: true, color: { argb: 'FF92400E' } };
    fOut.alignment = { horizontal: 'right', vertical: 'middle' };

    const fFinal = totalRow.getCell(7);
    fFinal.value = { formula: `SUM(G4:G${lastDataRow})`, result: sumFinal };
    fFinal.numFmt = '#,##0.###';
    fFinal.font = { name: 'JetBrains Mono', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    fFinal.alignment = { horizontal: 'right', vertical: 'middle' };

    const fGrams = totalRow.getCell(8);
    fGrams.value = { formula: `SUM(H4:H${lastDataRow})`, result: sumGrams };
    fGrams.numFmt = '#,##0" g"';
    fGrams.font = { name: 'JetBrains Mono', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    fGrams.alignment = { horizontal: 'right', vertical: 'middle' };
  }

  const fCount = totalRow.getCell(9);
  fCount.value = `${items.length} Item`;
  fCount.font = { name: 'Plus Jakarta Sans', size: 10, bold: true, color: { argb: 'FF334155' } };
  fCount.alignment = { horizontal: 'center', vertical: 'middle' };
}

function addStyledPrepWorksheet(wb: ExcelJS.Workbook, state: AppStoreState): void {
  const ws = wb.addWorksheet('Form Prep');
  ws.columns = [
    { width: 10 },
    { width: 38 },
    { width: 18 },
    { width: 18 },
  ];

  // Top Banner matching Image 2
  ws.mergeCells('A1:D1');
  const r1 = ws.getRow(1);
  r1.height = 30;
  const c1 = ws.getCell('A1');
  c1.value = 'FORM PREP PRODUKSI & PEMAKAIAN BAHAN';
  c1.font = { name: 'Plus Jakarta Sans', size: 12, bold: true, color: { argb: 'FF0F172A' } };
  c1.alignment = { horizontal: 'center', vertical: 'middle' };
  for (let c = 1; c <= 4; c++) {
    r1.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    r1.getCell(c).border = {
      top: { style: 'thin', color: { argb: 'FF475569' } },
      left: { style: 'thin', color: { argb: 'FF475569' } },
      bottom: { style: 'thin', color: { argb: 'FF475569' } },
      right: { style: 'thin', color: { argb: 'FF475569' } },
    };
  }

  if (state.prepRecords.length === 0) {
    ws.getCell('A3').value = 'Belum ada data prep yang disimpan.';
    ws.getCell('A3').font = { name: 'Plus Jakarta Sans', size: 10, color: { argb: 'FF64748B' } };
    return;
  }

  let cursor = 3;
  state.prepRecords.forEach((prep) => {
    const metaPairs: Array<[string, string]> = [
      ['Divisi', prep.divisi || '-'],
      ['Tanggal', prep.tanggal || '-'],
      ['Nama Menu', prep.namaMenu || '-'],
      ['Nama', prep.nama || '-'],
    ];
    metaPairs.forEach(([k, v]) => {
      const mr = ws.getRow(cursor++);
      mr.height = 20;
      mr.getCell(1).value = k;
      mr.getCell(1).font = { name: 'Plus Jakarta Sans', size: 10, bold: true, color: { argb: 'FF1E293B' } };
      mr.getCell(2).value = `: ${v}`;
      mr.getCell(2).font = { name: 'Plus Jakarta Sans', size: 10, color: { argb: 'FF0F172A' } };
    });

    // Header row matching Image 2
    const hr = ws.getRow(cursor++);
    hr.height = 24;
    ['No.', 'Nama Bahan', 'Qty', 'Unit'].forEach((label, idx) => {
      const cell = hr.getCell(idx + 1);
      cell.value = label;
      cell.font = { name: 'Plus Jakarta Sans', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFCBD5E1' } };
      cell.alignment = { horizontal: idx === 1 ? 'left' : 'center', vertical: 'middle' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF475569' } },
        left: { style: 'thin', color: { argb: 'FF475569' } },
        bottom: { style: 'thin', color: { argb: 'FF475569' } },
        right: { style: 'thin', color: { argb: 'FF475569' } },
      };
    });

    const rowCount = Math.max(20, prep.rows.length);
    for (let i = 0; i < rowCount; i++) {
      const r = prep.rows[i];
      const dr = ws.getRow(cursor++);
      dr.height = 21;
      const zebra = i % 2 === 0 ? 'FFFFFFFF' : 'FFF8FAFC';

      const cNo = dr.getCell(1);
      cNo.value = i + 1;
      cNo.alignment = { horizontal: 'center', vertical: 'middle' };
      cNo.font = { name: 'JetBrains Mono', size: 9.5, color: { argb: 'FF334155' } };

      const cMat = dr.getCell(2);
      cMat.value = r?.materialName || '';
      cMat.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
      cMat.font = { name: 'Plus Jakarta Sans', size: 10, color: { argb: 'FF0F172A' } };

      const cQty = dr.getCell(3);
      cQty.value = r && r.qty !== '' ? Number(r.qty) : '';
      cQty.alignment = { horizontal: 'center', vertical: 'middle' };
      cQty.font = { name: 'JetBrains Mono', size: 10, color: { argb: 'FF0F172A' } };

      const cUnit = dr.getCell(4);
      cUnit.value = r?.unit || '';
      cUnit.alignment = { horizontal: 'center', vertical: 'middle' };
      cUnit.font = { name: 'Plus Jakarta Sans', size: 10, color: { argb: 'FF0F172A' } };

      for (let c = 1; c <= 4; c++) {
        dr.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebra } };
        dr.getCell(c).border = {
          top: { style: 'thin', color: { argb: 'FF64748B' } },
          left: { style: 'thin', color: { argb: 'FF64748B' } },
          bottom: { style: 'thin', color: { argb: 'FF64748B' } },
          right: { style: 'thin', color: { argb: 'FF64748B' } },
        };
      }
    }

    const summaryRows: Array<[string, string]> = [
      ['Total hasil akhir (gramasi total)', `${prep.totalFinalGrams} gram`],
      ['Total pack', `${prep.totalPack} pack`],
      ['Gramasi per pack', `${prep.gramsPerPack} gram/pack`],
    ];
    summaryRows.forEach(([label, val]) => {
      const sr = ws.getRow(cursor);
      sr.height = 22;
      ws.mergeCells(cursor, 3, cursor, 4);
      sr.getCell(2).value = label;
      sr.getCell(2).font = { name: 'Plus Jakarta Sans', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      sr.getCell(2).alignment = { horizontal: 'center', vertical: 'middle' };
      sr.getCell(3).value = val;
      sr.getCell(3).font = { name: 'JetBrains Mono', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      sr.getCell(3).alignment = { horizontal: 'center', vertical: 'middle' };

      for (let c = 1; c <= 4; c++) {
        sr.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
        sr.getCell(c).border = {
          top: { style: 'thin', color: { argb: 'FF475569' } },
          left: { style: 'thin', color: { argb: 'FF475569' } },
          bottom: { style: 'thin', color: { argb: 'FF475569' } },
          right: { style: 'thin', color: { argb: 'FF475569' } },
        };
      }
      cursor++;
    });

    const noteRow = ws.getRow(cursor++);
    noteRow.height = 22;
    noteRow.getCell(1).value = 'Note :';
    noteRow.getCell(1).font = { name: 'Plus Jakarta Sans', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    noteRow.getCell(2).value = prep.note || '-';
    noteRow.getCell(2).font = { name: 'Plus Jakarta Sans', size: 10, color: { argb: 'FF334155' } };

    cursor += 2;
  });
}

function addStyledShoppingWorksheet(wb: ExcelJS.Workbook, state: AppStoreState): void {
  const ws = wb.addWorksheet('Riwayat Belanja', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });

  ws.columns = [
    { width: 14 },
    { width: 24 },
    { width: 24 },
    { width: 11 },
    { width: 11 },
    { width: 18 },
    { width: 18 },
    { width: 13 },
    { width: 28 },
  ];

  ws.mergeCells('A1:I1');
  const r1 = ws.getRow(1);
  r1.height = 32;
  const c1 = ws.getCell('A1');
  c1.value = 'RIWAYAT BELANJA & PENGELUARAN BULANAN';
  c1.font = { name: 'Plus Jakarta Sans', size: 13.5, bold: true, color: { argb: 'FF0F172A' } };
  c1.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  for (let c = 1; c <= 9; c++) {
    r1.getCell(c).border = {
      top: { style: 'thick', color: { argb: 'FF0F766E' } },
      bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    };
  }

  const headers = [
    'Tanggal',
    'Supplier / Toko',
    'Nama Bahan',
    'Qty',
    'Satuan',
    'Harga Satuan',
    'Total Harga',
    'Masuk Stok',
    'Catatan',
  ];
  const aligns: Array<'center' | 'left' | 'right'> = [
    'center',
    'left',
    'left',
    'right',
    'center',
    'right',
    'right',
    'center',
    'left',
  ];
  const hr = ws.getRow(3);
  hr.height = 28;
  headers.forEach((h, i) => {
    const cell = hr.getCell(i + 1);
    cell.value = h;
    cell.font = { name: 'Plus Jakarta Sans', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
    cell.alignment = { horizontal: aligns[i], vertical: 'middle' };
    cell.border = HEADER_BORDER;
  });

  state.shoppingHistory.forEach((rec, idx) => {
    const dr = ws.getRow(idx + 4);
    dr.height = 24;
    const zebra = idx % 2 === 0 ? 'FFFFFFFF' : 'FFF8FAFC';

    dr.getCell(1).value = rec.date;
    dr.getCell(1).font = { name: 'JetBrains Mono', size: 9.5, color: { argb: 'FF475569' } };
    dr.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };

    dr.getCell(2).value = rec.supplier;
    dr.getCell(2).font = { name: 'Plus Jakarta Sans', size: 10, color: { argb: 'FF1E293B' } };
    dr.getCell(2).alignment = { horizontal: 'left', vertical: 'middle' };

    dr.getCell(3).value = rec.itemName;
    dr.getCell(3).font = { name: 'Plus Jakarta Sans', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    dr.getCell(3).alignment = { horizontal: 'left', vertical: 'middle' };

    dr.getCell(4).value = rec.qty;
    dr.getCell(4).numFmt = '#,##0.###';
    dr.getCell(4).font = { name: 'JetBrains Mono', size: 10, color: { argb: 'FF0F172A' } };
    dr.getCell(4).alignment = { horizontal: 'right', vertical: 'middle' };

    dr.getCell(5).value = rec.unit;
    dr.getCell(5).font = { name: 'Plus Jakarta Sans', size: 10, color: { argb: 'FF334155' } };
    dr.getCell(5).alignment = { horizontal: 'center', vertical: 'middle' };

    dr.getCell(6).value = rec.unitPrice;
    dr.getCell(6).numFmt = '"Rp "#,##0';
    dr.getCell(6).font = { name: 'JetBrains Mono', size: 10, color: { argb: 'FF475569' } };
    dr.getCell(6).alignment = { horizontal: 'right', vertical: 'middle' };

    dr.getCell(7).value = rec.totalPrice;
    dr.getCell(7).numFmt = '"Rp "#,##0';
    dr.getCell(7).font = { name: 'JetBrains Mono', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    dr.getCell(7).alignment = { horizontal: 'right', vertical: 'middle' };

    dr.getCell(8).value = rec.addedToStock ? 'Masuk Stok' : 'Non-Stok';
    dr.getCell(8).font = {
      name: 'Plus Jakarta Sans',
      size: 9.5,
      bold: rec.addedToStock,
      color: { argb: rec.addedToStock ? 'FF047857' : 'FF64748B' },
    };
    dr.getCell(8).alignment = { horizontal: 'center', vertical: 'middle' };

    dr.getCell(9).value = rec.notes;
    dr.getCell(9).font = { name: 'Plus Jakarta Sans', size: 9.5, color: { argb: 'FF475569' } };
    dr.getCell(9).alignment = { horizontal: 'left', vertical: 'middle' };

    for (let c = 1; c <= 9; c++) {
      dr.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebra } };
      dr.getCell(c).border = THIN_GRID_BORDER;
    }
  });

  if (state.shoppingHistory.length > 0) {
    const totalRowNum = state.shoppingHistory.length + 4;
    const lastRow = state.shoppingHistory.length + 3;
    const tr = ws.getRow(totalRowNum);
    tr.height = 26;
    const totalSpent = state.shoppingHistory.reduce((s, r) => s + r.totalPrice, 0);

    for (let c = 1; c <= 9; c++) {
      tr.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE0F2FE' } };
      tr.getCell(c).border = TOTAL_BORDER;
    }

    tr.getCell(3).value = 'TOTAL PENGELUARAN';
    tr.getCell(3).font = { name: 'Plus Jakarta Sans', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    tr.getCell(7).value = { formula: `SUM(G4:G${lastRow})`, result: totalSpent };
    tr.getCell(7).numFmt = '"Rp "#,##0';
    tr.getCell(7).font = { name: 'JetBrains Mono', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    tr.getCell(7).alignment = { horizontal: 'right', vertical: 'middle' };
  }
}

function addStyledLogsWorksheet(wb: ExcelJS.Workbook, state: AppStoreState): void {
  const ws = wb.addWorksheet('Log Penggunaan', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });

  ws.columns = [
    { width: 13 },
    { width: 12 },
    { width: 13 },
    { width: 16 },
    { width: 24 },
    { width: 11 },
    { width: 10 },
    { width: 15 },
    { width: 34 },
  ];

  ws.mergeCells('A1:I1');
  const r1 = ws.getRow(1);
  r1.height = 30;
  ws.getCell('A1').value = 'LOG AKTIVITAS PENGGUNAAN BAHAN';
  ws.getCell('A1').font = { name: 'Plus Jakarta Sans', size: 13, bold: true, color: { argb: 'FF0F172A' } };
  ws.getCell('A1').alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };

  const headers = ['Tanggal', 'Waktu', 'Jenis', 'Kategori', 'Nama Bahan', 'Jumlah', 'Satuan', 'Gramasi (g)', 'Keterangan'];
  const hr = ws.getRow(3);
  hr.height = 26;
  headers.forEach((h, i) => {
    const cell = hr.getCell(i + 1);
    cell.value = h;
    cell.font = { name: 'Plus Jakarta Sans', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = HEADER_BORDER;
  });

  state.usageLogs.forEach((log, idx) => {
    const dr = ws.getRow(idx + 4);
    dr.height = 22;
    const zebra = idx % 2 === 0 ? 'FFFFFFFF' : 'FFF8FAFC';

    dr.getCell(1).value = log.date;
    dr.getCell(2).value = new Date(log.timestamp).toLocaleTimeString('id-ID');
    dr.getCell(3).value = log.type;
    dr.getCell(4).value = log.category ? CATEGORY_META[log.category].label : '-';
    dr.getCell(5).value = log.vegetableName;
    dr.getCell(6).value = log.deltaQty;
    dr.getCell(6).numFmt = '#,##0.###';
    dr.getCell(7).value = log.unit;
    dr.getCell(8).value = log.grams;
    dr.getCell(8).numFmt = '#,##0" g"';
    dr.getCell(9).value = log.sourceLabel;

    for (let c = 1; c <= 9; c++) {
      dr.getCell(c).font = { name: 'Plus Jakarta Sans', size: 9.5, color: { argb: 'FF1E293B' } };
      dr.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebra } };
      dr.getCell(c).border = THIN_GRID_BORDER;
    }
  });
}

// Legacy SheetJS fallback ONLY when user specifically requests old .xls binary format
function buildLegacyXlsUint8Array(
  state: AppStoreState,
  onlyCategory?: InventoryCategory
): Uint8Array {
  const wb = XLSX.utils.book_new();
  const cats = onlyCategory ? [onlyCategory] : INVENTORY_CATEGORIES;

  cats.forEach((cat) => {
    const meta = CATEGORY_META[cat];
    const items = state.vegetables.filter((v) => v.category === cat);
    const rows: Array<Array<string | number>> = [
      [meta.reportTitle],
      [],
      ['No', meta.itemColumnLabel, 'Satuan', 'Qty', 'Barang Masuk', 'Barang Keluar', 'Hasil Akhir', 'Total Gramasi', 'Status'],
    ];
    items.forEach((item, idx) => {
      rows.push([
        idx + 1,
        item.name,
        item.unit,
        item.qty,
        item.incoming,
        item.outgoing,
        getFinalStock(item),
        getTotalGrams(item),
        getStatusLabel(getStockStatus(item)),
      ]);
    });
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, meta.sheetName);
  });

  const out = XLSX.write(wb, { type: 'array', bookType: 'xls', compression: true });
  return new Uint8Array(out);
}

export async function buildWorkbookUint8Array(
  state: AppStoreState,
  bookType: 'xlsx' | 'xls' = 'xlsx'
): Promise<Uint8Array> {
  if (bookType === 'xls') {
    return buildLegacyXlsUint8Array(state);
  }

  const wb = new ExcelJS.Workbook();
  wb.creator = 'DapurStok';
  wb.created = new Date();

  INVENTORY_CATEGORIES.forEach((cat) => {
    const catItems = state.vegetables.filter((v) => v.category === cat);
    addStyledCategoryWorksheet(wb, catItems, cat, {
      lastUpdated: state.lastUpdated,
      syncRevision: state.syncRevision,
    });
  });

  addStyledPrepWorksheet(wb, state);
  addStyledShoppingWorksheet(wb, state);
  addStyledLogsWorksheet(wb, state);

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer);
}

export async function buildCategoryWorkbookUint8Array(
  state: AppStoreState,
  category: InventoryCategory,
  bookType: 'xlsx' | 'xls' = 'xlsx'
): Promise<Uint8Array> {
  if (bookType === 'xls') {
    return buildLegacyXlsUint8Array(state, category);
  }

  const wb = new ExcelJS.Workbook();
  wb.creator = 'DapurStok';
  wb.created = new Date();

  const catItems = state.vegetables.filter((v) => v.category === category);
  addStyledCategoryWorksheet(wb, catItems, category, {
    lastUpdated: state.lastUpdated,
    syncRevision: state.syncRevision,
  });

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer);
}
