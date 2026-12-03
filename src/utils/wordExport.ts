import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  Packer,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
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

export const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

function getStatusText(status: ReturnType<typeof getStockStatus>): string {
  if (status === 'kosong') return 'Belum Diisi';
  if (status === 'habis') return 'Stok Habis';
  if (status === 'hampir_habis') return 'Hampir Habis';
  return 'Stok Aman';
}

function getStatusColorHex(status: ReturnType<typeof getStockStatus>): string {
  if (status === 'kosong') return '64748B';
  if (status === 'habis') return 'B91C1C';
  if (status === 'hampir_habis') return 'B45309';
  return '047857';
}

const GRID_BORDERS = {
  top: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
  left: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
  right: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
};

const HEADER_BORDERS = {
  top: { style: BorderStyle.SINGLE, size: 8, color: '0F172A' },
  bottom: { style: BorderStyle.SINGLE, size: 8, color: '0F172A' },
  left: { style: BorderStyle.SINGLE, size: 4, color: '1E293B' },
  right: { style: BorderStyle.SINGLE, size: 4, color: '1E293B' },
};

const TOTAL_BORDERS = {
  top: { style: BorderStyle.SINGLE, size: 8, color: '94A3B8' },
  bottom: { style: BorderStyle.SINGLE, size: 8, color: '64748B' },
  left: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
  right: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
};

function makeCell(
  text: string,
  opts: {
    widthPct?: number;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    bold?: boolean;
    color?: string;
    fill?: string;
    size?: number;
    font?: string;
    borders?: typeof GRID_BORDERS;
    columnSpan?: number;
  } = {}
): TableCell {
  return new TableCell({
    width: opts.widthPct ? { size: opts.widthPct, type: WidthType.PERCENTAGE } : undefined,
    columnSpan: opts.columnSpan,
    shading: opts.fill
      ? { type: ShadingType.CLEAR, color: 'auto', fill: opts.fill }
      : undefined,
    borders: opts.borders ?? GRID_BORDERS,
    margins: { top: 80, bottom: 80, left: 100, right: 100 },
    children: [
      new Paragraph({
        alignment: opts.align ?? AlignmentType.LEFT,
        spacing: { before: 0, after: 0 },
        children: [
          new TextRun({
            text,
            bold: Boolean(opts.bold),
            color: opts.color ?? '0F172A',
            size: opts.size ?? 19,
            font: opts.font ?? 'Calibri',
          }),
        ],
      }),
    ],
  });
}

function buildCategoryStockTable(
  items: VegetableItem[],
  category: InventoryCategory
): Table {
  const meta = CATEGORY_META[category];
  // Column widths sum to 100%
  const colWidths = [5, 25, 9, 9, 11, 11, 10, 11, 9];
  const headers = [
    { label: 'No', align: AlignmentType.CENTER },
    { label: meta.itemColumnLabel, align: AlignmentType.LEFT },
    { label: 'Satuan', align: AlignmentType.CENTER },
    { label: 'Qty', align: AlignmentType.RIGHT },
    { label: 'Barang Masuk', align: AlignmentType.RIGHT },
    { label: 'Barang Keluar', align: AlignmentType.RIGHT },
    { label: 'Hasil Akhir', align: AlignmentType.RIGHT },
    { label: 'Total Gramasi', align: AlignmentType.RIGHT },
    { label: 'Status', align: AlignmentType.CENTER },
  ];

  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map((h, i) =>
      makeCell(h.label, {
        widthPct: colWidths[i],
        align: h.align,
        bold: true,
        color: 'FFFFFF',
        fill: '0F172A',
        size: 18,
        borders: HEADER_BORDERS,
      })
    ),
  });

  const dataRows = items.map((item, idx) => {
    const zebra = idx % 2 === 0 ? 'FFFFFF' : 'F8FAFC';
    const finalStock = getFinalStock(item);
    const totalGrams = getTotalGrams(item);
    const status = getStockStatus(item);

    return new TableRow({
      children: [
        makeCell(String(idx + 1), {
          widthPct: colWidths[0],
          align: AlignmentType.CENTER,
          color: '64748B',
          fill: zebra,
          size: 18,
        }),
        makeCell(item.name, {
          widthPct: colWidths[1],
          align: AlignmentType.LEFT,
          bold: true,
          fill: zebra,
          size: 19,
        }),
        makeCell(item.unit, {
          widthPct: colWidths[2],
          align: AlignmentType.CENTER,
          color: '1E293B',
          fill: zebra,
          size: 18,
        }),
        makeCell(formatNumber(item.qty), {
          widthPct: colWidths[3],
          align: AlignmentType.RIGHT,
          fill: zebra,
          size: 18,
        }),
        makeCell(formatNumber(item.incoming), {
          widthPct: colWidths[4],
          align: AlignmentType.RIGHT,
          color: '064E3B',
          fill: 'ECFDF5',
          size: 18,
        }),
        makeCell(formatNumber(item.outgoing), {
          widthPct: colWidths[5],
          align: AlignmentType.RIGHT,
          color: '78350F',
          fill: 'FFFBEB',
          size: 18,
        }),
        makeCell(formatNumber(finalStock), {
          widthPct: colWidths[6],
          align: AlignmentType.RIGHT,
          bold: true,
          fill: zebra,
          size: 19,
        }),
        makeCell(`${formatNumber(totalGrams)} g`, {
          widthPct: colWidths[7],
          align: AlignmentType.RIGHT,
          bold: true,
          fill: zebra,
          size: 19,
        }),
        makeCell(getStatusText(status), {
          widthPct: colWidths[8],
          align: AlignmentType.CENTER,
          bold: status !== 'kosong',
          color: getStatusColorHex(status),
          fill: zebra,
          size: 17,
        }),
      ],
    });
  });

  const sumQty = items.reduce((s, v) => s + v.qty, 0);
  const sumIn = items.reduce((s, v) => s + v.incoming, 0);
  const sumOut = items.reduce((s, v) => s + v.outgoing, 0);
  const sumFinal = items.reduce((s, v) => s + getFinalStock(v), 0);
  const sumGrams = items.reduce((s, v) => s + getTotalGrams(v), 0);

  const totalRow = new TableRow({
    children: [
      makeCell('', { widthPct: colWidths[0], fill: 'E0F2FE', borders: TOTAL_BORDERS }),
      makeCell('TOTAL', {
        widthPct: colWidths[1],
        bold: true,
        fill: 'E0F2FE',
        borders: TOTAL_BORDERS,
      }),
      makeCell('-', {
        widthPct: colWidths[2],
        align: AlignmentType.CENTER,
        color: '64748B',
        fill: 'E0F2FE',
        borders: TOTAL_BORDERS,
      }),
      makeCell(formatNumber(sumQty), {
        widthPct: colWidths[3],
        align: AlignmentType.RIGHT,
        bold: true,
        fill: 'E0F2FE',
        borders: TOTAL_BORDERS,
      }),
      makeCell(formatNumber(sumIn), {
        widthPct: colWidths[4],
        align: AlignmentType.RIGHT,
        bold: true,
        color: '065F46',
        fill: 'E0F2FE',
        borders: TOTAL_BORDERS,
      }),
      makeCell(formatNumber(sumOut), {
        widthPct: colWidths[5],
        align: AlignmentType.RIGHT,
        bold: true,
        color: '92400E',
        fill: 'E0F2FE',
        borders: TOTAL_BORDERS,
      }),
      makeCell(formatNumber(sumFinal), {
        widthPct: colWidths[6],
        align: AlignmentType.RIGHT,
        bold: true,
        fill: 'E0F2FE',
        borders: TOTAL_BORDERS,
      }),
      makeCell(`${formatNumber(sumGrams)} g`, {
        widthPct: colWidths[7],
        align: AlignmentType.RIGHT,
        bold: true,
        fill: 'E0F2FE',
        borders: TOTAL_BORDERS,
      }),
      makeCell(`${items.length} Item`, {
        widthPct: colWidths[8],
        align: AlignmentType.CENTER,
        bold: true,
        color: '334155',
        fill: 'E0F2FE',
        borders: TOTAL_BORDERS,
      }),
    ],
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [headerRow, ...dataRows, totalRow],
  });
}

function buildPrepTable(prep: PrepRecord): Table {
  const rowCount = Math.max(20, prep.rows.length);
  const header = new TableRow({
    tableHeader: true,
    children: [
      makeCell('No.', { widthPct: 10, align: AlignmentType.CENTER, bold: true, fill: 'CBD5E1' }),
      makeCell('Nama Bahan', { widthPct: 50, align: AlignmentType.LEFT, bold: true, fill: 'CBD5E1' }),
      makeCell('Qty', { widthPct: 20, align: AlignmentType.CENTER, bold: true, fill: 'CBD5E1' }),
      makeCell('Unit', { widthPct: 20, align: AlignmentType.CENTER, bold: true, fill: 'CBD5E1' }),
    ],
  });

  const bodyRows: TableRow[] = [];
  for (let i = 0; i < rowCount; i++) {
    const r = prep.rows[i];
    const zebra = i % 2 === 0 ? 'FFFFFF' : 'F8FAFC';
    bodyRows.push(
      new TableRow({
        children: [
          makeCell(String(i + 1), { widthPct: 10, align: AlignmentType.CENTER, fill: zebra }),
          makeCell(r?.materialName || '', { widthPct: 50, align: AlignmentType.LEFT, fill: zebra }),
          makeCell(
            r && r.qty !== '' ? formatNumber(Number(r.qty)) : '',
            { widthPct: 20, align: AlignmentType.CENTER, fill: zebra }
          ),
          makeCell(r?.unit || '', { widthPct: 20, align: AlignmentType.CENTER, fill: zebra }),
        ],
      })
    );
  }

  const summaryRows = [
    ['Total hasil akhir (gramasi total)', `${formatNumber(prep.totalFinalGrams)} gram`],
    ['Total pack', `${formatNumber(prep.totalPack)} pack`],
    ['Gramasi per pack', `${formatNumber(prep.gramsPerPack)} gram/pack`],
  ].map(
    ([label, value]) =>
      new TableRow({
        children: [
          makeCell('', { widthPct: 10, fill: 'E2E8F0' }),
          makeCell(label, { widthPct: 50, align: AlignmentType.CENTER, bold: true, fill: 'E2E8F0' }),
          makeCell(value, {
            widthPct: 40,
            columnSpan: 2,
            align: AlignmentType.CENTER,
            bold: true,
            fill: 'E2E8F0',
          }),
        ],
      })
  );

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [header, ...bodyRows, ...summaryRows],
  });
}

export async function buildCategoryWordUint8Array(
  state: AppStoreState,
  category: InventoryCategory
): Promise<Uint8Array> {
  const meta = CATEGORY_META[category];
  const items = state.vegetables.filter((v) => v.category === category);

  const doc = new Document({
    creator: 'DapurStok',
    title: meta.reportTitle,
    sections: [
      {
        properties: {
          page: {
            size: { orientation: PageOrientation.LANDSCAPE },
            margin: { top: 650, bottom: 650, left: 650, right: 650 },
          },
        },
        children: [
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            spacing: { after: 80 },
            children: [
              new TextRun({
                text: meta.reportTitle,
                bold: true,
                size: 28,
                color: '0F172A',
              }),
            ],
          }),
          new Paragraph({
            spacing: { after: 200 },
            children: [
              new TextRun({
                text: `Diperbarui: ${new Date(state.lastUpdated).toLocaleString('id-ID')}  •  Total Item: ${items.length} ${meta.label}  •  Rumus: Hasil Akhir = Qty + Masuk - Keluar`,
                size: 18,
                color: '475569',
              }),
            ],
          }),
          buildCategoryStockTable(items, category),
        ],
      },
    ],
  });

  return new Uint8Array(await Packer.toArrayBuffer(doc));
}

export async function buildPrepWordUint8Array(prep: PrepRecord): Promise<Uint8Array> {
  const doc = new Document({
    creator: 'DapurStok',
    title: `Form Prep - ${prep.namaMenu}`,
    sections: [
      {
        properties: {
          page: {
            size: { orientation: PageOrientation.PORTRAIT },
            margin: { top: 700, bottom: 700, left: 750, right: 750 },
          },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 180 },
            children: [
              new TextRun({
                text: 'FORM PREP PRODUKSI & PEMAKAIAN BAHAN',
                bold: true,
                size: 28,
                color: '0F172A',
              }),
            ],
          }),
          new Paragraph({
            spacing: { after: 60 },
            children: [
              new TextRun({ text: 'Divisi      : ', bold: true, size: 20 }),
              new TextRun({ text: prep.divisi || '-', size: 20 }),
            ],
          }),
          new Paragraph({
            spacing: { after: 60 },
            children: [
              new TextRun({ text: 'Tanggal     : ', bold: true, size: 20 }),
              new TextRun({ text: prep.tanggal || '-', size: 20 }),
            ],
          }),
          new Paragraph({
            spacing: { after: 60 },
            children: [
              new TextRun({ text: 'Nama Menu   : ', bold: true, size: 20 }),
              new TextRun({ text: prep.namaMenu || '-', size: 20 }),
            ],
          }),
          new Paragraph({
            spacing: { after: 180 },
            children: [
              new TextRun({ text: 'Nama        : ', bold: true, size: 20 }),
              new TextRun({ text: prep.nama || '-', size: 20 }),
            ],
          }),
          buildPrepTable(prep),
          new Paragraph({
            spacing: { before: 180 },
            children: [
              new TextRun({ text: 'Note : ', bold: true, size: 20 }),
              new TextRun({ text: prep.note || '-', size: 20 }),
            ],
          }),
        ],
      },
    ],
  });

  return new Uint8Array(await Packer.toArrayBuffer(doc));
}

export async function buildMasterWordUint8Array(state: AppStoreState): Promise<Uint8Array> {
  const totalGrams = state.vegetables.reduce((s, v) => s + getTotalGrams(v), 0);
  const totalSpend = state.shoppingHistory.reduce((s, r) => s + r.totalPrice, 0);

  const children: Array<Paragraph | Table> = [
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { after: 80 },
      children: [
        new TextRun({
          text: 'LAPORAN MASTER INVENTARIS, PREP & BELANJA DAPUR (DAPURSTOK)',
          bold: true,
          size: 28,
          color: '0F172A',
        }),
      ],
    }),
    new Paragraph({
      spacing: { after: 200 },
      children: [
        new TextRun({
          text: `Diperbarui: ${new Date(state.lastUpdated).toLocaleString('id-ID')}  •  Total Item: ${state.vegetables.length}  •  Total Gramasi: ${formatNumber(totalGrams)} g  •  Total Belanja: ${formatRupiah(totalSpend)}`,
          size: 18,
          color: '475569',
        }),
      ],
    }),
  ];

  INVENTORY_CATEGORIES.forEach((cat, idx) => {
    const meta = CATEGORY_META[cat];
    const catItems = state.vegetables.filter((v) => v.category === cat);
    children.push(
      new Paragraph({
        spacing: { before: idx === 0 ? 60 : 280, after: 100 },
        children: [
          new TextRun({
            text: `${idx + 1}. ${meta.reportTitle} (${catItems.length} item)`,
            bold: true,
            size: 23,
            color: '0F766E',
          }),
        ],
      })
    );
    children.push(buildCategoryStockTable(catItems, cat));
  });

  // Riwayat Belanja section
  children.push(
    new Paragraph({
      spacing: { before: 300, after: 100 },
      children: [
        new TextRun({
          text: `5. RIWAYAT BELANJA & PENGELUARAN (${state.shoppingHistory.length} transaksi)`,
          bold: true,
          size: 23,
          color: '0F766E',
        }),
      ],
    })
  );

  if (state.shoppingHistory.length === 0) {
    children.push(
      new Paragraph({
        spacing: { after: 140 },
        children: [new TextRun({ text: 'Belum ada catatan belanja.', size: 19, color: '64748B' })],
      })
    );
  } else {
    const shopHeader = new TableRow({
      tableHeader: true,
      children: [
        makeCell('Tanggal', { widthPct: 12, align: AlignmentType.CENTER, bold: true, color: 'FFFFFF', fill: '0F172A', borders: HEADER_BORDERS }),
        makeCell('Nama Bahan', { widthPct: 24, align: AlignmentType.LEFT, bold: true, color: 'FFFFFF', fill: '0F172A', borders: HEADER_BORDERS }),
        makeCell('Supplier', { widthPct: 20, align: AlignmentType.LEFT, bold: true, color: 'FFFFFF', fill: '0F172A', borders: HEADER_BORDERS }),
        makeCell('Qty', { widthPct: 12, align: AlignmentType.RIGHT, bold: true, color: 'FFFFFF', fill: '0F172A', borders: HEADER_BORDERS }),
        makeCell('Harga Satuan', { widthPct: 16, align: AlignmentType.RIGHT, bold: true, color: 'FFFFFF', fill: '0F172A', borders: HEADER_BORDERS }),
        makeCell('Total Harga', { widthPct: 16, align: AlignmentType.RIGHT, bold: true, color: 'FFFFFF', fill: '0F172A', borders: HEADER_BORDERS }),
      ],
    });
    const shopRows = state.shoppingHistory.map((r, i) => {
      const z = i % 2 === 0 ? 'FFFFFF' : 'F8FAFC';
      return new TableRow({
        children: [
          makeCell(r.date, { widthPct: 12, align: AlignmentType.CENTER, fill: z }),
          makeCell(r.itemName, { widthPct: 24, bold: true, fill: z }),
          makeCell(r.supplier, { widthPct: 20, fill: z }),
          makeCell(`${formatNumber(r.qty)} ${r.unit}`, { widthPct: 12, align: AlignmentType.RIGHT, fill: z }),
          makeCell(formatRupiah(r.unitPrice), { widthPct: 16, align: AlignmentType.RIGHT, fill: z }),
          makeCell(formatRupiah(r.totalPrice), { widthPct: 16, align: AlignmentType.RIGHT, bold: true, fill: z }),
        ],
      });
    });
    const shopFoot = new TableRow({
      children: [
        makeCell('TOTAL PENGELUARAN', { widthPct: 84, columnSpan: 5, align: AlignmentType.RIGHT, bold: true, fill: 'E0F2FE', borders: TOTAL_BORDERS }),
        makeCell(formatRupiah(totalSpend), { widthPct: 16, align: AlignmentType.RIGHT, bold: true, fill: 'E0F2FE', borders: TOTAL_BORDERS }),
      ],
    });
    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [shopHeader, ...shopRows, shopFoot],
      })
    );
  }

  // Latest Prep section
  children.push(
    new Paragraph({
      spacing: { before: 300, after: 100 },
      children: [
        new TextRun({
          text: `6. FORM PREP PRODUKSI DAPUR (${state.prepRecords.length} batch)`,
          bold: true,
          size: 23,
          color: '0F766E',
        }),
      ],
    })
  );

  if (state.prepRecords.length === 0) {
    children.push(
      new Paragraph({
        children: [new TextRun({ text: 'Belum ada form prep tersimpan.', size: 19, color: '64748B' })],
      })
    );
  } else {
    state.prepRecords.slice(0, 5).forEach((prep) => {
      children.push(
        new Paragraph({
          spacing: { before: 140, after: 80 },
          children: [
            new TextRun({
              text: `${prep.namaMenu} — ${prep.divisi} (${prep.tanggal}) · PIC: ${prep.nama}`,
              bold: true,
              size: 20,
              color: '0F172A',
            }),
          ],
        })
      );
      children.push(buildPrepTable(prep));
    });
  }

  const doc = new Document({
    creator: 'DapurStok',
    title: 'Laporan Master DapurStok',
    sections: [
      {
        properties: {
          page: {
            size: { orientation: PageOrientation.LANDSCAPE },
            margin: { top: 650, bottom: 650, left: 650, right: 650 },
          },
        },
        children,
      },
    ],
  });

  return new Uint8Array(await Packer.toArrayBuffer(doc));
}
