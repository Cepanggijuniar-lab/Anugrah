export type UnitType =
  | 'Kg'
  | 'gram'
  | 'pack'
  | 'pcs'
  | 'box'
  | 'carton'
  | 'Liter'
  | 'butir';

export const UNIT_OPTIONS: UnitType[] = [
  'Kg',
  'gram',
  'pack',
  'pcs',
  'box',
  'carton',
  'Liter',
  'butir',
];

export const DEFAULT_GRAM_PER_UNIT: Record<UnitType, number> = {
  Kg: 1000,
  gram: 1,
  pack: 250,
  pcs: 100,
  box: 1000,
  carton: 5000,
  Liter: 1000,
  butir: 50,
};

export type InventoryCategory = 'sayuran' | 'fresh_frozen' | 'bumbu' | 'liquid';

export const INVENTORY_CATEGORIES: InventoryCategory[] = [
  'sayuran',
  'fresh_frozen',
  'bumbu',
  'liquid',
];

export interface CategoryMeta {
  id: InventoryCategory;
  label: string;
  navLabel: string;
  itemColumnLabel: string;
  reportTitle: string;
  sheetName: string;
  defaultUnit: UnitType;
  fileSlug: string;
}

export const CATEGORY_META: Record<InventoryCategory, CategoryMeta> = {
  sayuran: {
    id: 'sayuran',
    label: 'Sayuran',
    navLabel: 'Stok Sayuran',
    itemColumnLabel: 'Nama Sayuran',
    reportTitle: 'LAPORAN STOK & GRAMASI SAYURAN',
    sheetName: 'Stok Sayuran',
    defaultUnit: 'Kg',
    fileSlug: 'Sayuran',
  },
  fresh_frozen: {
    id: 'fresh_frozen',
    label: 'Fresh / Frozen',
    navLabel: 'Fresh / Frozen',
    itemColumnLabel: 'Nama Barang Fresh/Frozen',
    reportTitle: 'LAPORAN STOK & GRAMASI FRESH / FROZEN',
    sheetName: 'Stok Fresh & Frozen',
    defaultUnit: 'Kg',
    fileSlug: 'Fresh_Frozen',
  },
  bumbu: {
    id: 'bumbu',
    label: 'Bumbu',
    navLabel: 'Stok Bumbu',
    itemColumnLabel: 'Nama Bumbu',
    reportTitle: 'LAPORAN STOK & GRAMASI BUMBU',
    sheetName: 'Stok Bumbu',
    defaultUnit: 'gram',
    fileSlug: 'Bumbu',
  },
  liquid: {
    id: 'liquid',
    label: 'Liquid',
    navLabel: 'Stok Liquid',
    itemColumnLabel: 'Nama Liquid',
    reportTitle: 'LAPORAN STOK & GRAMASI LIQUID',
    sheetName: 'Stok Liquid',
    defaultUnit: 'Liter',
    fileSlug: 'Liquid',
  },
};

export interface VegetableItem {
  id: string;
  category: InventoryCategory;
  name: string;
  unit: UnitType;
  qty: number;
  incoming: number;
  outgoing: number;
  gramPerUnit: number;
  minStock: number;
  updatedAt: string;
}

export interface ShoppingRecord {
  id: string;
  date: string; // YYYY-MM-DD
  supplier: string;
  vegetableId: string | null;
  itemName: string;
  qty: number;
  unit: UnitType;
  unitPrice: number;
  totalPrice: number;
  addedToStock: boolean;
  notes: string;
  createdAt: string;
}

export interface PrepRow {
  no: number;
  vegetableId: string | null;
  materialName: string;
  qty: number | '';
  unit: UnitType | '';
}

export interface PrepRecord {
  id: string;
  divisi: string;
  tanggal: string; // YYYY-MM-DD
  namaMenu: string;
  nama: string;
  rows: PrepRow[];
  totalFinalGrams: number;
  totalPack: number;
  gramsPerPack: number;
  note: string;
  stockDeducted: boolean;
  createdAt: string;
}

export type UsageLogType = 'incoming' | 'outgoing' | 'prep' | 'shopping' | 'adjustment';

export interface UsageLogEntry {
  id: string;
  timestamp: string;
  date: string; // YYYY-MM-DD
  type: UsageLogType;
  category?: InventoryCategory;
  vegetableId: string;
  vegetableName: string;
  deltaQty: number;
  unit: UnitType;
  grams: number;
  sourceLabel: string;
}

export interface AppStoreState {
  schemaVersion: number;
  vegetables: VegetableItem[];
  shoppingHistory: ShoppingRecord[];
  prepRecords: PrepRecord[];
  usageLogs: UsageLogEntry[];
  lastUpdated: string;
  syncRevision: number;
}

export type StockStatus = 'kosong' | 'aman' | 'hampir_habis' | 'habis';

export function roundNum(val: number): number {
  return Math.round(val * 1000) / 1000;
}

export function getFinalStock(item: VegetableItem): number {
  return roundNum(item.qty + item.incoming - item.outgoing);
}

export function getTotalGrams(item: VegetableItem): number {
  const finalStock = Math.max(0, getFinalStock(item));
  return Math.round(finalStock * item.gramPerUnit);
}

export function getStockStatus(item: VegetableItem): StockStatus {
  if (item.qty === 0 && item.incoming === 0 && item.outgoing === 0) {
    return 'kosong';
  }
  const finalStock = getFinalStock(item);
  if (finalStock <= 0) return 'habis';
  if (finalStock <= item.minStock) return 'hampir_habis';
  return 'aman';
}

export function convertUnitQty(
  qty: number,
  fromUnit: UnitType,
  toUnit: UnitType,
  targetGramPerUnit: number
): number {
  if (fromUnit === toUnit) return roundNum(qty);

  const getGrams = (amount: number, u: UnitType, fallbackGramPerUnit: number): number => {
    if (u === 'Kg') return amount * 1000;
    if (u === 'gram') return amount;
    if (u === 'Liter') return amount * 1000;
    return amount * fallbackGramPerUnit;
  };

  const grams = getGrams(qty, fromUnit, targetGramPerUnit);
  if (toUnit === 'Kg') return roundNum(grams / 1000);
  if (toUnit === 'gram') return roundNum(grams);
  if (toUnit === 'Liter') return roundNum(grams / 1000);
  const divisor = targetGramPerUnit > 0 ? targetGramPerUnit : DEFAULT_GRAM_PER_UNIT[toUnit];
  return roundNum(grams / divisor);
}

export function formatRupiah(amount: number): string {
  return new Intl.NumberFormat('id-ID', {
    style: 'currency',
    currency: 'IDR',
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(amount);
}

export function formatNumber(num: number): string {
  return new Intl.NumberFormat('id-ID', {
    maximumFractionDigits: 3,
  }).format(num);
}
