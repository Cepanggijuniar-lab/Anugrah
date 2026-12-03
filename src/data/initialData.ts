import type {
  AppStoreState,
  InventoryCategory,
  PrepRow,
  UnitType,
  VegetableItem,
} from '../types/inventory.ts';
import { DEFAULT_GRAM_PER_UNIT } from '../types/inventory.ts';

export const CURRENT_SCHEMA_VERSION = 2;

export function createEmptyPrepRows(count = 20): PrepRow[] {
  return Array.from({ length: count }, (_, idx) => ({
    no: idx + 1,
    vegetableId: null,
    materialName: '',
    qty: '',
    unit: '',
  }));
}

interface SeedSpec {
  idPrefix: string;
  category: InventoryCategory;
  name: string;
  unit: UnitType;
  minStock: number;
}

const SAYURAN_NAMES = [
  'Bawang putih',
  'Bawang merah',
  'Daun bawang',
  'Wansui',
  'Timun',
  'Wortel',
  'Daun kari',
  'Daun jeruk',
  'Biji pala',
  'Cabe rawit merah',
  'Cabe merah besar',
  'Cabe hijau besar',
  'Cabe keriting hijau',
  'Cabe keriting merah',
  'Cabe rawit hijau',
  'Cabe keriting kering',
  'Lemon',
  'Jeruk nipis',
  'Daun sereh',
  'Lengkuas',
  'Kunyit',
  'Jahe',
];

const FRESH_FROZEN_NAMES = [
  'Dada ayam utuh',
  'Paha ayam utuh',
  'Udang',
  'Daging lamusir',
  'Ayam kampung',
  'Ayam broiler utuh',
  'Ebi kering',
];

const BUMBU_NAMES = [
  'Garem',
  'Gula putih',
  'Gula merah',
  'Plam sugar',
  'Msg',
  'Lada putih',
  'Lada hitam',
  'Knor ayam',
  'Terasi',
  'Coriender seed',
  'Tepung beras',
  'Tepung segitiga biru',
  'Tepung roti',
  'Kunyit powder',
  'Sicuan paper',
  'Totole/kaldu jamur',
];

const LIQUID_NAMES = [
  'Fish sauce',
  'Kecap asin',
  'Cuka apel',
  'Cuka putih',
  'Soy sauce',
  'Dark soy',
  'Sweet chilli sauce',
  'Cuka beras',
];

function buildSeedList(): SeedSpec[] {
  const list: SeedSpec[] = [];

  SAYURAN_NAMES.forEach((name) => {
    const isPack = name === 'Wansui' || name === 'Daun kari' || name === 'Daun sereh';
    const isGram = name === 'Daun jeruk' || name === 'Cabe keriting kering';
    const isButir = name === 'Biji pala';
    const unit: UnitType = isPack ? 'pack' : isGram ? 'gram' : isButir ? 'butir' : 'Kg';
    list.push({
      idPrefix: 'veg',
      category: 'sayuran',
      name,
      unit,
      minStock: unit === 'gram' ? 200 : unit === 'butir' ? 5 : 1,
    });
  });

  FRESH_FROZEN_NAMES.forEach((name) => {
    const isGram = name === 'Ebi kering';
    const isPcs = name === 'Ayam kampung' || name === 'Ayam broiler utuh';
    const unit: UnitType = isGram ? 'gram' : isPcs ? 'pcs' : 'Kg';
    list.push({
      idPrefix: 'ff',
      category: 'fresh_frozen',
      name,
      unit,
      minStock: unit === 'gram' ? 200 : 1,
    });
  });

  BUMBU_NAMES.forEach((name) => {
    const isKg =
      name === 'Garem' ||
      name === 'Gula putih' ||
      name === 'Gula merah' ||
      name === 'Tepung beras' ||
      name === 'Tepung segitiga biru' ||
      name === 'Tepung roti';
    const unit: UnitType = isKg ? 'Kg' : 'gram';
    list.push({
      idPrefix: 'bmb',
      category: 'bumbu',
      name,
      unit,
      minStock: unit === 'gram' ? 100 : 1,
    });
  });

  LIQUID_NAMES.forEach((name) => {
    list.push({
      idPrefix: 'liq',
      category: 'liquid',
      name,
      unit: 'Liter',
      minStock: 1,
    });
  });

  return list;
}

export function createInitialStoreState(): AppStoreState {
  const nowIso = new Date().toISOString();
  const specs = buildSeedList();

  const vegetables: VegetableItem[] = specs.map((spec, idx) => ({
    id: `${spec.idPrefix}-${idx + 1}`,
    category: spec.category,
    name: spec.name,
    unit: spec.unit,
    qty: 0,
    incoming: 0,
    outgoing: 0,
    gramPerUnit: DEFAULT_GRAM_PER_UNIT[spec.unit],
    minStock: spec.minStock,
    updatedAt: nowIso,
  }));

  return {
    schemaVersion: CURRENT_SCHEMA_VERSION,
    vegetables,
    shoppingHistory: [],
    prepRecords: [],
    usageLogs: [],
    lastUpdated: nowIso,
    syncRevision: 1,
  };
}
