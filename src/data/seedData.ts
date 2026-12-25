import {
  AppSettings,
  AppUserAccount,
  Branch,
  BuiltInUserRole,
  DailyStockSnapshot,
  HistoricalStoreBaseline,
  ItemTarget,
  MenuKey,
  Product,
  RoleTemplate,
  SalesTarget,
  Transaction,
  TransactionItem,
  PaymentMethod,
  TransactionStatus,
  UserPermissions,
} from '../types/retail';
import { deriveAllowedNavIdsFromMenus } from './erpNavigation';
import { getTodayISO } from '../utils/currentDate';

export const REFERENCE_TODAY_ISO = getTodayISO();

export const MANAGER_AVATAR_PATH = '/src/assets/images/avatar_store_manager_1795093308730.jpg';
export const PROD_COFFEE_IMG = '/src/assets/images/prod_coffee_bottle_1795093307550.jpg';
export const PROD_HOMECARE_IMG = '/src/assets/images/prod_home_care_1795093308081.jpg';
export const PROD_PERSONALCARE_IMG = '/src/assets/images/prod_personal_care_1795093308840.jpg';
export const MENU_UTAMA_BACKDROP_PATH = '/src/assets/images/menu_utama_backdrop_1795185668166.jpg';

export const INITIAL_SETTINGS: AppSettings = {
  storeBrandName: 'MD & MKT Dashboard',
  ownerName: 'Andi Pratama',
  ownerRole: 'Area Manager',
  lowStockThreshold: 15,
  displayUnit: 'million',
  themeMode: 'light',
};

export const INITIAL_BRANCHES: Branch[] = [
  {
    id: 'br-ngl',
    code: 'SBY-NGL',
    name: 'Outlet Ngagel',
    city: 'Surabaya',
    manager: 'Rina Wijaya',
    category: 'Toko',
    storeType: 'Same Store',
    status: 'aktif',
  },
  {
    id: 'br-jmr',
    code: 'SBY-JMR',
    name: 'Outlet Jemursari',
    city: 'Surabaya',
    manager: 'Hendra Gunawan',
    category: 'Toko',
    storeType: 'Same Store',
    status: 'aktif',
  },
  {
    id: 'br-kmg',
    code: 'JKT-KMG',
    name: 'Outlet Kemang',
    city: 'Jakarta Selatan',
    manager: 'Budi Santoso',
    category: 'Toko',
    storeType: 'Same Store',
    status: 'aktif',
  },
  {
    id: 'br-dgo',
    code: 'BDG-DGO',
    name: 'Outlet Dago',
    city: 'Bandung',
    manager: 'Siti Nurhaliza',
    category: 'Toko',
    storeType: 'New Store',
    status: 'aktif',
  },
  {
    id: 'br-wh-dc',
    code: 'WH-DC01',
    name: 'Warehouse DC Pusat',
    city: 'Surabaya',
    manager: 'Kepala Gudang DC',
    category: 'Warehouse',
    storeType: 'Same Store',
    status: 'aktif',
  },
];

export const INITIAL_TARGETS: SalesTarget[] = [
  { branchId: 'br-ngl', dailySpdTarget: 4200000, dailyStdTarget: 20, apcTarget: 210000 },
  { branchId: 'br-jmr', dailySpdTarget: 3100000, dailyStdTarget: 15, apcTarget: 206000 },
  { branchId: 'br-kmg', dailySpdTarget: 2900000, dailyStdTarget: 14, apcTarget: 207000 },
  { branchId: 'br-dgo', dailySpdTarget: 1950000, dailyStdTarget: 10, apcTarget: 195000 },
  { branchId: 'br-wh-dc', dailySpdTarget: 0, dailyStdTarget: 0, apcTarget: 0 },
];

export const INITIAL_PRODUCTS: Product[] = [
  {
    id: 'prd-2407128',
    itemCode: '2407128',
    sku: 'SKU-2407128',
    name: 'MINYAK ZAITUN BORGES EV 250 ML',
    dept: 'FOOD',
    subdept: 'PHARMACEUTICAL & HONEY',
    category: 'TRADITIONAL MEDICINE',
    subcategory: 'OLIVE OIL',
    brand: 'BORGES',
    baseUom: 'PC',
    costPrice: 74500,
    sellPrice: 109910,
    minStock: 16,
    tag: 'O',
    status: 'Active',
    imageUrl: PROD_COFFEE_IMG,
    stockByBranch: { 'br-ngl': 34, 'br-jmr': 22, 'br-kmg': 18, 'br-dgo': 14 },
  },
  {
    id: 'prd-1704127',
    itemCode: '1704127',
    sku: 'SKU-1704127',
    name: 'KURMA BAM BARARI',
    dept: 'FRESH FOOD',
    subdept: 'KURMA',
    category: 'KURMA PREMIUM',
    subcategory: 'KURMA BAM',
    brand: 'BARARI',
    baseUom: 'PK',
    costPrice: 35800,
    sellPrice: 50450,
    minStock: 24,
    tag: 'F',
    status: 'Active',
    imageUrl: PROD_COFFEE_IMG,
    stockByBranch: { 'br-ngl': 68, 'br-jmr': 0, 'br-kmg': 41, 'br-dgo': 29 },
  },
  {
    id: 'prd-2102114',
    itemCode: '2102114',
    sku: 'SKU-2102114',
    name: 'KURMA DEGLET BARARI TGKI 500 GR',
    dept: 'FRESH FOOD',
    subdept: 'KURMA',
    category: 'KURMA PREMIUM',
    subcategory: 'KURMA DEGLET',
    brand: 'BARARI',
    baseUom: 'PK',
    costPrice: 29400,
    sellPrice: 41441,
    minStock: 22,
    tag: '3',
    status: 'Active',
    imageUrl: PROD_COFFEE_IMG,
    stockByBranch: { 'br-ngl': 52, 'br-jmr': 44, 'br-kmg': 11, 'br-dgo': 31 },
  },
  {
    id: 'prd-2002120',
    itemCode: '2002120',
    sku: 'SKU-2002120',
    name: 'GARAM HIMALAYA 150GR',
    dept: 'FOOD',
    subdept: 'PHARMACEUTICAL & HONEY',
    category: 'TRADITIONAL MEDICINE',
    subcategory: 'HERBAL SALT',
    brand: 'XX',
    baseUom: 'PC',
    costPrice: 13800,
    sellPrice: 20721,
    minStock: 20,
    tag: 'M',
    status: 'Active',
    imageUrl: PROD_HOMECARE_IMG,
    stockByBranch: { 'br-ngl': 48, 'br-jmr': 36, 'br-kmg': 29, 'br-dgo': 0 },
  },
  {
    id: 'prd-2507112',
    itemCode: '2507112',
    sku: 'SKU-2507112',
    name: 'SAJADAH SAUDI KDF RAUDAH 70X100',
    dept: 'NON FOOD',
    subdept: 'ACCESSORIES & RELIGIOUS NEEDS',
    category: 'RELIGIOUS NEEDS',
    subcategory: 'SAJADAH',
    brand: 'UD RATU BALGIS',
    baseUom: 'PC',
    costPrice: 67800,
    sellPrice: 104505,
    minStock: 12,
    tag: 'M',
    status: 'Active',
    imageUrl: PROD_PERSONALCARE_IMG,
    stockByBranch: { 'br-ngl': 28, 'br-jmr': 19, 'br-kmg': 15, 'br-dgo': 18 },
  },
  {
    id: 'prd-1410117',
    itemCode: '1410117',
    sku: 'SKU-1410117',
    name: 'PAKET OLEH-OLEH HAJI',
    dept: 'NON FOOD',
    subdept: 'ACCESSORIES & RELIGIOUS NEEDS',
    category: 'HAJJ & UMRAH ACCESSORIES',
    subcategory: 'PARCEL HAJI',
    brand: 'XX',
    baseUom: 'PK',
    costPrice: 12900,
    sellPrice: 19820,
    minStock: 30,
    tag: 'B',
    status: 'Active',
    imageUrl: PROD_PERSONALCARE_IMG,
    stockByBranch: { 'br-ngl': 0, 'br-jmr': 54, 'br-kmg': 38, 'br-dgo': 26 },
  },
  {
    id: 'prd-2303146',
    itemCode: '2303146',
    sku: 'SKU-2303146',
    name: 'NARAYA CKLT TRFL MILK 92GR',
    dept: 'FOOD',
    subdept: 'CONFECTIONERY',
    category: 'CHOCOLATE',
    subcategory: 'TRUFFLE',
    brand: 'NARAYA',
    baseUom: 'PK',
    costPrice: 13600,
    sellPrice: 19820,
    minStock: 25,
    tag: 'B',
    status: 'Active',
    imageUrl: PROD_COFFEE_IMG,
    stockByBranch: { 'br-ngl': 76, 'br-jmr': 61, 'br-kmg': 42, 'br-dgo': 33 },
  },
  {
    id: 'prd-3101045',
    itemCode: '3101045',
    sku: 'SKU-3101045',
    name: 'COLD BREW ARABICA 250ML',
    dept: 'FOOD',
    subdept: 'BEVERAGES',
    category: 'RTD COFFEE',
    subcategory: 'BOTTLED COFFEE',
    brand: 'BARARI',
    baseUom: 'PC',
    costPrice: 14400,
    sellPrice: 18500,
    minStock: 24,
    tag: '1',
    status: 'Active',
    imageUrl: PROD_COFFEE_IMG,
    stockByBranch: { 'br-ngl': 62, 'br-jmr': 48, 'br-kmg': 0, 'br-dgo': 24 },
  },
  {
    id: 'prd-3204088',
    itemCode: '3204088',
    sku: 'SKU-3204088',
    name: 'SUSU KURMA PREMIUM 250ML',
    dept: 'FRESH FOOD',
    subdept: 'DAIRY, DELI & FROZEN FOOD',
    category: 'FLAVORED MILK',
    subcategory: 'DATE MILK',
    brand: 'AL-KHAIR',
    baseUom: 'PC',
    costPrice: 16200,
    sellPrice: 22500,
    minStock: 20,
    tag: 'F',
    status: 'Active',
    imageUrl: PROD_COFFEE_IMG,
    stockByBranch: { 'br-ngl': 41, 'br-jmr': 11, 'br-kmg': 33, 'br-dgo': 19 },
  },
  {
    id: 'prd-3305012',
    itemCode: '3305012',
    sku: 'SKU-3305012',
    name: 'BISKUIT KURMA & GANDUM 180GR',
    dept: 'FOOD',
    subdept: 'SNACK & BISCUIT',
    category: 'BISCUIT',
    subcategory: 'HEALTHY BISCUIT',
    brand: 'NABISCO',
    baseUom: 'PK',
    costPrice: 18500,
    sellPrice: 26500,
    minStock: 20,
    tag: 'P',
    status: 'Active',
    imageUrl: PROD_HOMECARE_IMG,
    stockByBranch: { 'br-ngl': 58, 'br-jmr': 39, 'br-kmg': 47, 'br-dgo': 12 },
  },
  {
    id: 'prd-4102091',
    itemCode: '4102091',
    sku: 'SKU-4102091',
    name: 'KIND SKIN FACIAL CLEANSER 150ML',
    dept: 'NON FOOD',
    subdept: 'PERSONAL CARE',
    category: 'SKINCARE',
    subcategory: 'FACIAL WASH',
    brand: 'KIND SKIN',
    baseUom: 'PC',
    costPrice: 33500,
    sellPrice: 54000,
    minStock: 14,
    tag: 'A',
    status: 'Active',
    imageUrl: PROD_PERSONALCARE_IMG,
    stockByBranch: { 'br-ngl': 26, 'br-jmr': 18, 'br-kmg': 22, 'br-dgo': 9 },
  },
  {
    id: 'prd-4201033',
    itemCode: '4201033',
    sku: 'SKU-4201033',
    name: 'INDIGO FRESH DETERGENT 2.2L',
    dept: 'NON FOOD',
    subdept: 'PERSONAL CARE',
    category: 'HOME & HYGIENE',
    subcategory: 'LIQUID DETERGENT',
    brand: 'INDIGO',
    baseUom: 'PC',
    costPrice: 31500,
    sellPrice: 48500,
    minStock: 15,
    tag: 'S',
    status: 'Active',
    imageUrl: PROD_HOMECARE_IMG,
    stockByBranch: { 'br-ngl': 31, 'br-jmr': 27, 'br-kmg': 16, 'br-dgo': 21 },
  },
];

// Item Targets (Monthly NS & Target GM%) per Item Code
export const INITIAL_ITEM_TARGETS: ItemTarget[] = INITIAL_PRODUCTS.map((p) => {
  const gmPct = p.sellPrice > 0 ? Number((((p.sellPrice - p.costPrice) / p.sellPrice) * 100).toFixed(2)) : 28;
  const baseTargetNs =
    p.subdept === 'KURMA'
      ? 68000000
      : p.subdept === 'ACCESSORIES & RELIGIOUS NEEDS'
        ? 38000000
        : p.subdept === 'BEVERAGES'
          ? 34000000
          : 26000000;
  return {
    id: `itgt-${p.itemCode}-all`,
    itemCode: p.itemCode,
    branchId: 'all',
    targetNs: baseTargetNs,
    targetGmPct: gmPct,
    targetGp: Math.round((baseTargetNs * gmPct) / 100),
  };
});

// Multi-Year Historical Baselines (Nov-24, Nov-25, YTD 2024, YTD 2025, Jan-May 2026)
// Outlet Dago ('br-dgo') is 'New Store', so 2024 and 2025 are 0 ('-')!
export const INITIAL_HIST_BASELINES: HistoricalStoreBaseline[] = (() => {
  const subdepts = Array.from(new Set(INITIAL_PRODUCTS.map((p) => p.subdept)));
  const baselines: HistoricalStoreBaseline[] = [];

  for (const br of INITIAL_BRANCHES) {
    const isNew = br.storeType === 'New Store';
    const scale = br.id === 'br-ngl' ? 1.35 : br.id === 'br-jmr' ? 1.0 : br.id === 'br-kmg' ? 0.92 : 0.68;

    for (const sub of subdepts) {
      const subWeight =
        sub === 'KURMA'
          ? 0.34
          : sub === 'ACCESSORIES & RELIGIOUS NEEDS'
            ? 0.14
            : sub === 'SNACK & BISCUIT'
              ? 0.13
              : sub === 'BEVERAGES'
                ? 0.12
                : sub === 'CONFECTIONERY'
                  ? 0.11
                  : sub === 'PHARMACEUTICAL & HONEY'
                    ? 0.08
                    : 0.04;

      const baseNov26Target = 105_000_000 * scale * subWeight;
      const mtdLy1Ns = isNew ? 0 : Math.round(baseNov26Target * 0.88);
      const ytd2025Ns = isNew ? 0 : Math.round(baseNov26Target * 9.5);
      const avgLyReceipt = 262_000;
      baselines.push({
        branchId: br.id,
        subdept: sub,
        mtdLy2Ns: isNew ? 0 : Math.round(baseNov26Target * 0.94),
        mtdLy2Gp: isNew ? 0 : Math.round(baseNov26Target * 0.94 * 0.341),
        mtdLy1Ns,
        mtdLy1Gp: isNew ? 0 : Math.round(mtdLy1Ns * 0.395),
        mtdLy1TxCount: isNew ? 0 : Math.max(1, Math.round(mtdLy1Ns / avgLyReceipt)),
        ytd2024Ns: isNew ? 0 : Math.round(baseNov26Target * 10.6),
        ytd2024Gp: isNew ? 0 : Math.round(baseNov26Target * 10.6 * 0.339),
        ytd2025Ns,
        ytd2025Gp: isNew ? 0 : Math.round(ytd2025Ns * 0.345),
        ytd2025TxCount: isNew ? 0 : Math.max(1, Math.round(ytd2025Ns / avgLyReceipt)),
        ytd2026PriorNs: Math.round(baseNov26Target * 4.4),
        ytd2026PriorGp: Math.round(baseNov26Target * 4.4 * 0.328),
        ytd2026TargetNs: Math.round(baseNov26Target * 12.2),
        ytd2026TargetGp: Math.round(baseNov26Target * 12.2 * 0.332),
      });
    }
  }
  return baselines;
})();

function createRng(seed: number) {
  let s = seed % 2147483647;
  if (s <= 0) s += 2147483646;
  return () => {
    s = (s * 16807) % 2147483647;
    return (s - 1) / 2147483646;
  };
}

function addDaysISO(baseISO: string, deltaDays: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + deltaDays));
  return dt.toISOString().slice(0, 10);
}

const CASHIERS_BY_BRANCH: Record<string, string[]> = {
  'br-ngl': ['Dinda Lestari', 'Reza Pratama', 'Nadia Putri'],
  'br-jmr': ['Bagus Setiawan', 'Dewi Anggraini', 'Eko Prasetyo'],
  'br-kmg': ['Arif Rahman', 'Maya Sari', 'Fajar Nugroho'],
  'br-dgo': ['Taufik Hidayat', 'Rani Kusuma', 'Ilham Akbar'],
};

const CUSTOMER_POOL = [
  { id: 'CU35995', name: 'anifai' },
  { id: 'NONMEMBER', name: 'Nonmember' },
  { id: 'CU29104', name: 'Member Gold · Siska' },
  { id: 'NONMEMBER', name: 'Nonmember' },
  { id: 'CU40112', name: 'Member Platinum · Kevin' },
  { id: 'NONMEMBER', name: 'Nonmember' },
];

const PAYMENT_POOL: PaymentMethod[] = ['QRIS', 'QRIS', 'Tunai', 'Debit', 'E-Wallet', 'QRIS'];

export function generateInitialTransactions(): Transaction[] {
  const rand = createRng(20261119);
  const transactions: Transaction[] = [];
  let seq = 10001;

  for (let offset = -179; offset <= 0; offset++) {
    const dateISO = addDaysISO(REFERENCE_TODAY_ISO, offset);
    const dt = new Date(`${dateISO}T00:00:00Z`);
    const dayOfWeek = dt.getUTCDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const monthProgression = 0.88 + ((offset + 180) / 180) * 0.22;
    const weekendBoost = isWeekend ? 1.2 : 1.0;

    for (const branch of INITIAL_BRANCHES) {
      const branchFactor =
        branch.id === 'br-ngl' ? 1.35 : branch.id === 'br-jmr' ? 1.0 : branch.id === 'br-kmg' ? 0.92 : 0.68;

      const txCount = Math.max(4, Math.round((8 + rand() * 4) * branchFactor * weekendBoost));

      for (let t = 0; t < txCount; t++) {
        const hourBuckets = [8, 9, 10, 11, 12, 13, 15, 17, 18, 19, 20, 21];
        const hour = hourBuckets[Math.floor(rand() * hourBuckets.length)];
        const minute = Math.floor(rand() * 60);
        const timeStr = `${String(hour).padStart(2, '0')}:${String(minute).padStart(2, '0')}`;

        const itemCount = rand() > 0.6 ? 3 : rand() > 0.25 ? 2 : 1;
        const items: TransactionItem[] = [];
        const usedCodes = new Set<string>();

        for (let i = 0; i < itemCount; i++) {
          // Weight Kurma & Accessories slightly higher to resemble Image 3
          const roll = rand();
          const prod =
            roll < 0.28
              ? INITIAL_PRODUCTS[1 + Math.floor(rand() * 2)]
              : INITIAL_PRODUCTS[Math.floor(rand() * INITIAL_PRODUCTS.length)];

          if (usedCodes.has(prod.itemCode)) continue;
          usedCodes.add(prod.itemCode);

          const qty = Math.max(1, Math.round((1 + rand() * 3.2) * monthProgression));
          const unitPrice = prod.sellPrice;
          const discount = rand() > 0.88 ? Math.round(unitPrice * 0.05) : 0;
          const dpp = Math.max(0, qty * unitPrice - discount);
          const vat = Math.round(dpp * 0.11);
          const total = dpp + vat;

          items.push({
            productId: prod.id,
            itemCode: prod.itemCode,
            productName: prod.name,
            sku: prod.sku,
            qty,
            baseUom: prod.baseUom,
            unitPrice,
            discount,
            dpp,
            vat,
            total,
            imageUrl: prod.imageUrl,
          });
        }

        const totalDpp = items.reduce((sum, it) => sum + it.dpp, 0);
        const totalAmount = items.reduce((sum, it) => sum + it.total, 0);

        const statusRoll = rand();
        const status: TransactionStatus =
          statusRoll > 0.97 ? 'Retur' : statusRoll > 0.92 ? 'Proses' : 'Selesai';

        const cashiers = CASHIERS_BY_BRANCH[branch.id] || ['Kasir Utama'];
        const cashierName = cashiers[Math.floor(rand() * cashiers.length)];
        const cust = CUSTOMER_POOL[Math.floor(rand() * CUSTOMER_POOL.length)];
        const paymentMethod = PAYMENT_POOL[Math.floor(rand() * PAYMENT_POOL.length)];

        transactions.push({
          id: `tx-${seq}`,
          receiptNo: `0602${dateISO.replace(/-/g, '')}${seq}`,
          dateISO,
          timeStr,
          hour,
          branchId: branch.id,
          customerId: cust.id,
          customerName: cust.name,
          cashierName,
          paymentMethod,
          status,
          items,
          totalAmount,
          totalDpp,
        });
        seq++;
      }
    }
  }

  // Generate lightweight 2025 (LY) history transactions for Same Store branches (File 2 format: NS DPP + Total HPP + Profit exc PPN)
  const lyRand = createRng(20251119);
  const sameStoreBranches = INITIAL_BRANCHES.filter((b) => b.storeType === 'Same Store');
  for (let offset = -179; offset <= 0; offset += 2) {
    const tyISO = addDaysISO(REFERENCE_TODAY_ISO, offset);
    const lyISO = `2025-${tyISO.slice(5)}`;
    for (const branch of sameStoreBranches) {
      const branchFactor = branch.id === 'br-ngl' ? 1.3 : branch.id === 'br-jmr' ? 0.96 : 0.88;
      const items: TransactionItem[] = [];
      for (let pIdx = 0; pIdx < INITIAL_PRODUCTS.length; pIdx++) {
        if (lyRand() > 0.55) continue;
        const prod = INITIAL_PRODUCTS[pIdx];
        const qty = Math.max(1, Math.round((2 + lyRand() * 4) * branchFactor));
        const dpp = Math.round(qty * prod.sellPrice * (0.94 + lyRand() * 0.08));
        const vat = Math.round(dpp * 0.11);
        const total = dpp + vat;
        const costAmount = Math.round(qty * prod.costPrice * (0.95 + lyRand() * 0.09));
        const grossProfit = dpp - costAmount;
        items.push({
          productId: prod.id,
          itemCode: prod.itemCode,
          productName: prod.name,
          sku: prod.sku,
          qty,
          baseUom: prod.baseUom,
          unitPrice: prod.sellPrice,
          discount: 0,
          dpp,
          vat,
          total,
          costAmount,
          grossProfit,
          imageUrl: prod.imageUrl,
        });
      }
      if (items.length === 0) continue;
      const totalDpp = items.reduce((sum, it) => sum + it.dpp, 0);
      const totalAmount = items.reduce((sum, it) => sum + it.total, 0);
      transactions.push({
        id: `tx-ly-${seq}`,
        receiptNo: `HIST-${lyISO}-${branch.code}-${seq}`,
        dateISO: lyISO,
        timeStr: '12:00',
        hour: 12,
        branchId: branch.id,
        customerId: 'NONMEMBER',
        customerName: 'History Sales 2025',
        cashierName: 'History 2025',
        paymentMethod: 'QRIS',
        status: 'Selesai',
        items,
        totalAmount,
        totalDpp,
      });
      seq++;
    }
  }

  return transactions.sort((a, b) => {
    if (a.dateISO !== b.dateISO) return b.dateISO.localeCompare(a.dateISO);
    return b.timeStr.localeCompare(a.timeStr);
  });
}

// Generate 14 days of daily stock snapshots across all outlets & products (with realistic OOS events)
export function generateInitialDailyStockSnapshots(): DailyStockSnapshot[] {
  const rand = createRng(998877);
  const snapshots: DailyStockSnapshot[] = [];

  for (let offset = -13; offset <= 0; offset++) {
    const dateISO = addDaysISO(REFERENCE_TODAY_ISO, offset);
    for (const br of INITIAL_BRANCHES) {
      for (const prod of INITIAL_PRODUCTS) {
        if (offset === 0) {
          snapshots.push({
            dateISO,
            branchId: br.id,
            itemCode: prod.itemCode,
            qty: prod.stockByBranch[br.id] ?? 0,
          });
        } else {
          const base = prod.stockByBranch[br.id] ?? 20;
          // Simulate occasional OOS days (~9% chance on fast-moving items)
          const oosRoll = rand();
          const qty =
            oosRoll < 0.085
              ? 0
              : Math.max(0, Math.round(base + (rand() - 0.45) * 18));
          snapshots.push({
            dateISO,
            branchId: br.id,
            itemCode: prod.itemCode,
            qty,
          });
        }
      }
    }
  }
  return snapshots;
}

export const SUBDEPT_COLORS: Record<string, string> = {
  KURMA: '#F9A602',
  'ACCESSORIES & RELIGIOUS NEEDS': '#FACC15',
  BEVERAGES: '#8B5CF6',
  'SNACK & BISCUIT': '#38BDF8',
  CONFECTIONERY: '#F472B6',
  'PHARMACEUTICAL & HONEY': '#10B981',
  'PERSONAL CARE': '#94A3B8',
  'DAIRY, DELI & FROZEN FOOD': '#FB923C',
};

export const MENU_LABELS: Record<MenuKey, string> = {
  'menu-utama': 'Menu Utama',
  'marketing-dashboard': 'Marketing Dashboard',
  'dm-meta': 'Meta (FB & IG)',
  'dm-tiktok': 'TikTok',
  'dm-google': 'Google (Search & Maps)',
  'sales-perform': 'Sales Perform',
  'report-spd-std-apc': 'Report SPD,STD,APC',
  'report-gm': 'Report GM%',
  'report-stok': 'Report Stok',
  'inv-product-view': 'Product View',
  'inv-mino-pkm': 'Minor - MPKM',
  'inv-po-jwp': 'JWP (Jadwal PO)',
  'inv-po-monitoring': 'Monitoring PO',
  'inv-po-report': 'Report PO',
  'inv-forecast': 'Forecast',
  'report-monthly-pptx': 'Monthly Report PPTX',
  'report-member': 'Report Member',
  'report-promo': 'Report Promo',
  'simulasi-promo': 'Simulasi Promo',
  'simulasi-harga': 'Simulasi Harga',
  'target-gm': 'Target GM%',
  'simulasi-target': 'Target Planning',
  'monitoring-upload': 'Monitoring Upload',
  'ai-analisis': 'AI Analisa Data',
  master: 'Master',
  'master-target': 'Master Target',
  'master-tag-product': 'Master Tag Product',
  'master-kalender': 'Master Kalender Pembanding',
  kpi: 'KPI',
  'budget-finance': 'Budget & Finance',
  seting: 'Seting',
};

export const ALL_MENU_OPTIONS: Array<{ key: MenuKey; label: string; group: string }> = [
  { key: 'marketing-dashboard', label: 'Marketing Dashboard', group: 'Marketing' },
  { key: 'simulasi-promo', label: 'Simulasi Promo', group: 'Marketing' },
  { key: 'report-promo', label: 'Report Promo', group: 'Marketing' },
  { key: 'report-member', label: 'Membership / Report Member', group: 'Marketing' },
  { key: 'dm-meta', label: 'Digital Marketing — Meta (FB & IG)', group: 'Marketing' },
  { key: 'dm-tiktok', label: 'Digital Marketing — TikTok', group: 'Marketing' },
  { key: 'dm-google', label: 'Digital Marketing — Google (Search & Maps)', group: 'Marketing' },
  { key: 'sales-perform', label: 'Sales Perform', group: 'Menu Utama' },
  { key: 'report-spd-std-apc', label: 'Report SPD,STD,APC', group: 'Menu Utama' },
  { key: 'report-gm', label: 'Report GM%', group: 'Report' },
  { key: 'report-stok', label: 'Report Stok', group: 'Menu Utama' },
  { key: 'inv-product-view', label: 'Product View', group: 'Inventori' },
  { key: 'inv-mino-pkm', label: 'Minor - MPKM', group: 'Inventori' },
  { key: 'inv-po-jwp', label: 'Purchase Order — JWP (Jadwal PO)', group: 'Inventori' },
  { key: 'inv-po-monitoring', label: 'Purchase Order — Monitoring', group: 'Inventori' },
  { key: 'inv-po-report', label: 'Purchase Order — Report', group: 'Inventori' },
  { key: 'inv-forecast', label: 'Forecast Target Item', group: 'Inventori' },
  { key: 'report-monthly-pptx', label: 'Monthly Report PPTX', group: 'Report' },
  { key: 'simulasi-target', label: 'Target Planning (Simulasi Target)', group: 'Merchandise' },
  { key: 'simulasi-harga', label: 'Simulasi Harga', group: 'Merchandise' },
  { key: 'target-gm', label: 'Target GM%', group: 'Merchandise' },
  { key: 'monitoring-upload', label: 'Monitoring Upload', group: 'Master' },
  { key: 'ai-analisis', label: 'AI Analisa Data', group: 'Menu Utama' },
  { key: 'master', label: 'Master', group: 'Pengelolaan' },
  { key: 'master-target', label: 'Master Target', group: 'Master' },
  { key: 'master-tag-product', label: 'Master Tag Product', group: 'Master' },
  { key: 'master-kalender', label: 'Master Kalender Pembanding', group: 'Pengelolaan' },
  { key: 'kpi', label: 'KPI (Rencana Kinerja & Pencapaian)', group: 'KPI' },
  { key: 'budget-finance', label: 'Budget & Finance (Anggaran, Pencairan & LPJ)', group: 'Budget & Finance' },
  { key: 'seting', label: 'Seting', group: 'Pengelolaan' },
];

export const ROLE_PRESETS: Record<
  BuiltInUserRole,
  { label: string; description: string; permissions: UserPermissions }
> = {
  super_admin: {
    label: 'Super Admin',
    description: 'Akses penuh seluruh menu, semua outlet, import/export, master & kelola user',
    permissions: {
      allowedMenus: [
        'marketing-dashboard',
        'dm-meta',
        'dm-tiktok',
        'dm-google',
        'sales-perform',
        'report-spd-std-apc',
        'report-gm',
        'report-stok',
        'inv-product-view',
        'inv-mino-pkm',
        'inv-po-jwp',
        'inv-po-monitoring',
        'inv-po-report',
        'inv-forecast',
        'report-monthly-pptx',
        'report-member',
        'report-promo',
        'simulasi-promo',
        'simulasi-harga',
        'target-gm',
        'simulasi-target',
        'monitoring-upload',
        'ai-analisis',
        'master',
        'master-target',
        'master-tag-product',
        'master-kalender',
        'kpi',
        'budget-finance',
        'seting',
      ],
      allowedBranchIds: [],
      canExport: true,
      canImport: true,
      canEditMaster: true,
      canClearData: true,
      canManageUsers: true,
    },
  },
  area_manager: {
    label: 'Area Manager',
    description: 'Akses analisa & laporan semua toko beserta AI Analisa Data',
    permissions: {
      allowedMenus: [
        'marketing-dashboard',
        'dm-meta',
        'dm-tiktok',
        'dm-google',
        'sales-perform',
        'report-spd-std-apc',
        'report-gm',
        'report-stok',
        'inv-product-view',
        'inv-mino-pkm',
        'inv-po-jwp',
        'inv-po-monitoring',
        'inv-po-report',
        'inv-forecast',
        'report-monthly-pptx',
        'report-member',
        'report-promo',
        'simulasi-promo',
        'simulasi-harga',
        'target-gm',
        'simulasi-target',
        'monitoring-upload',
        'ai-analisis',
        'master',
        'master-target',
        'master-tag-product',
        'master-kalender',
        'kpi',
        'budget-finance',
      ],
      allowedBranchIds: [],
      canExport: true,
      canImport: true,
      canEditMaster: true,
      canClearData: false,
      canManageUsers: false,
    },
  },
  store_supervisor: {
    label: 'Kepala Toko',
    description: 'Pantau performa & stok toko tertentu tanpa akses hapus/seting user',
    permissions: {
      allowedMenus: [
        'marketing-dashboard',
        'dm-meta',
        'dm-tiktok',
        'dm-google',
        'sales-perform',
        'report-spd-std-apc',
        'report-gm',
        'report-stok',
        'inv-product-view',
        'inv-mino-pkm',
        'inv-po-jwp',
        'inv-po-monitoring',
        'inv-po-report',
        'inv-forecast',
        'report-monthly-pptx',
        'report-member',
        'report-promo',
        'simulasi-promo',
        'monitoring-upload',
        'master-kalender',
        'kpi',
        'budget-finance',
      ],
      allowedBranchIds: ['br-ngl'],
      canExport: true,
      canImport: false,
      canEditMaster: false,
      canClearData: false,
      canManageUsers: false,
    },
  },
  staff_laporan: {
    label: 'Staff Laporan',
    description: 'Akses lihat laporan sales perform & stok harian tanpa ubah master data',
    permissions: {
      allowedMenus: [
        'marketing-dashboard',
        'dm-meta',
        'dm-tiktok',
        'dm-google',
        'sales-perform',
        'report-gm',
        'report-stok',
        'inv-product-view',
        'inv-mino-pkm',
        'inv-po-jwp',
        'inv-po-monitoring',
        'inv-po-report',
        'inv-forecast',
        'report-monthly-pptx',
        'report-member',
        'report-promo',
        'kpi',
        'budget-finance',
      ],
      allowedBranchIds: [],
      canExport: false,
      canImport: false,
      canEditMaster: false,
      canClearData: false,
      canManageUsers: false,
    },
  },
};

export const INITIAL_ROLE_TEMPLATES: RoleTemplate[] = (
  Object.keys(ROLE_PRESETS) as BuiltInUserRole[]
).map((roleKey) => {
  const preset = ROLE_PRESETS[roleKey];
  return {
    id: roleKey,
    name: preset.label,
    description: preset.description,
    isSystem: true,
    createdAtISO: '2026-01-01T08:00:00.000Z',
    permissions: {
      ...preset.permissions,
      allowedNavIds: deriveAllowedNavIdsFromMenus(preset.permissions.allowedMenus),
    },
  };
});

/**
 * Placeholder user list prior to server hydration (/api/users).
 * Contains NO hardcoded passwords or credentials.
 */
export const INITIAL_APP_USERS: AppUserAccount[] = [];

