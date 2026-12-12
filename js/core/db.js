import { USE_FIREBASE, firestore } from '../config/firebase-config.js';
import { collection, getDocs, doc, setDoc, deleteDoc } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";

const DEFAULT_DATA = {
  settings: [{
    id: 'main',
    companyName: 'SmartBiz Enterprise Co., Ltd',
    phone: '09-799001122',
    email: 'info@smartbiz.com',
    address: 'No. 123, Pyay Road,\nKamayut Township, Yangon, Myanmar',
    taxId: 'TIN-100234567',
    bankInfo: 'KBZ Bank: 0123-4567-8901\nAYA Bank: 9876-5432-1098',
    logoUrl: '',
    baseCurrency: 'MMK',
    currencies: [
      { code: 'MMK', symbol: 'Ks', rate: 1 },
      { code: 'USD', symbol: '$', rate: 4500 },
      { code: 'THB', symbol: '฿', rate: 130 }
    ],
    printConfig: {
      layout: 'a4_modern',
      accentColor: '#1e40af',
      fontSize: 12,
      logoHeight: 54,
      showLogo: true,
      showTaxId: true,
      showBankInfo: true,
      showSignatures: true,
      headerNote: 'Thank you for your business!',
      footerNote: 'Thank you for partnering with SmartBiz Enterprise Co., Ltd.',
      termsText: '1. Please verify items upon delivery.\n2. Payment is due as per agreed payment terms.'
    },
    barcodeConfig: {
      labelWidthMm: 50,
      labelHeightMm: 30,
      columns: 3,
      gapXMm: 4,
      gapYMm: 4,
      pageMarginMm: 5,
      barcodeHeightPx: 32,
      fontSizePx: 10,
      showCompany: true,
      showPrice: true,
      showSku: true
    }
  }],
  warehouses: [
    { id: 'wh_ygn', code: 'YGN-HQ', name: 'Yangon Main Warehouse', location: 'Hlaing Tharyar Industrial Zone,\nYangon', phone: '09-77112233' },
    { id: 'wh_shop', code: 'YGN-DT', name: 'Downtown Showroom', location: 'Pabedan Township,\nYangon', phone: '09-77445566' },
    { id: 'wh_mdy', code: 'MDY-BR', name: 'Mandalay Branch', location: 'Chanayethazan Township,\nMandalay', phone: '09-77889900' }
  ],
  productCategories: [
    { id: 'cat_1', name: 'Food & Beverage', level: 1, parentId: '' },
    { id: 'cat_1_1', name: 'Coffee & Tea', level: 2, parentId: 'cat_1' },
    { id: 'cat_1_1_1', name: 'Roasted Beans', level: 3, parentId: 'cat_1_1' },
    { id: 'cat_1_1_2', name: 'Gift Sets (BOM)', level: 3, parentId: 'cat_1_1' },
    { id: 'cat_1_2', name: 'Dairy & Creamers', level: 2, parentId: 'cat_1' },
    { id: 'cat_1_2_1', name: 'Condensed Milk', level: 3, parentId: 'cat_1_2' }
  ],
  expenseCategories: [
    { id: 'ec_1', name: 'Rent & Warehouse', code: 'EXP-RENT', active: true },
    { id: 'ec_2', name: 'Salaries & Wages', code: 'EXP-SAL', active: true },
    { id: 'ec_3', name: 'Utilities & Internet', code: 'EXP-UTIL', active: true },
    { id: 'ec_4', name: 'Logistics & Fuel', code: 'EXP-LOG', active: true },
    { id: 'ec_5', name: 'Marketing & Promotion', code: 'EXP-MKT', active: true },
    { id: 'ec_6', name: 'Office & Maintenance', code: 'EXP-OFF', active: true }
  ],
  paymentMethods: [
    { id: 'pm_cash', name: 'Cash', type: 'Cash', accountNo: '-', active: true },
    { id: 'pm_kpay', name: 'KBZPay', type: 'Mobile Wallet', accountNo: '09-799001122', active: true },
    { id: 'pm_wave', name: 'WavePay', type: 'Mobile Wallet', accountNo: '09-799001122', active: true },
    { id: 'pm_bank', name: 'KBZ Bank Transfer', type: 'Bank', accountNo: '0123-4567-8901', active: true },
    { id: 'pm_cred', name: 'Credit Account', type: 'Credit', accountNo: 'A/R-A/P', active: true }
  ],
  taxTiers: [
    { id: 'tx_0', name: 'Tax Exempt (0%)', rate: 0, inclusive: false, active: true },
    { id: 'tx_5', name: 'Commercial Tax (5%)', rate: 5, inclusive: false, active: true },
    { id: 'tx_10', name: 'Special Goods Tax (10%)', rate: 10, inclusive: false, active: true }
  ],
  paymentTerms: [
    { id: 'pt_cod', name: 'Due on Receipt / COD', days: 0, note: 'Pay immediately upon delivery' },
    { id: 'pt_n7', name: 'Net 7 Days', days: 7, note: 'Payment due within 7 days' },
    { id: 'pt_n15', name: 'Net 15 Days', days: 15, note: 'Payment due within 15 days' },
    { id: 'pt_n30', name: 'Net 30 Days', days: 30, note: 'Payment due within 30 days' }
  ],
  customerTiers: [
    { id: 'ct_reg', name: 'Regular', discountPct: 0, minSpend: 0 },
    { id: 'ct_slv', name: 'Silver', discountPct: 5, minSpend: 500000 },
    { id: 'ct_gld', name: 'Gold', discountPct: 10, minSpend: 2000000 },
    { id: 'ct_vip', name: 'VIP Wholesale', discountPct: 15, minSpend: 5000000 }
  ],
  products: [
    {
      id: 'p1', sku: 'RAW-COF', barcode: '8851001001', name: 'Roasted Coffee Beans (1kg)', image: '',
      catL1: 'cat_1', catL2: 'cat_1_1', catL3: 'cat_1_1_1', category: 'Food & Beverage > Coffee & Tea > Roasted Beans',
      type: 'standard', unit: 'kg', cost: 25000, price: 35000, minStock: 10,
      tierPrices: { ct_slv: 33500, ct_gld: 31500, ct_vip: 29500 },
      stock: { wh_ygn: 50, wh_shop: 12, wh_mdy: 20 }, bom: [], laborCost: 0
    },
    {
      id: 'p2', sku: 'RAW-MLK', barcode: '8851001002', name: 'Condensed Milk (Can)', image: '',
      catL1: 'cat_1', catL2: 'cat_1_2', catL3: 'cat_1_2_1', category: 'Food & Beverage > Dairy & Creamers > Condensed Milk',
      type: 'standard', unit: 'can', cost: 2500, price: 3500, minStock: 20,
      tierPrices: { ct_vip: 3000 },
      stock: { wh_ygn: 14, wh_shop: 30, wh_mdy: 40 }, bom: [], laborCost: 0
    },
    {
      id: 'p3', sku: 'FIN-BOX', barcode: '8851001003', name: 'Premium Coffee Gift Box (BOM)', image: '',
      catL1: 'cat_1', catL2: 'cat_1_1', catL3: 'cat_1_1_2', category: 'Food & Beverage > Coffee & Tea > Gift Sets (BOM)',
      type: 'bom', unit: 'box', cost: 32000, price: 48000, minStock: 5,
      tierPrices: { ct_gld: 44000, ct_vip: 41000 },
      stock: { wh_ygn: 8, wh_shop: 4, wh_mdy: 2 },
      bom: [{ productId: 'p1', qty: 1 }, { productId: 'p2', qty: 2 }], laborCost: 2000
    }
  ],
  customers: [
    { id: 'c1', code: 'CUST-001', name: 'Walk-in Customer', phone: '-', email: '', address: 'Yangon', tierId: 'ct_reg', paymentTermId: 'pt_cod', totalSpent: 0 },
    { id: 'c2', code: 'CUST-002', name: 'U Kyaw Min (Shwe Cafe)', phone: '09-5123456', email: 'shwe@cafe.mm', address: 'No. 45, Kabar Aye Pagoda Rd,\nBahan, Yangon', tierId: 'ct_gld', paymentTermId: 'pt_n15', totalSpent: 2500000 }
  ],
  suppliers: [
    { id: 's1', code: 'SUP-001', name: 'Shan Highland Coffee Co.', contact: 'U Ba', phone: '09-2011223', email: 'sales@shancoffee.mm', address: 'Block 4, Pyin Oo Lwin,\nMandalay Region', paymentTermId: 'pt_n15' },
    { id: 's2', code: 'SUP-002', name: 'Asia Dairy Imports', contact: 'Daw Mya', phone: '09-7788990', email: 'orders@asiadairy.mm', address: 'Botahtaung Port Area,\nYangon', paymentTermId: 'pt_n30' }
  ],
  promotions: [
    { id: 'pr1', code: 'NEWYEAR10', name: 'New Year Special 10% Off', type: 'percent', value: 10, minSpend: 30000, active: true, startDate: '2026-01-01', endDate: '2026-12-31' },
    { id: 'pr2', code: 'SAVE5000', name: 'Instant 5,000 Ks Off', type: 'fixed', value: 5000, minSpend: 50000, active: true, startDate: '2026-01-01', endDate: '2026-12-31' }
  ],
  employees: [
    {
      id: 'e1', email: 'admin@smartbiz.com', name: 'Admin Owner', phone: '09-799001122',
      tier: 'Owner / Admin', department: 'Management', commissionPct: 0, active: true,
      canEditDelete: true, viewCostPrice: true, viewPnL: true, viewGPMargin: true, permissions: ['all']
    },
    {
      id: 'e2', email: 'sales@smartbiz.com', name: 'Sales Executive', phone: '09-799001124',
      tier: 'Sales Staff', department: 'Sales', commissionPct: 3.5, active: true,
      canEditDelete: false, viewCostPrice: false, viewPnL: false, viewGPMargin: false,
      permissions: ['dashboard', 'sales', 'quotations', 'deliveries', 'customers', 'consignment']
    }
  ],
  fifoLayers: [],
  consignments: [],
  sales: [],
  purchases: [],
  quotations: [],
  deliveries: [],
  returns: [],
  productions: [],
  transfers: [],
  adjustments: [],
  payments: [],
  expenses: [],
  auditLogs: []
};

function sanitizeForFirestore(val) {
  if (val === undefined) return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (Array.isArray(val)) return val.map(v => sanitizeForFirestore(v));
  if (val && typeof val === 'object') {
    const out = {};
    for (const [k, v] of Object.entries(val)) {
      if (v !== undefined) out[k] = sanitizeForFirestore(v);
    }
    return out;
  }
  return val;
}

const memCache = new Map();
const CACHE_TTL_MS = 1000 * 60 * 30;

export const DB = {
  stats: { serverReads: 0, cacheHits: 0 },
  _cacheKey(col) { return `erp_v12_${col}`; },
  _tsKey(col) { return `erp_v12_ts_${col}`; },

  updateSyncBadge() {
    const el = document.getElementById('sync-badge');
    if (el) el.textContent = USE_FIREBASE ? `Reads: ${this.stats.serverReads}` : 'Local Fast';
  },

  async getAll(colName, forceRefresh = false) {
    if (!forceRefresh && memCache.has(colName)) {
      this.stats.cacheHits++;
      return JSON.parse(JSON.stringify(memCache.get(colName)));
    }
    const rawLocal = localStorage.getItem(this._cacheKey(colName));
    const ts = Number(localStorage.getItem(this._tsKey(colName)) || 0);
    if (!USE_FIREBASE) {
      let data = rawLocal ? JSON.parse(rawLocal) : JSON.parse(JSON.stringify(DEFAULT_DATA[colName] || []));
      if (!rawLocal) localStorage.setItem(this._cacheKey(colName), JSON.stringify(data));
      memCache.set(colName, data);
      return JSON.parse(JSON.stringify(data));
    }
    if (!forceRefresh && rawLocal && (Date.now() - ts) < CACHE_TTL_MS) {
      const data = JSON.parse(rawLocal);
      memCache.set(colName, data);
      this.stats.cacheHits++;
      this.updateSyncBadge();
      return JSON.parse(JSON.stringify(data));
    }
    const CLOUD_SETUP_FALLBACKS = ['settings', 'warehouses', 'paymentMethods', 'taxTiers', 'paymentTerms', 'customerTiers', 'expenseCategories'];
    const snap = await getDocs(collection(firestore, colName));
    this.stats.serverReads += Math.max(1, snap.docs.length);
    let docs = snap.docs.map(d => ({ id: d.id, ...d.data() }));
    if (docs.length === 0 && CLOUD_SETUP_FALLBACKS.includes(colName) && DEFAULT_DATA[colName]?.length) {
      docs = JSON.parse(JSON.stringify(DEFAULT_DATA[colName]));
    }
    memCache.set(colName, docs);
    try {
      localStorage.setItem(this._cacheKey(colName), JSON.stringify(docs));
      localStorage.setItem(this._tsKey(colName), String(Date.now()));
    } catch (_) {}
    this.updateSyncBadge();
    return JSON.parse(JSON.stringify(docs));
  },

  async save(colName, item) {
    const cleanId = String(item.id || `${colName.slice(0, 3)}_${Date.now()}_${Math.floor(Math.random() * 1000)}`).replace(/[\/#?[\]]/g, '_');
    const copy = sanitizeForFirestore({ ...item, id: cleanId });

    if (USE_FIREBASE) {
      await setDoc(doc(firestore, colName, copy.id), copy, { merge: true });
    }

    const list = memCache.has(colName) ? memCache.get(colName) : await this.getAll(colName);
    const idx = list.findIndex(x => x.id === copy.id);
    if (idx >= 0) list[idx] = copy; else list.push(copy);
    memCache.set(colName, list);
    try {
      localStorage.setItem(this._cacheKey(colName), JSON.stringify(list));
      localStorage.setItem(this._tsKey(colName), String(Date.now()));
    } catch (_) {}
    return copy;
  },

  async remove(colName, id) {
    if (USE_FIREBASE) {
      await deleteDoc(doc(firestore, colName, String(id)));
    }
    const list = (memCache.has(colName) ? memCache.get(colName) : await this.getAll(colName)).filter(x => x.id !== id);
    memCache.set(colName, list);
    try {
      localStorage.setItem(this._cacheKey(colName), JSON.stringify(list));
      localStorage.setItem(this._tsKey(colName), String(Date.now()));
    } catch (_) {}
  },

  clearCache() {
    memCache.clear();
    Object.keys(localStorage).forEach(k => { if (k.startsWith('erp_v12_ts_')) localStorage.removeItem(k); });
  },

  async forceSyncAll() {
    if (!USE_FIREBASE) return;
    this.clearCache();
    await Promise.all(Object.keys(DEFAULT_DATA).map(c => this.getAll(c, true)));
    this.updateSyncBadge();
  }
};
