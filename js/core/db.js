import { USE_FIREBASE, firestore } from '../config/firebase-config.js';
import { collection, getDocs, doc, setDoc, deleteDoc } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";

// Only these structural config collections use safe defaults when Firestore is completely empty.
// Business master & transaction collections (products, customers, suppliers, sales, etc.) NEVER show demo data in Cloud mode.
const CLOUD_SETUP_FALLBACKS = [
  'settings',
  'warehouses',
  'paymentMethods',
  'taxTiers',
  'paymentTerms',
  'customerTiers',
  'expenseCategories'
];

const DEFAULT_DATA = {
  settings: [{
    id: 'main',
    companyName: 'My Company',
    phone: '',
    email: '',
    address: '',
    taxId: '',
    bankInfo: '',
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
      footerNote: 'Thank you for your business.',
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
    { id: 'wh_main', code: 'MAIN', name: 'Main Warehouse', location: '', phone: '' }
  ],
  productCategories: [
    { id: 'cat_1', name: 'Food & Beverage', level: 1, parentId: '' },
    { id: 'cat_1_1', name: 'Coffee & Tea', level: 2, parentId: 'cat_1' },
    { id: 'cat_1_1_1', name: 'Roasted Beans', level: 3, parentId: 'cat_1_1' }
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
    { id: 'pm_kpay', name: 'KBZPay', type: 'Mobile Wallet', accountNo: '', active: true },
    { id: 'pm_wave', name: 'WavePay', type: 'Mobile Wallet', accountNo: '', active: true },
    { id: 'pm_bank', name: 'Bank Transfer', type: 'Bank', accountNo: '', active: true },
    { id: 'pm_cred', name: 'Credit Account', type: 'Credit', accountNo: 'A/R-A/P', active: true }
  ],
  taxTiers: [
    { id: 'tx_0', name: 'Tax Exempt (0%)', rate: 0, inclusive: false, active: true },
    { id: 'tx_5', name: 'Commercial Tax (5%)', rate: 5, inclusive: false, active: true }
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
  // Demo records below are ONLY used when USE_FIREBASE = false (Local Demo Mode)
  products: [
    {
      id: 'p1', sku: 'RAW-COF', barcode: '8851001001', name: 'Roasted Coffee Beans (1kg)', image: '',
      catL1: 'cat_1', catL2: 'cat_1_1', catL3: 'cat_1_1_1', category: 'Food & Beverage > Coffee & Tea > Roasted Beans',
      type: 'standard', unit: 'kg', cost: 25000, price: 35000, minStock: 10,
      tierPrices: { ct_slv: 33500, ct_gld: 31500, ct_vip: 29500 },
      stock: { wh_main: 50 }, bom: [], laborCost: 0
    }
  ],
  customers: [
    { id: 'c1', code: 'CUST-001', name: 'Walk-in Customer', phone: '-', email: '', address: '', tierId: 'ct_reg', paymentTermId: 'pt_cod', totalSpent: 0 }
  ],
  suppliers: [
    { id: 's1', code: 'SUP-001', name: 'Default Supplier', contact: '', phone: '', email: '', address: '', paymentTermId: 'pt_cod' }
  ],
  promotions: [],
  employees: [
    {
      id: 'e1', email: 'admin@smartbiz.com', name: 'Admin Owner', phone: '',
      tier: 'Owner / Admin', department: 'Management', commissionPct: 0, active: true,
      canEditDelete: true, viewCostPrice: true, viewPnL: true, viewGPMargin: true, permissions: ['all']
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

const CACHE_PREFIX = USE_FIREBASE ? 'erp_v12_cloud_' : 'erp_v12_local_';
const TS_PREFIX = USE_FIREBASE ? 'erp_v12_cloud_ts_' : 'erp_v12_local_ts_';
const CACHE_TTL_MS = 1000 * 60 * 30; // 30 minutes warm cache to minimize Firestore reads
const memCache = new Map();

// Auto-purge legacy demo-polluted cache keys when switching to clean Cloud mode
if (USE_FIREBASE) {
  try {
    Object.keys(localStorage).forEach(k => {
      if (k.startsWith('erp_v12_') && !k.startsWith('erp_v12_cloud_')) {
        localStorage.removeItem(k);
      }
    });
  } catch (_) {}
}

export const DB = {
  stats: { serverReads: 0, cacheHits: 0 },
  _cacheKey(col) { return `${CACHE_PREFIX}${col}`; },
  _tsKey(col) { return `${TS_PREFIX}${col}`; },

  updateSyncBadge() {
    const el = document.getElementById('sync-badge');
    if (el) el.textContent = USE_FIREBASE ? `Reads: ${this.stats.serverReads}` : 'Local Fast';
  },

  async getAll(colName, forceRefresh = false) {
    // 1. In-Memory Session Cache (0 Server Reads)
    if (!forceRefresh && memCache.has(colName)) {
      this.stats.cacheHits++;
      return JSON.parse(JSON.stringify(memCache.get(colName)));
    }

    const rawLocal = localStorage.getItem(this._cacheKey(colName));
    const ts = Number(localStorage.getItem(this._tsKey(colName)) || 0);

    // Local Demo Mode (only when USE_FIREBASE = false)
    if (!USE_FIREBASE) {
      let data = rawLocal ? JSON.parse(rawLocal) : JSON.parse(JSON.stringify(DEFAULT_DATA[colName] || []));
      if (!rawLocal) localStorage.setItem(this._cacheKey(colName), JSON.stringify(data));
      memCache.set(colName, data);
      return JSON.parse(JSON.stringify(data));
    }

    // 2. Warm LocalStorage Cloud Cache within TTL (0 Server Reads)
    if (!forceRefresh && rawLocal && (Date.now() - ts) < CACHE_TTL_MS) {
      const data = JSON.parse(rawLocal);
      memCache.set(colName, data);
      this.stats.cacheHits++;
      this.updateSyncBadge();
      return JSON.parse(JSON.stringify(data));
    }

    // 3. Fetch Directly from Firebase Cloud Firestore
    const snap = await getDocs(collection(firestore, colName));
    this.stats.serverReads += Math.max(1, snap.docs.length);
    let docs = snap.docs.map(d => ({ id: d.id, ...d.data() }));

    // Only populate essential config dropdowns if Firestore collection is empty; NEVER inject demo products/customers/suppliers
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

    const current = memCache.has(colName) ? memCache.get(colName) : await this.getAll(colName);
    const list = [...current];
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
    const current = memCache.has(colName) ? memCache.get(colName) : await this.getAll(colName);
    const list = current.filter(x => x.id !== id);
    memCache.set(colName, list);
    try {
      localStorage.setItem(this._cacheKey(colName), JSON.stringify(list));
      localStorage.setItem(this._tsKey(colName), String(Date.now()));
    } catch (_) {}
  },

  clearCache() {
    memCache.clear();
    try {
      Object.keys(localStorage).forEach(k => {
        if (k.startsWith(CACHE_PREFIX) || k.startsWith(TS_PREFIX)) {
          localStorage.removeItem(k);
        }
      });
    } catch (_) {}
  },

  async forceSyncAll() {
    if (!USE_FIREBASE) return;
    this.clearCache();
    await Promise.all(Object.keys(DEFAULT_DATA).map(c => this.getAll(c, true)));
    this.updateSyncBadge();
  }
};
