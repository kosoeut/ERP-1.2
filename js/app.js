import { USE_FIREBASE } from './config/firebase-config.js';
import { DB } from './core/db.js';
import { Auth } from './core/auth.js';
import { Scanner } from './core/scanner.js';
import { i18n } from './core/i18n.js';
import { Utils } from './core/utils.js';

Utils.loadCachedBrand();

const MENU_GROUPS = [
  {
    id: 'cat_overview', icon: 'fa-chart-pie', perm: 'dashboard',
    items: [
      { id: 'dashboard', icon: 'fa-gauge-high', perm: 'dashboard', mod: './modules/reports.js', fn: 'renderDashboard', mobileBottom: true },
      { id: 'reports',   icon: 'fa-chart-line', perm: 'reports',   mod: './modules/reports.js', fn: 'renderReports',   mobileBottom: true }
    ]
  },
  {
    id: 'cat_sales', icon: 'fa-bag-shopping', perm: 'sales',
    items: [
      { id: 'sales',         icon: 'fa-file-invoice-dollar', perm: 'sales',      mod: './modules/sales.js',      fn: 'renderSales',        mobileBottom: true },
      { id: 'quotations',    icon: 'fa-file-signature',      perm: 'quotations', mod: './modules/sales.js',      fn: 'renderQuotations' },
      { id: 'deliveries',    icon: 'fa-truck-fast',          perm: 'deliveries', mod: './modules/deliveries.js', fn: 'renderDeliveries' },
      { id: 'sales_returns', icon: 'fa-rotate-left',         perm: 'sales',      mod: './modules/sales.js',      fn: 'renderSalesReturns' },
      { id: 'customers',     icon: 'fa-users',               perm: 'customers',  mod: './modules/sales.js',      fn: 'renderCustomers' }
    ]
  },
  {
    id: 'cat_purchase', icon: 'fa-cart-flatbed', perm: 'purchases',
    items: [
      { id: 'purchases',        icon: 'fa-truck-ramp-box',    perm: 'purchases', mod: './modules/purchases.js', fn: 'renderPurchases' },
      { id: 'purchase_returns', icon: 'fa-truck-arrow-right', perm: 'purchases', mod: './modules/purchases.js', fn: 'renderPurchaseReturns' },
      { id: 'suppliers',        icon: 'fa-handshake',         perm: 'suppliers', mod: './modules/purchases.js', fn: 'renderSuppliers' }
    ]
  },
  {
    id: 'cat_inventory', icon: 'fa-boxes-stacked', perm: 'inventory',
    items: [
      { id: 'products',    icon: 'fa-box-open',    perm: 'inventory', mod: './modules/inventory.js', fn: 'renderProducts',    mobileBottom: true },
      { id: 'inventory',   icon: 'fa-warehouse',   perm: 'inventory', mod: './modules/inventory.js', fn: 'renderStockList' },
      { id: 'transfers',   icon: 'fa-right-left',  perm: 'inventory', mod: './modules/inventory.js', fn: 'renderTransfers' },
      { id: 'adjustments', icon: 'fa-sliders',     perm: 'inventory', mod: './modules/inventory.js', fn: 'renderAdjustments' },
      { id: 'bom',         icon: 'fa-industry',    perm: 'bom',       mod: './modules/bom.js',       fn: 'renderBOM' }
    ]
  },
  {
    id: 'cat_consignment', icon: 'fa-people-carry-box', perm: 'consignment',
    items: [
      { id: 'consignment_in',  icon: 'fa-dolly',      perm: 'consignment', mod: './modules/consignment.js', fn: 'renderConsignmentIn' },
      { id: 'consignment_out', icon: 'fa-store',      perm: 'consignment', mod: './modules/consignment.js', fn: 'renderConsignmentOut' }
    ]
  },
  {
    id: 'cat_accounts', icon: 'fa-landmark', perm: 'accounts',
    items: [
      { id: 'accounts', icon: 'fa-money-bill-transfer', perm: 'accounts', mod: './modules/accounts.js', fn: 'renderAccounts', mobileBottom: true },
      { id: 'expenses', icon: 'fa-wallet',              perm: 'accounts', mod: './modules/accounts.js', fn: 'renderExpenses' }
    ]
  },
  {
    id: 'cat_settings', icon: 'fa-gear', perm: 'settings',
    items: [
      { id: 'set_company',    icon: 'fa-building',          perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'company' },
      { id: 'set_users',      icon: 'fa-user-shield',       perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'users' },
      { id: 'set_categories', icon: 'fa-sitemap',           perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'categories' },
      { id: 'set_exp_cats',   icon: 'fa-folder-tree',       perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'exp_cats' },
      { id: 'set_payments',   icon: 'fa-credit-card',       perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'payments' },
      { id: 'set_tax',        icon: 'fa-percent',           perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'tax' },
      { id: 'set_terms',      icon: 'fa-calendar-check',    perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'terms' },
      { id: 'set_tiers',      icon: 'fa-medal',             perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'tiers' },
      { id: 'set_promotions', icon: 'fa-tags',              perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'promotions' },
      { id: 'set_warehouses', icon: 'fa-map-location-dot',  perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'warehouses' },
      { id: 'set_print',      icon: 'fa-print',             perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'print' },
      { id: 'set_activity',   icon: 'fa-clock-rotate-left', perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'activity' },
      { id: 'set_backup',     icon: 'fa-database',          perm: 'settings', mod: './modules/settings.js', fn: 'renderSettings', tab: 'backup' }
    ]
  }
];

const FLAT_ROUTES = MENU_GROUPS.flatMap(g => g.items.map(i => ({ ...i, groupId: g.id })));
let openGroups = JSON.parse(localStorage.getItem('erp_open_groups_v12') || '["cat_overview","cat_sales"]');
let currentRoute = 'dashboard';
let deferredPrompt = null;

window.ERP = {
  currentEmployee: null,
  canEditDelete: () => window.ERP.currentEmployee?.canEditDelete !== false || (window.ERP.currentEmployee?.permissions || []).includes('all'),
  canViewCost: () => Auth.canViewCost(),
  canViewPnL: () => Auth.canViewPnL(),
  canViewMargin: () => Auth.canViewMargin(),
  closeModal: () => Utils.closeModal(),
  reloadHeader: () => initHeaderAndNav(),
  navigate: (id) => navigate(id),
  Scanner
};

function canAccess(perm) {
  const emp = window.ERP.currentEmployee;
  if (!emp) return false;
  return (emp.permissions || []).includes('all') || (emp.permissions || []).includes(perm);
}

async function initHeaderAndNav() {
  const settingsList = await DB.getAll('settings');
  const settings = settingsList[0] || {};
  Utils.applyBrandIdentity(settings);
  document.getElementById('db-mode-badge').textContent = USE_FIREBASE ? 'v1.2 Firebase Cloud' : 'v1.2 Local Fast';
  DB.updateSyncBadge();

  const curSel = document.getElementById('currency-switcher');
  const currencies = settings.currencies || [{ code: 'MMK', symbol: 'Ks', rate: 1 }];
  curSel.innerHTML = currencies.map(c => `<option value="${c.code}">${c.code}</option>`).join('');
  curSel.value = Utils.activeCurrency.code;
  curSel.onchange = () => {
    Utils.activeCurrency = currencies.find(c => c.code === curSel.value) || currencies[0];
    navigate(currentRoute);
  };

  if (window.ERP.currentEmployee) {
    document.getElementById('current-user-label').textContent = window.ERP.currentEmployee.name;
    document.getElementById('current-tier-label').textContent = window.ERP.currentEmployee.tier;
  }
  document.getElementById('lang-label').textContent = i18n.lang === 'my' ? 'EN' : 'မြန်မာ';
  renderNavs();
}

function renderNavs() {
  const buildAccordion = () => MENU_GROUPS.map(g => {
    const allowedItems = g.items.filter(i => canAccess(i.perm));
    if (!allowedItems.length) return '';
    const isOpen = openGroups.includes(g.id);
    return `
      <div class="nav-group">
        <button data-toggle-grp="${g.id}" class="nav-group-btn ${isOpen ? 'open' : ''}">
          <span class="flex items-center gap-2.5 truncate">
            <i class="fa-solid ${g.icon} grp-ico w-4 text-center"></i>
            <span class="truncate">${i18n.t(g.id)}</span>
          </span>
          <i class="fa-solid fa-chevron-${isOpen ? 'down' : 'right'} text-[11px] opacity-70"></i>
        </button>
        <div class="nav-group-items ${isOpen ? '' : 'hidden'}">
          ${allowedItems.map(r => `
            <div data-route="${r.id}" class="nav-item ${currentRoute === r.id ? 'active' : ''}">
              <i class="fa-solid ${r.icon} w-4 text-center"></i>
              <span class="truncate">${i18n.t(r.id)}</span>
            </div>`).join('')}
        </div>
      </div>`;
  }).join('');

  const html = buildAccordion();
  document.getElementById('desktop-nav').innerHTML = html;
  document.getElementById('mobile-drawer-nav').innerHTML = html;

  const bottomItems = FLAT_ROUTES.filter(r => r.mobileBottom && canAccess(r.perm)).slice(0, 5);
  document.getElementById('mobile-bottom-nav').innerHTML = bottomItems.map(r => `
    <button data-route="${r.id}" class="flex flex-col items-center gap-0.5 ${currentRoute === r.id ? 'text-blue-600 font-bold' : 'text-slate-500'}">
      <i class="fa-solid ${r.icon} text-base"></i>
      <span class="text-[10px]">${i18n.t(r.id).split(' ')[0]}</span>
    </button>`).join('');

  document.querySelectorAll('[data-toggle-grp]').forEach(btn => {
    btn.onclick = () => {
      const gid = btn.dataset.toggleGrp;
      openGroups = openGroups.includes(gid) ? openGroups.filter(x => x !== gid) : [...openGroups, gid];
      localStorage.setItem('erp_open_groups_v12', JSON.stringify(openGroups));
      renderNavs();
    };
  });

  document.querySelectorAll('[data-route]').forEach(el => {
    el.onclick = () => {
      document.getElementById('mobile-drawer').classList.add('hidden');
      navigate(el.dataset.route);
    };
  });
}

async function navigate(routeId) {
  const route = FLAT_ROUTES.find(r => r.id === routeId) || FLAT_ROUTES[0];
  if (!canAccess(route.perm)) return Utils.toast('Access denied for your user role', 'error');
  currentRoute = route.id;
  if (!openGroups.includes(route.groupId)) openGroups.push(route.groupId);
  document.getElementById('page-title').textContent = i18n.t(route.id);
  renderNavs();

  const main = document.getElementById('main-content');
  main.innerHTML = `<div class="p-10 text-center text-slate-400 text-sm"><i class="fa-solid fa-spinner fa-spin mr-2"></i>Loading...</div>`;

  try {
    const mod = await import(route.mod);
    if (typeof mod[route.fn] === 'function') {
      await mod[route.fn](main, route.tab);
      // Auto-attach Universal Table Sorting to every rendered list (#12)
      Utils.enableTableSort(main);
    } else {
      main.innerHTML = `<div class="card p-8 text-center text-slate-500">Module <strong>${route.fn}</strong> ready for next v1.2 part.</div>`;
    }
  } catch (err) {
    main.innerHTML = `<div class="card p-6 text-center text-rose-600 text-sm">Module error (${route.mod}): ${err.message}</div>`;
  }
}

// Global Quick Search (Ctrl+K) across Orders, Products, Customers & Suppliers
async function openGlobalSearch() {
  const [products, sales, purchases, customers, suppliers] = await Promise.all([
    DB.getAll('products'), DB.getAll('sales'), DB.getAll('purchases'), DB.getAll('customers'), DB.getAll('suppliers')
  ]);
  Utils.openModal('Global Quick Search (Ctrl+K)', `
    <div class="space-y-3">
      <input id="gs-input" class="input-field" placeholder="Search Invoice, PO, SKU, Product, Customer, Supplier..." autofocus />
      <div id="gs-results" class="max-h-80 overflow-y-auto divide-y text-xs"></div>
    </div>
  `, 'md');

  const input = document.getElementById('gs-input');
  const box = document.getElementById('gs-results');
  const run = () => {
    const q = input.value.trim().toLowerCase();
    if (!q) { box.innerHTML = `<p class="p-4 text-center text-slate-400">Type to search across all ERP records (0 server reads — uses local cache)</p>`; return; }
    const hits = [];
    products.filter(p => `${p.sku} ${p.name} ${p.barcode || ''}`.toLowerCase().includes(q)).slice(0, 5)
      .forEach(p => hits.push({ tag: 'Product', label: `${p.sku} — ${p.name}`, sub: Utils.formatMoney(p.price), route: 'products' }));
    sales.filter(s => `${s.invoiceNo} ${s.customerName}`.toLowerCase().includes(q)).slice(0, 5)
      .forEach(s => hits.push({ tag: 'Sales Order', label: `${s.invoiceNo} — ${s.customerName}`, sub: Utils.formatMoney(s.grandTotal), route: 'sales' }));
    purchases.filter(p => `${p.poNo} ${p.supplierName}`.toLowerCase().includes(q)).slice(0, 5)
      .forEach(p => hits.push({ tag: 'Purchase', label: `${p.poNo} — ${p.supplierName}`, sub: Utils.formatMoney(p.total), route: 'purchases' }));
    customers.filter(c => `${c.name} ${c.phone || ''}`.toLowerCase().includes(q)).slice(0, 4)
      .forEach(c => hits.push({ tag: 'Customer', label: c.name, sub: c.phone || '', route: 'customers' }));
    suppliers.filter(s => `${s.name} ${s.phone || ''}`.toLowerCase().includes(q)).slice(0, 4)
      .forEach(s => hits.push({ tag: 'Supplier', label: s.name, sub: s.phone || '', route: 'suppliers' }));

    box.innerHTML = !hits.length ? `<p class="p-4 text-center text-slate-400">No matches found.</p>` :
      hits.map(h => `
        <div data-gs-go="${h.route}" class="p-2.5 flex justify-between items-center hover:bg-blue-50 cursor-pointer">
          <div><span class="badge bg-blue-100 text-blue-700 mr-2">${h.tag}</span><strong>${h.label}</strong></div>
          <span class="font-semibold text-slate-500">${h.sub}</span>
        </div>`).join('');
    box.querySelectorAll('[data-gs-go]').forEach(el => el.onclick = () => { Utils.closeModal(); navigate(el.dataset.gsGo); });
  };
  input.oninput = run;
  run();
}

// Global UI Listeners
document.getElementById('lang-toggle').onclick = () => { i18n.toggle(); document.getElementById('lang-label').textContent = i18n.lang === 'my' ? 'EN' : 'မြန်မာ'; renderNavs(); navigate(currentRoute); };
document.getElementById('modal-close').onclick = () => Utils.closeModal();
document.getElementById('scanner-close').onclick = () => Scanner.close();
document.getElementById('mobile-menu-btn').onclick = () => document.getElementById('mobile-drawer').classList.remove('hidden');
document.getElementById('mobile-drawer-close').onclick = () => document.getElementById('mobile-drawer').classList.add('hidden');
document.getElementById('mobile-drawer-backdrop').onclick = () => document.getElementById('mobile-drawer').classList.add('hidden');
document.getElementById('btn-logout').onclick = () => Auth.logout();
document.getElementById('mobile-logout-btn').onclick = () => Auth.logout();
document.getElementById('btn-global-search').onclick = openGlobalSearch;
document.addEventListener('keydown', (e) => { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') { e.preventDefault(); openGlobalSearch(); } });

document.getElementById('btn-cloud-sync').onclick = async () => {
  const ico = document.getElementById('sync-icon');
  ico.classList.add('fa-spin');
  try {
    await DB.forceSyncAll();
    await initHeaderAndNav();
    await navigate(currentRoute);
    Utils.toast('Synced latest data from Cloud!');
  } catch (err) {
    Utils.toast(`Sync error: ${err.message}`, 'error');
  } finally {
    ico.classList.remove('fa-spin');
  }
};

if ('serviceWorker' in navigator) navigator.serviceWorker.register('./sw.js').catch(() => {});
window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault(); deferredPrompt = e;
  const btn = document.getElementById('btn-install-pwa');
  btn.classList.remove('hidden');
  btn.onclick = async () => { deferredPrompt.prompt(); await deferredPrompt.userChoice; btn.classList.add('hidden'); };
});

Auth.init(async (user) => {
  window.ERP.currentEmployee = user;
  await initHeaderAndNav();
  const startRoute = canAccess('dashboard') ? 'dashboard' : (FLAT_ROUTES.find(r => canAccess(r.perm))?.id || 'set_company');
  navigate(startRoute);
});