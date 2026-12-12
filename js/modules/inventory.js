import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { BarcodeTool } from '../core/barcode.js';
import { Audit } from '../core/audit.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;
const canCost = () => window.ERP?.canViewCost ? window.ERP.canViewCost() : false;

/* =========================================================
   360° PRODUCT INSPECTOR (CLICK ANY PRODUCT ROW TO VIEW ALL)
   ========================================================= */
async function openProductInspector(prodId) {
  const [products, warehouses, tiers, layers, sales, purchases] = await Promise.all([
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('customerTiers'),
    DB.getAll('fifoLayers'), DB.getAll('sales'), DB.getAll('purchases')
  ]);
  const p = products.find(x => x.id === prodId);
  if (!p) return;

  const pLayers = layers.filter(l => l.productId === p.id && Number(l.remQty) > 0)
    .sort((a, b) => (a.date || '').localeCompare(b.date || ''));
  const totalStock = warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
  const fifoVal = pLayers.reduce((s, l) => s + (Number(l.remQty) * Number(l.unitCost)), 0);
  const recentSales = sales.filter(s => (s.items || []).some(i => i.productId === p.id)).slice(-5).reverse();
  const recentPOs = purchases.filter(po => (po.items || []).some(i => i.productId === p.id)).slice(-5).reverse();

  Utils.openModal(`360° Product Overview — ${p.sku}`, `
    <div class="space-y-4">
      <div class="flex flex-wrap gap-4 items-center p-4 bg-slate-50 rounded-xl border">
        ${p.image
          ? `<img src="${p.image}" class="w-20 h-20 rounded-xl object-cover border bg-white" />`
          : `<div class="w-20 h-20 rounded-xl bg-white border flex items-center justify-center text-slate-300 text-2xl"><i class="fa-solid fa-box"></i></div>`}
        <div class="flex-1 min-w-[200px]">
          <div class="flex flex-wrap items-center gap-2">
            <span class="font-mono text-xs font-bold text-blue-700">${p.sku}</span>
            <span class="badge bg-slate-200 text-slate-700"><i class="fa-solid fa-barcode mr-1"></i>${p.barcode || '-'}</span>
            ${p.type === 'bom' ? `<span class="badge bg-purple-100 text-purple-700">BOM Product</span>` : ''}
          </div>
          <h3 class="text-lg font-extrabold text-slate-900 mt-0.5">${p.name}</h3>
          <div class="text-xs text-slate-500 mt-0.5">${p.category || 'Uncategorized'} • Unit: ${p.unit} • Min Alert: ${p.minStock}</div>
          ${p.note ? `<div class="text-xs text-slate-600 mt-1 italic">${Utils.nl2br(p.note)}</div>` : ''}
        </div>
        <div class="text-right">
          <div class="text-xs text-slate-500">Base Selling Price</div>
          <div class="text-xl font-extrabold text-blue-600">${Utils.formatMoney(p.price)}</div>
          ${canCost() ? `<div class="text-xs text-slate-500">Latest Cost: <strong>${Utils.formatMoney(p.cost)}</strong></div>` : ''}
        </div>
      </div>

      <!-- Stock by Location -->
      <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
        <div class="p-3 rounded-xl bg-blue-50 border border-blue-200">
          <div class="text-[11px] font-semibold text-blue-700">Total All Locations</div>
          <div class="text-lg font-extrabold text-blue-900">${totalStock} ${p.unit}</div>
        </div>
        ${warehouses.map(w => `
          <div class="p-3 rounded-xl bg-white border">
            <div class="text-[11px] text-slate-500 truncate">${w.name}</div>
            <div class="text-lg font-bold ${Number(p.stock?.[w.id] || 0) <= 0 ? 'text-rose-500' : 'text-slate-800'}">${Number(p.stock?.[w.id] || 0)} ${p.unit}</div>
          </div>`).join('')}
      </div>

      <!-- Custom Tier Price List -->
      <div class="p-3 rounded-xl bg-indigo-50/50 border border-indigo-200 text-xs">
        <div class="font-bold text-indigo-900 mb-1.5">Customer Tier Pricing</div>
        <div class="flex flex-wrap gap-2">
          ${tiers.map(t => {
            const custom = Number(p.tierPrices?.[t.id]);
            const eff = custom > 0 ? custom : Math.round(p.price * (1 - t.discountPct / 100));
            return `<span class="badge bg-white border border-indigo-200 text-indigo-800">${t.name}: <strong class="ml-1">${Utils.formatMoney(eff)}</strong> ${custom > 0 ? '(Fixed)' : `(-${t.discountPct}%)`}</span>`;
          }).join('')}
        </div>
      </div>

      <!-- Active FIFO Cost Layers (Protected by Cost Permission) -->
      ${canCost() ? `
        <div class="card p-3">
          <div class="flex justify-between items-center mb-2">
            <span class="text-xs font-bold text-slate-700"><i class="fa-solid fa-layer-group text-emerald-600 mr-1"></i> Active FIFO Valuation Batches (${pLayers.length})</span>
            <span class="text-xs font-bold text-emerald-700">FIFO Value: ${Utils.formatMoney(fifoVal)}</span>
          </div>
          ${!pLayers.length ? `<p class="text-xs text-slate-400">No active FIFO layers recorded yet.</p>` : `
            <table class="w-full text-[11px] text-left">
              <thead class="bg-slate-50 border-b"><tr><th class="p-1.5">Date</th><th class="p-1.5">Ref / Source</th><th class="p-1.5">Warehouse</th><th class="p-1.5">Rem Qty</th><th class="p-1.5 text-right">Unit Cost</th><th class="p-1.5 text-right">Layer Value</th></tr></thead>
              <tbody class="divide-y">
                ${pLayers.map(l => {
                  const wh = warehouses.find(w => w.id === l.warehouseId);
                  return `<tr><td class="p-1.5">${l.date}</td><td class="p-1.5 font-mono">${l.refNo} (${l.source})</td><td class="p-1.5">${wh?.name || l.warehouseId}</td><td class="p-1.5 font-bold">${l.remQty} / ${l.origQty}</td><td class="p-1.5 text-right">${Utils.formatMoney(l.unitCost)}</td><td class="p-1.5 text-right font-bold">${Utils.formatMoney(l.remQty * l.unitCost)}</td></tr>`;
                }).join('')}
              </tbody>
            </table>`}
        </div>` : ''}

      <!-- Recent Activity Trail -->
      <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
        <div class="card p-3">
          <div class="font-bold mb-1.5 text-blue-700">Recent Sales (${recentSales.length})</div>
          ${!recentSales.length ? `<p class="text-slate-400">No sales yet.</p>` : recentSales.map(s => `<div class="py-1 border-b last:border-0 flex justify-between"><span><strong>${s.invoiceNo}</strong> • ${s.customerName}</span><span>${s.date}</span></div>`).join('')}
        </div>
        <div class="card p-3">
          <div class="font-bold mb-1.5 text-emerald-700">Recent Purchases (${recentPOs.length})</div>
          ${!recentPOs.length ? `<p class="text-slate-400">No purchases yet.</p>` : recentPOs.map(po => `<div class="py-1 border-b last:border-0 flex justify-between"><span><strong>${po.poNo}</strong> • ${po.supplierName}</span><span>${po.date}</span></div>`).join('')}
        </div>
      </div>
    </div>
  `, 'lg');
}

/* =========================================================
   1. PRODUCTS SETUP (3-LAYER CATEGORIES + IMAGE + SORTING)
   ========================================================= */
export async function renderProducts(container) {
  const [products, warehouses, tiers, categories, settingsList] = await Promise.all([
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('customerTiers'),
    DB.getAll('productCategories'), DB.getAll('settings')
  ]);
  const companyName = settingsList[0]?.companyName || 'SmartBiz ERP';
  const l1Cats = categories.filter(c => c.level === 1);

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-add-prod" class="btn-primary"><i class="fa-solid fa-plus"></i> Add Product</button>
        <button id="btn-exp-prod" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer">
          <i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}
          <input type="file" id="inp-imp-prod" accept=".xlsx,.xls,.csv" class="hidden" />
        </label>
      </div>
      <div class="flex flex-wrap gap-2">
        <select id="prod-cat-flt" class="input-field w-40 text-xs">
          <option value="">All Layer-1 Categories</option>
          ${l1Cats.map(c => `<option value="${c.id}">${c.name}</option>`).join('')}
        </select>
        <input id="prod-search" class="input-field w-48 sm:w-56 text-xs" placeholder="Search SKU, Barcode, Name..." />
      </div>
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr>
            <th class="p-3">Product</th>
            <th class="p-3">SKU / Barcode</th>
            <th class="p-3">3-Layer Category</th>
            ${canCost() ? `<th class="p-3">Cost</th>` : ''}
            <th class="p-3">Base Price</th>
            <th class="p-3">Total Stock</th>
            <th class="p-3 text-right">Actions</th>
          </tr>
        </thead>
        <tbody id="prod-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const drawRows = () => {
    const q = document.getElementById('prod-search').value.trim().toLowerCase();
    const l1 = document.getElementById('prod-cat-flt').value;
    const filtered = products.filter(p =>
      (!l1 || p.catL1 === l1) &&
      (!q || `${p.sku} ${p.barcode || ''} ${p.name} ${p.category || ''}`.toLowerCase().includes(q))
    );

    const tbody = document.getElementById('prod-tbody');
    tbody.innerHTML = !filtered.length
      ? `<tr><td colspan="7" class="p-8 text-center text-slate-400">No products found.</td></tr>`
      : filtered.map(p => {
          const totalStock = Object.values(p.stock || {}).reduce((a, b) => a + Number(b || 0), 0);
          const isLow = totalStock <= Number(p.minStock || 5);
          return `
            <tr class="clickable-row" data-inspect-p="${p.id}">
              <td class="p-3">
                <div class="flex items-center gap-2.5">
                  ${p.image
                    ? `<img src="${p.image}" class="prod-thumb shrink-0" />`
                    : `<div class="prod-thumb shrink-0 flex items-center justify-center text-slate-300"><i class="fa-solid fa-box"></i></div>`}
                  <div>
                    <div class="font-bold text-slate-800">${p.name}</div>
                    <div class="text-[11px] text-slate-400">Unit: ${p.unit} ${p.type === 'bom' ? '• <span class="text-purple-600 font-semibold">BOM</span>' : ''}</div>
                  </div>
                </div>
              </td>
              <td class="p-3 font-mono"><div class="font-semibold">${p.sku}</div><div class="text-slate-400 text-[11px]">${p.barcode || '-'}</div></td>
              <td class="p-3 text-slate-600 max-w-[200px]">${p.category || '-'}</td>
              ${canCost() ? `<td class="p-3" data-sort="${p.cost || 0}">${Utils.formatMoney(p.cost)}</td>` : ''}
              <td class="p-3 font-bold text-blue-600" data-sort="${p.price || 0}">${Utils.formatMoney(p.price)}</td>
              <td class="p-3" data-sort="${totalStock}"><span class="badge ${isLow ? 'bg-rose-100 text-rose-700' : 'bg-emerald-100 text-emerald-700'}">${totalStock} ${p.unit}</span></td>
              <td class="p-3 text-right whitespace-nowrap space-x-1">
                <button data-lbl="${p.id}" class="px-2 py-1 bg-slate-800 text-white rounded" title="Barcode Sticker"><i class="fa-solid fa-barcode"></i></button>
                ${canMod() ? `<button data-ed="${p.id}" class="text-blue-600 font-semibold px-1">${i18n.t('edit')}</button><button data-dl="${p.id}" class="text-rose-600 px-1">${i18n.t('delete')}</button>` : ''}
              </td>
            </tr>`;
        }).join('');

    tbody.querySelectorAll('[data-inspect-p]').forEach(tr => {
      tr.onclick = (e) => {
        if (e.target.closest('button, a, input, select')) return;
        openProductInspector(tr.dataset.inspectP);
      };
    });
    tbody.querySelectorAll('[data-lbl]').forEach(b => b.onclick = () => openLabelModal(products.find(x => x.id === b.dataset.lbl), companyName));
    tbody.querySelectorAll('[data-ed]').forEach(b => b.onclick = () => openProductModal(products.find(x => x.id === b.dataset.ed), warehouses, tiers, categories, container));
    tbody.querySelectorAll('[data-dl]').forEach(b => b.onclick = async () => {
      const p = products.find(x => x.id === b.dataset.dl);
      if (p && confirm(`Delete product "${p.name}"?`)) {
        await DB.remove('products', p.id);
        await Audit.log('PRODUCT_DELETED', 'inventory', `Deleted ${p.sku} - ${p.name}`);
        renderProducts(container);
      }
    });
  };

  document.getElementById('prod-search').oninput = drawRows;
  document.getElementById('prod-cat-flt').onchange = drawRows;
  document.getElementById('btn-add-prod').onclick = () => openProductModal(null, warehouses, tiers, categories, container);

  document.getElementById('btn-exp-prod').onclick = () => {
    const rows = products.map(p => {
      const row = { SKU: p.sku, Barcode: p.barcode || '', Name: p.name, CategoryPath: p.category || '', Type: p.type || 'standard', Unit: p.unit || 'pcs', MinStock: p.minStock || 5, ...(canCost() ? { Cost: p.cost || 0 } : {}), Price: p.price || 0 };
      tiers.forEach(t => { row[`Tier_${t.name}`] = p.tierPrices?.[t.id] || ''; });
      warehouses.forEach(w => { row[`WH_${w.code || w.id}`] = Number(p.stock?.[w.id] || 0); });
      return row;
    });
    ExcelTool.exportJSON(rows, `Products_Catalog_${Utils.today()}.xlsx`, 'Products');
  };

  document.getElementById('inp-imp-prod').onchange = (e) => {
    ExcelTool.importFile(e.target.files[0], async (rows) => {
      for (const r of rows) {
        if (!r.Name) continue;
        const tierPrices = {};
        tiers.forEach(t => { if (Number(r[`Tier_${t.name}`]) > 0) tierPrices[t.id] = Number(r[`Tier_${t.name}`]); });
        const stock = {};
        warehouses.forEach(w => { stock[w.id] = Number(r[`WH_${w.code || w.id}`] ?? r[w.name] ?? 0); });
        if (r.TotalStock && warehouses[0] && !Object.values(stock).some(v => v > 0)) stock[warehouses[0].id] = Number(r.TotalStock) || 0;
        const saved = await DB.save('products', {
          sku: String(r.SKU || `SKU-${Math.floor(1000 + Math.random() * 9000)}`),
          barcode: String(r.Barcode || BarcodeTool.generateCode()),
          name: String(r.Name).trim(), category: r.CategoryPath || r.Category || 'General',
          catL1: '', catL2: '', catL3: '',
          type: r.Type === 'bom' ? 'bom' : 'standard', unit: r.Unit || 'pcs',
          minStock: Number(r.MinStock) || 5, cost: Number(r.Cost) || 0, price: Number(r.Price) || 0,
          image: r.ImageURL || '', note: r.Note || '', tierPrices, stock, bom: [], laborCost: 0
        });
        for (const w of warehouses) {
          if (stock[w.id] > 0) await FIFO.addLayer({ productId: saved.id, warehouseId: w.id, qty: stock[w.id], unitCost: saved.cost, refNo: 'IMPORT', source: 'IMPORT' });
        }
      }
      renderProducts(container);
    });
  };

  drawRows();
}

function openProductModal(existing, warehouses, tiers, categories, container) {
  const isEdit = !!existing;
  const p = existing || {
    sku: '', barcode: '', name: '', catL1: '', catL2: '', catL3: '', category: '',
    type: 'standard', unit: 'pcs', minStock: 5, cost: 0, price: 0, image: '', note: '',
    tierPrices: {}, stock: {}, bom: [], laborCost: 0
  };
  let imageData = p.image || '';

  Utils.openModal(isEdit ? `Edit Product: ${p.name}` : 'Add Product (3-Layer Category)', `
    <form id="f-prod" class="space-y-3">
      <div class="flex flex-wrap items-center gap-4 p-3 bg-slate-50 rounded-xl border">
        <div id="p-img-prev" class="w-20 h-20 rounded-lg bg-white border flex items-center justify-center overflow-hidden shrink-0">
          ${imageData ? `<img src="${imageData}" class="w-full h-full object-cover" />` : `<i class="fa-solid fa-camera text-slate-300 text-2xl"></i>`}
        </div>
        <div class="flex-1 min-w-[200px] space-y-2">
          <label class="text-xs font-semibold block">Product Image</label>
          <div class="flex flex-wrap gap-2">
            <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-upload"></i> Upload Photo<input type="file" id="p-img-file" accept="image/*" class="hidden" /></label>
            <button type="button" id="p-img-clear" class="btn-secondary text-xs text-rose-600">Remove</button>
          </div>
          <input id="p-img-url" class="input-field text-xs" value="${imageData.startsWith('data:') ? '' : imageData}" placeholder="Or paste image URL" />
        </div>
      </div>

      <div class="grid grid-cols-2 md:grid-cols-3 gap-3">
        <div><label class="text-xs font-semibold">SKU *</label><input id="p-sku" class="input-field" value="${p.sku}" required></div>
        <div>
          <label class="text-xs font-semibold">Barcode</label>
          <div class="flex gap-1"><input id="p-bc" class="input-field flex-1" value="${p.barcode || ''}"><button type="button" id="btn-gen-bc" class="btn-secondary px-2"><i class="fa-solid fa-wand-magic-sparkles"></i></button></div>
        </div>
        <div><label class="text-xs font-semibold">Item Type</label>
          <select id="p-type" class="input-field"><option value="standard" ${p.type !== 'bom' ? 'selected' : ''}>Standard / Raw</option><option value="bom" ${p.type === 'bom' ? 'selected' : ''}>BOM Finished</option></select>
        </div>
      </div>

      <div><label class="text-xs font-semibold">Product Name *</label><input id="p-name" class="input-field" value="${p.name}" required></div>

      <!-- 3-Layer Cascading Category Selectors (#4) -->
      <div class="p-3 bg-blue-50/60 rounded-xl border border-blue-200">
        <div class="text-xs font-bold text-blue-900 mb-2"><i class="fa-solid fa-sitemap mr-1"></i> 3-Layer Product Category</div>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-2">
          <div><label class="text-[11px] font-semibold">Layer 1 (Main)</label><select id="p-c1" class="input-field text-xs"></select></div>
          <div><label class="text-[11px] font-semibold">Layer 2 (Sub)</label><select id="p-c2" class="input-field text-xs"></select></div>
          <div><label class="text-[11px] font-semibold">Layer 3 (Child)</label><select id="p-c3" class="input-field text-xs"></select></div>
        </div>
      </div>

      <div class="grid grid-cols-2 md:grid-cols-4 gap-3">
        <div><label class="text-xs font-semibold">Unit</label><input id="p-unit" class="input-field" value="${p.unit || 'pcs'}"></div>
        <div><label class="text-xs font-semibold">Min Stock Alert</label><input id="p-min" type="number" min="0" class="input-field" value="${p.minStock ?? 5}"></div>
        <div class="${canCost() ? '' : 'hidden'}"><label class="text-xs font-semibold">Unit Cost (FIFO Base)</label><input id="p-cost" type="number" min="0" class="input-field" value="${p.cost || 0}"></div>
        <div><label class="text-xs font-semibold">Base Selling Price</label><input id="p-price" type="number" min="0" class="input-field" value="${p.price || 0}"></div>
      </div>

      <div class="p-3 bg-indigo-50/70 rounded-xl border border-indigo-200">
        <div class="text-xs font-bold text-indigo-800 mb-2">Custom Tier Price List (Optional)</div>
        <div class="grid grid-cols-2 md:grid-cols-4 gap-2">
          ${tiers.map(t => `<div><label class="text-[11px] font-semibold text-slate-600">${t.name} (-${t.discountPct}%)</label><input type="number" min="0" data-tp="${t.id}" class="input-field text-xs py-1" value="${p.tierPrices?.[t.id] || ''}" placeholder="Auto"></div>`).join('')}
        </div>
      </div>

      ${!isEdit ? `
        <div class="p-3 bg-slate-50 rounded-xl border">
          <div class="text-xs font-bold text-slate-700 mb-2">Initial Opening Stock (Creates Opening FIFO Layers)</div>
          <div class="grid grid-cols-2 md:grid-cols-3 gap-2">
            ${warehouses.map(w => `<div><label class="text-[11px] font-semibold text-slate-500">${w.name}</label><input type="number" min="0" data-open-wh="${w.id}" class="input-field text-xs py-1" value="0"></div>`).join('')}
          </div>
        </div>` : ''}

      <div><label class="text-xs font-semibold">Specifications / Remarks (Paragraph)</label><textarea id="p-note" rows="2" class="input-field">${p.note || ''}</textarea></div>

      <div class="flex justify-end gap-2 pt-2 border-t">
        <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
        <button type="submit" class="btn-primary">Save Product</button>
      </div>
    </form>
  `);

  // Cascading 3-Layer Category Logic
  const c1El = document.getElementById('p-c1');
  const c2El = document.getElementById('p-c2');
  const c3El = document.getElementById('p-c3');

  c1El.innerHTML = `<option value="">-- Select L1 --</option>` + categories.filter(c => c.level === 1).map(c => `<option value="${c.id}" ${c.id === p.catL1 ? 'selected' : ''}>${c.name}</option>`).join('');
  const syncL2 = (keepL2 = '') => {
    const l2s = categories.filter(c => c.level === 2 && c.parentId === c1El.value);
    c2El.innerHTML = `<option value="">-- Select L2 --</option>` + l2s.map(c => `<option value="${c.id}" ${c.id === keepL2 ? 'selected' : ''}>${c.name}</option>`).join('');
    syncL3(keepL2 ? p.catL3 : '');
  };
  const syncL3 = (keepL3 = '') => {
    const l3s = categories.filter(c => c.level === 3 && c.parentId === c2El.value);
    c3El.innerHTML = `<option value="">-- Select L3 --</option>` + l3s.map(c => `<option value="${c.id}" ${c.id === keepL3 ? 'selected' : ''}>${c.name}</option>`).join('');
  };
  c1El.onchange = () => syncL2('');
  c2El.onchange = () => syncL3('');
  syncL2(p.catL2);

  document.getElementById('p-img-file').onchange = async (e) => {
    imageData = await Utils.compressImage(e.target.files[0], 320, 0.78);
    document.getElementById('p-img-url').value = '';
    document.getElementById('p-img-prev').innerHTML = `<img src="${imageData}" class="w-full h-full object-cover" />`;
  };
  document.getElementById('p-img-url').oninput = (e) => { if (e.target.value.trim()) { imageData = e.target.value.trim(); document.getElementById('p-img-prev').innerHTML = `<img src="${imageData}" class="w-full h-full object-cover" />`; } };
  document.getElementById('p-img-clear').onclick = () => { imageData = ''; document.getElementById('p-img-url').value = ''; document.getElementById('p-img-prev').innerHTML = `<i class="fa-solid fa-camera text-slate-300 text-2xl"></i>`; };
  document.getElementById('btn-gen-bc').onclick = () => { document.getElementById('p-bc').value = BarcodeTool.generateCode(); };

  document.getElementById('f-prod').onsubmit = async (e) => {
    e.preventDefault();
    const tierPrices = {};
    document.querySelectorAll('[data-tp]').forEach(el => { if (Number(el.value) > 0) tierPrices[el.dataset.tp] = Number(el.value); });
    const stock = isEdit ? { ...(p.stock || {}) } : {};
    if (!isEdit) document.querySelectorAll('[data-open-wh]').forEach(el => { stock[el.dataset.openWh] = Number(el.value) || 0; });

    const pathNames = [c1El.value, c2El.value, c3El.value].map(id => categories.find(x => x.id === id)?.name).filter(Boolean);
    const unitCost = canCost() ? (Number(document.getElementById('p-cost').value) || 0) : Number(p.cost || 0);

    const saved = await DB.save('products', {
      ...p,
      sku: document.getElementById('p-sku').value.trim(),
      barcode: document.getElementById('p-bc').value.trim() || BarcodeTool.generateCode(),
      name: document.getElementById('p-name').value.trim(),
      catL1: c1El.value, catL2: c2El.value, catL3: c3El.value,
      category: pathNames.join(' > ') || p.category || 'General',
      type: document.getElementById('p-type').value,
      unit: document.getElementById('p-unit').value.trim() || 'pcs',
      minStock: Number(document.getElementById('p-min').value) || 0,
      cost: unitCost,
      price: Number(document.getElementById('p-price').value) || 0,
      image: imageData,
      note: document.getElementById('p-note').value.trim(),
      tierPrices, stock
    });

    if (!isEdit) {
      for (const w of warehouses) {
        if (stock[w.id] > 0) {
          await FIFO.addLayer({ productId: saved.id, warehouseId: w.id, qty: stock[w.id], unitCost, refNo: 'OPENING', source: 'OPENING' });
        }
      }
    }
    await Audit.log(isEdit ? 'PRODUCT_UPDATED' : 'PRODUCT_CREATED', 'inventory', `${saved.sku} - ${saved.name}`);
    Utils.closeModal(); Utils.toast('Product saved!'); renderProducts(container);
  };
}

function openLabelModal(product, companyName) {
  if (!product) return;
  Utils.openModal(`Print Barcode Stickers: ${product.name}`, `
    <div class="space-y-4">
      <div class="text-center p-4 bg-slate-50 rounded-xl border">
        <div class="text-xs font-bold">${companyName}</div>
        <div class="text-sm font-semibold">${product.name}</div>
        <svg id="preview-bc" class="mx-auto my-2"></svg>
        <div class="text-xs font-bold text-blue-600">${Utils.formatMoney(product.price)}</div>
      </div>
      <div class="grid grid-cols-2 gap-3">
        <div><label class="text-xs font-semibold">Sticker Qty</label><input id="lbl-qty" type="number" min="1" max="100" value="6" class="input-field" /></div>
        <div class="flex items-end pb-2"><label class="flex items-center gap-2 text-xs font-semibold"><input id="lbl-price" type="checkbox" checked /> Show Price</label></div>
      </div>
      <div class="flex justify-end gap-2">
        <button onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
        <button id="btn-do-lbl" class="btn-primary"><i class="fa-solid fa-print"></i> Print Stickers</button>
      </div>
    </div>`, 'md');
  if (window.JsBarcode) try { JsBarcode('#preview-bc', product.barcode || product.sku, { format: 'CODE128', width: 1.7, height: 42, fontSize: 12 }); } catch (_) {}
  document.getElementById('btn-do-lbl').onclick = () => BarcodeTool.printLabels(product, document.getElementById('lbl-qty').value, companyName, document.getElementById('lbl-price').checked);
}

/* =========================================================
   2. FULL FIFO VALUATION & MULTI-LOCATION STOCK LIST (#2)
   ========================================================= */
export async function renderStockList(container) {
  const [products, warehouses, tiers, valRep, settingsList] = await Promise.all([
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('customerTiers'),
    FIFO.getValuationReport(), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const totalRetailVal = valRep.byProduct.reduce((s, p) => s + Number(p.retailValue || 0), 0);
  const lowCount = products.filter(p => warehouses.reduce((a, w) => a + Number(p.stock?.[w.id] || 0), 0) <= Number(p.minStock || 5)).length;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Total SKUs / FIFO Layers</p><p class="text-xl font-bold text-slate-800">${products.length} <span class="text-xs text-slate-400">(${valRep.activeLayers.length} batches)</span></p></div>
      ${canCost()
        ? `<div class="kpi-card"><p class="text-xs text-slate-500">Total FIFO Inventory Value</p><p class="text-xl font-bold text-blue-600">${Utils.formatMoney(valRep.grandFifoValue)}</p></div>`
        : `<div class="kpi-card"><p class="text-xs text-slate-500">Valuation Method</p><p class="text-lg font-bold text-blue-600">FIFO Active</p></div>`}
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Retail Value</p><p class="text-xl font-bold text-emerald-600">${Utils.formatMoney(totalRetailVal)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Low Stock Alerts</p><p class="text-xl font-bold text-rose-600">${lowCount}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-pr-fifo" class="btn-primary text-xs bg-slate-800"><i class="fa-solid fa-print"></i> Print FIFO Valuation</button>
        <button id="btn-exp-stk" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export FIFO &amp; Stock</button>
        <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import Stock<input type="file" id="inp-imp-stk" accept=".xlsx,.csv" class="hidden" /></label>
        <label class="flex items-center gap-1.5 text-xs font-semibold px-2"><input id="chk-low-only" type="checkbox" /> Low Stock Only</label>
      </div>
      <input id="stk-search" class="input-field w-56 text-xs" placeholder="Search SKU, Product, Category..." />
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr>
            <th class="p-3">Product (Click for FIFO Batches)</th>
            ${canCost() ? `<th class="p-3 text-right">FIFO Avg Cost</th>` : ''}
            <th class="p-3 text-right">Base Price</th>
            ${warehouses.map(w => `<th class="p-3 text-center">${w.code || w.name}</th>`).join('')}
            <th class="p-3 text-right">Total Qty</th>
            ${canCost() ? `<th class="p-3 text-right">FIFO Value</th>` : ''}
          </tr>
        </thead>
        <tbody id="stk-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const drawStock = () => {
    const q = document.getElementById('stk-search').value.trim().toLowerCase();
    const lowOnly = document.getElementById('chk-low-only').checked;

    const list = products.filter(p => {
      const sum = warehouses.reduce((a, w) => a + Number(p.stock?.[w.id] || 0), 0);
      if (lowOnly && sum > Number(p.minStock || 5)) return false;
      return !q || `${p.sku} ${p.name} ${p.category || ''}`.toLowerCase().includes(q);
    });

    const tbody = document.getElementById('stk-tbody');
    tbody.innerHTML = list.map(p => {
      const sum = warehouses.reduce((a, w) => a + Number(p.stock?.[w.id] || 0), 0);
      const vp = valRep.byProduct.find(x => x.productId === p.id) || { fifoAvgCost: p.cost, fifoValue: sum * p.cost, layerCount: 0 };
      const isLow = sum <= Number(p.minStock || 5);
      return `
        <tr class="clickable-row" data-insp-s="${p.id}">
          <td class="p-3">
            <div class="flex items-center gap-2">
              ${p.image ? `<img src="${p.image}" class="prod-thumb" />` : `<div class="prod-thumb flex items-center justify-center text-slate-300"><i class="fa-solid fa-box"></i></div>`}
              <div><strong>${p.name}</strong><div class="font-mono text-[10px] text-slate-400">${p.sku} • ${vp.layerCount} FIFO batch(es)</div></div>
            </div>
          </td>
          ${canCost() ? `<td class="p-3 text-right" data-sort="${vp.fifoAvgCost}">${Utils.formatMoney(vp.fifoAvgCost)}</td>` : ''}
          <td class="p-3 text-right font-semibold text-blue-600" data-sort="${p.price}">${Utils.formatMoney(p.price)}</td>
          ${warehouses.map(w => { const qty = Number(p.stock?.[w.id] || 0); return `<td class="p-3 text-center font-semibold ${qty <= 0 ? 'text-rose-400' : ''}" data-sort="${qty}">${qty}</td>`; }).join('')}
          <td class="p-3 text-right font-bold ${isLow ? 'text-rose-600' : 'text-emerald-700'}" data-sort="${sum}">${sum} ${p.unit}</td>
          ${canCost() ? `<td class="p-3 text-right font-bold" data-sort="${vp.fifoValue}">${Utils.formatMoney(vp.fifoValue)}</td>` : ''}
        </tr>`;
    }).join('');

    tbody.querySelectorAll('[data-insp-s]').forEach(tr => tr.onclick = () => openProductInspector(tr.dataset.inspS));
  };

  document.getElementById('stk-search').oninput = drawStock;
  document.getElementById('chk-low-only').onchange = drawStock;

  document.getElementById('btn-pr-fifo').onclick = () => {
    const bodyHTML = `<table><thead><tr><th>SKU</th><th>Product</th><th style="text-align:right;">Total Qty</th>${canCost() ? `<th style="text-align:right;">FIFO Avg Cost</th><th style="text-align:right;">FIFO Value</th>` : `<th style="text-align:right;">Retail Value</th>`}</tr></thead><tbody>
      ${valRep.byProduct.map(p => `<tr><td>${p.sku}</td><td>${p.name}</td><td style="text-align:right;">${p.qty}</td>${canCost() ? `<td style="text-align:right;">${Utils.formatMoney(p.fifoAvgCost)}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney(p.fifoValue)}</td>` : `<td style="text-align:right;">${Utils.formatMoney(p.retailValue)}</td>`}</tr>`).join('')}
    </tbody></table>`;
    Utils.printDocument({
      title: 'FIFO INVENTORY VALUATION REPORT', docNo: `FIFO-${Utils.today()}`, date: Utils.today(),
      partyTitle: 'Valuation Summary', partyName: `${products.length} SKUs across ${warehouses.length} Locations`,
      bodyHTML,
      totalsHTML: canCost() ? `<div style="font-size:15px;font-weight:800;">TOTAL FIFO VALUE: ${Utils.formatMoney(valRep.grandFifoValue)}</div><div>Retail Value: ${Utils.formatMoney(totalRetailVal)}</div>` : `<div>Total Retail Value: ${Utils.formatMoney(totalRetailVal)}</div>`,
      settings, forceA4: true
    });
  };

  document.getElementById('btn-exp-stk').onclick = () => {
    const rows = products.map(p => {
      const vp = valRep.byProduct.find(x => x.productId === p.id) || {};
      const row = { SKU: p.sku, Name: p.name, Category: p.category || '', ...(canCost() ? { FIFO_AvgCost: Math.round(vp.fifoAvgCost || p.cost), FIFO_Value: Math.round(vp.fifoValue || 0) } : {}), BasePrice: p.price };
      tiers.forEach(t => { row[`Tier_${t.name}`] = p.tierPrices?.[t.id] || Math.round(p.price * (1 - t.discountPct / 100)); });
      warehouses.forEach(w => { row[w.name] = Number(p.stock?.[w.id] || 0); });
      row.TotalStock = vp.qty || 0;
      return row;
    });
    ExcelTool.exportJSON(rows, `FIFO_Inventory_Valuation_${Utils.today()}.xlsx`, 'FIFO_Valuation');
  };

  document.getElementById('inp-imp-stk').onchange = (e) => {
    ExcelTool.importFile(e.target.files[0], async (rows) => {
      for (const r of rows) {
        const prod = products.find(p => p.sku === String(r.SKU || '').trim());
        if (!prod) continue;
        if (r.BasePrice !== undefined) prod.price = Number(r.BasePrice) || prod.price;
        for (const w of warehouses) {
          if (r[w.name] !== undefined) {
            const newQ = Number(r[w.name]) || 0;
            const oldQ = Number(prod.stock?.[w.id] || 0);
            prod.stock = prod.stock || {};
            prod.stock[w.id] = newQ;
            if (newQ > oldQ) await FIFO.addLayer({ productId: prod.id, warehouseId: w.id, qty: newQ - oldQ, unitCost: prod.cost, refNo: 'STK-IMP', source: 'IMPORT' });
            else if (newQ < oldQ) await FIFO.consume({ productId: prod.id, warehouseId: w.id, qty: oldQ - newQ, fallbackCost: prod.cost });
          }
        }
        await DB.save('products', prod);
      }
      renderStockList(container);
    });
  };

  drawStock();
}

/* =========================================================
   3. STOCK TRANSFERS (FIFO SYNC + 360° INSPECTOR + EDIT/DEL)
   ========================================================= */
export async function renderTransfers(container) {
  const [transfers, products, warehouses, settingsList] = await Promise.all([
    DB.getAll('transfers'), DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 mb-4">
      <button id="btn-new-tr" class="btn-primary"><i class="fa-solid fa-right-left"></i> New Stock Transfer</button>
      <button id="btn-exp-tr" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
      <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-tr" accept=".xlsx,.csv" class="hidden" /></label>
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr><th class="p-3">Ref No</th><th class="p-3">Date</th><th class="p-3">Product</th><th class="p-3">Route (From → To)</th><th class="p-3">Qty</th><th class="p-3">Remarks</th><th class="p-3 text-right">Actions</th></tr>
        </thead>
        <tbody class="divide-y">
          ${!transfers.length ? `<tr><td colspan="7" class="p-8 text-center text-slate-400">No stock transfers recorded.</td></tr>` :
            transfers.slice().reverse().map(t => `
              <tr class="clickable-row" data-insp-tr="${t.id}">
                <td class="p-3 font-mono font-bold">${t.transferNo || t.id}</td>
                <td class="p-3">${t.date}</td>
                <td class="p-3 font-semibold">${t.productName}</td>
                <td class="p-3"><span class="badge bg-slate-100 text-slate-700">${t.fromName}</span> → <span class="badge bg-blue-50 text-blue-700">${t.toName}</span></td>
                <td class="p-3 font-bold text-blue-600" data-sort="${t.qty}">${t.qty}</td>
                <td class="p-3 text-slate-500 max-w-[180px] truncate">${t.note || '-'}</td>
                <td class="p-3 text-right whitespace-nowrap space-x-1">
                  <button data-pr-tr="${t.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
                  ${canMod() ? `<button data-ed-tr="${t.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-tr="${t.id}" class="text-rose-600 px-1">Delete</button>` : ''}
                </td>
              </tr>`).join('')}
        </tbody>
      </table>
    </div>
  `;

  const applyDelta = async (prodId, fromId, toId, qty) => {
    const allProds = await DB.getAll('products');
    const p = allProds.find(x => x.id === prodId);
    if (!p) return;
    p.stock = p.stock || {};
    p.stock[fromId] = Number(p.stock[fromId] || 0) - qty;
    p.stock[toId] = Number(p.stock[toId] || 0) + qty;
    await DB.save('products', p);
  };

  const openTrModal = (existing = null) => {
    const t = existing || { date: Utils.today(), productId: products[0]?.id, fromId: warehouses[0]?.id, toId: warehouses[1]?.id || warehouses[0]?.id, qty: 1, note: '' };
    Utils.openModal(existing ? `Edit Transfer: ${t.transferNo}` : 'New Stock Transfer (FIFO Cost Preserved)', `
      <form id="f-tr" class="space-y-3">
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Date</label><input id="tr-date" type="date" class="input-field" value="${t.date}" required></div>
          <div><label class="text-xs font-semibold">Product</label><select id="tr-prod" class="input-field">${products.map(p => `<option value="${p.id}" ${p.id === t.productId ? 'selected' : ''}>${p.name} (${p.sku})</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">From Warehouse</label><select id="tr-from" class="input-field">${warehouses.map(w => `<option value="${w.id}" ${w.id === t.fromId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">To Warehouse</label><select id="tr-to" class="input-field">${warehouses.map(w => `<option value="${w.id}" ${w.id === t.toId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
        </div>
        <div id="tr-avail" class="text-xs font-semibold text-blue-700 bg-blue-50 px-3 py-2 rounded-lg"></div>
        <div><label class="text-xs font-semibold">Quantity</label><input id="tr-qty" type="number" min="1" class="input-field" value="${t.qty}" required></div>
        <div><label class="text-xs font-semibold">Transfer Remarks / Instructions (Paragraph)</label><textarea id="tr-note" rows="3" class="input-field">${t.note || ''}</textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t"><button type="submit" class="btn-primary">Confirm Transfer</button></div>
      </form>`, 'md');

    const upd = () => {
      const p = products.find(x => x.id === document.getElementById('tr-prod').value);
      const fid = document.getElementById('tr-from').value;
      const avail = Number(p?.stock?.[fid] || 0) + (existing && existing.productId === p?.id && existing.fromId === fid ? Number(existing.qty) : 0);
      document.getElementById('tr-avail').textContent = `Available stock in source warehouse: ${avail} ${p?.unit || ''}`;
    };
    document.getElementById('tr-prod').onchange = upd;
    document.getElementById('tr-from').onchange = upd;
    upd();

    document.getElementById('f-tr').onsubmit = async (e) => {
      e.preventDefault();
      const prodId = document.getElementById('tr-prod').value;
      const fromId = document.getElementById('tr-from').value;
      const toId = document.getElementById('tr-to').value;
      const qty = Number(document.getElementById('tr-qty').value);
      if (fromId === toId) return Utils.toast('Source and destination must differ', 'error');

      if (existing) {
        await applyDelta(existing.productId, existing.toId, existing.fromId, Number(existing.qty));
        await FIFO.reverseConsumption(existing.fifoBreakdown || []);
        await FIFO.removeByRef(existing.transferNo);
      }

      const freshProds = await DB.getAll('products');
      const prod = freshProds.find(x => x.id === prodId);
      if (Number(prod?.stock?.[fromId] || 0) < qty) return Utils.toast('Insufficient stock in source warehouse', 'error');

      const transferNo = existing?.transferNo || Utils.genDocNo('TRF');
      await applyDelta(prodId, fromId, toId, qty);
      const fifoRes = await FIFO.transfer({ productId: prodId, fromId, toId, qty, refNo: transferNo, fallbackCost: prod.cost });

      await DB.save('transfers', {
        ...(existing || {}),
        transferNo, date: document.getElementById('tr-date').value,
        productId: prodId, productName: prod.name,
        fromId, fromName: warehouses.find(w => w.id === fromId)?.name || fromId,
        toId, toName: warehouses.find(w => w.id === toId)?.name || toId,
        qty, fifoCost: fifoRes.totalCost, fifoBreakdown: fifoRes.breakdown,
        note: document.getElementById('tr-note').value.trim()
      });
      await Audit.log(existing ? 'TRANSFER_EDITED' : 'TRANSFER_CREATED', 'inventory', `${transferNo}: ${prod.name} (${qty})`);
      Utils.closeModal(); Utils.toast(`Transfer ${transferNo} saved!`); renderTransfers(container);
    };
  };

  document.getElementById('btn-new-tr').onclick = () => openTrModal();
  document.getElementById('btn-exp-tr').onclick = () => ExcelTool.exportJSON(transfers, `Stock_Transfers_${Utils.today()}.xlsx`, 'Transfers');
  document.getElementById('inp-imp-tr').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const p = products.find(x => x.sku === r.SKU || x.name === r.ProductName);
      const fw = warehouses.find(w => w.name === r.FromWarehouse || w.code === r.FromWarehouse);
      const tw = warehouses.find(w => w.name === r.ToWarehouse || w.code === r.ToWarehouse);
      const qty = Number(r.Qty) || 0;
      if (p && fw && tw && qty > 0 && fw.id !== tw.id) {
        const transferNo = Utils.genDocNo('TRF');
        await applyDelta(p.id, fw.id, tw.id, qty);
        const fifoRes = await FIFO.transfer({ productId: p.id, fromId: fw.id, toId: tw.id, qty, refNo: transferNo, fallbackCost: p.cost });
        await DB.save('transfers', { transferNo, date: r.Date || Utils.today(), productId: p.id, productName: p.name, fromId: fw.id, fromName: fw.name, toId: tw.id, toName: tw.name, qty, fifoCost: fifoRes.totalCost, fifoBreakdown: fifoRes.breakdown, note: r.Note || 'Excel Import' });
      }
    }
    renderTransfers(container);
  });

  container.querySelectorAll('[data-insp-tr]').forEach(tr => tr.onclick = (e) => {
    if (e.target.closest('button')) return;
    const t = transfers.find(x => x.id === tr.dataset.inspTr);
    if (!t) return;
    Utils.openModal(`Transfer Status — ${t.transferNo}`, `
      <div class="space-y-3 text-xs">
        <div class="p-3 bg-emerald-50 border border-emerald-200 rounded-xl flex justify-between items-center">
          <span class="font-bold text-emerald-800"><i class="fa-solid fa-circle-check mr-1"></i> Completed &amp; FIFO Layers Transferred</span>
          <span class="font-mono">${t.date}</span>
        </div>
        <div class="grid grid-cols-2 gap-3 p-3 bg-slate-50 rounded-xl border">
          <div><span class="text-slate-400 block">Product</span><strong>${t.productName}</strong></div>
          <div><span class="text-slate-400 block">Transferred Qty</span><strong class="text-blue-700 text-sm">${t.qty}</strong></div>
          <div><span class="text-slate-400 block">From Warehouse</span><strong>${t.fromName}</strong></div>
          <div><span class="text-slate-400 block">To Warehouse</span><strong>${t.toName}</strong></div>
        </div>
        ${canCost() && t.fifoCost ? `<div class="p-2.5 bg-blue-50 rounded-lg">Transferred FIFO Cost Value: <strong>${Utils.formatMoney(t.fifoCost)}</strong></div>` : ''}
        <div class="p-3 border rounded-xl"><span class="text-slate-400 block mb-1">Remarks</span>${Utils.nl2br(t.note || 'No remarks')}</div>
      </div>`, 'md');
  });
  container.querySelectorAll('[data-ed-tr]').forEach(b => b.onclick = () => openTrModal(transfers.find(x => x.id === b.dataset.edTr)));
  container.querySelectorAll('[data-dl-tr]').forEach(b => b.onclick = async () => {
    const tr = transfers.find(x => x.id === b.dataset.dlTr);
    if (!tr || !confirm(`Delete transfer ${tr.transferNo} and reverse FIFO & stock?`)) return;
    await applyDelta(tr.productId, tr.toId, tr.fromId, Number(tr.qty));
    await FIFO.reverseConsumption(tr.fifoBreakdown || []);
    await FIFO.removeByRef(tr.transferNo);
    await DB.remove('transfers', tr.id);
    Utils.toast('Transfer reversed & deleted!'); renderTransfers(container);
  });
  container.querySelectorAll('[data-pr-tr]').forEach(b => b.onclick = () => {
    const tr = transfers.find(x => x.id === b.dataset.prTr);
    Utils.printDocument({
      title: 'STOCK TRANSFER NOTE', docNo: tr.transferNo || tr.id, date: tr.date, statusBadge: 'COMPLETED',
      partyTitle: 'Transfer Route', partyName: `${tr.fromName}  →  ${tr.toName}`, partyMeta: Utils.nl2br(tr.note || ''),
      bodyHTML: `<table><thead><tr><th>Product</th><th>From</th><th>To</th><th style="text-align:right;">Qty</th></tr></thead><tbody><tr><td>${tr.productName}</td><td>${tr.fromName}</td><td>${tr.toName}</td><td style="text-align:right;font-weight:700;">${tr.qty}</td></tr></tbody></table>`,
      settings, forceA4: true
    });
  });
}

/* =========================================================
   4. STOCK ADJUSTMENTS (FIFO SYNC + EDIT/DELETE REVERSAL)
   ========================================================= */
export async function renderAdjustments(container) {
  const [adjustments, products, warehouses] = await Promise.all([
    DB.getAll('adjustments'), DB.getAll('products'), DB.getAll('warehouses')
  ]);

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 mb-4">
      <button id="btn-new-adj" class="btn-primary"><i class="fa-solid fa-sliders"></i> New Stock Adjustment</button>
      <button id="btn-exp-adj" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
      <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-adj" accept=".xlsx,.csv" class="hidden" /></label>
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr><th class="p-3">Ref No</th><th class="p-3">Date</th><th class="p-3">Warehouse</th><th class="p-3">Product</th><th class="p-3">Delta Qty</th><th class="p-3">Reason / Remarks</th><th class="p-3 text-right">Actions</th></tr>
        </thead>
        <tbody class="divide-y">
          ${!adjustments.length ? `<tr><td colspan="7" class="p-8 text-center text-slate-400">No stock adjustments recorded.</td></tr>` :
            adjustments.slice().reverse().map(a => `
              <tr class="hover:bg-slate-50">
                <td class="p-3 font-mono font-bold">${a.adjNo}</td>
                <td class="p-3">${a.date}</td>
                <td class="p-3">${a.warehouseName}</td>
                <td class="p-3 font-semibold">${a.productName}</td>
                <td class="p-3 font-bold ${a.delta >= 0 ? 'text-emerald-600' : 'text-rose-600'}" data-sort="${a.delta}">${a.delta >= 0 ? '+' : ''}${a.delta}</td>
                <td class="p-3 text-slate-500 max-w-[200px] truncate">${a.reason || '-'}</td>
                <td class="p-3 text-right space-x-2 whitespace-nowrap">
                  ${canMod() ? `<button data-ed-adj="${a.id}" class="text-blue-600 font-semibold">Edit</button><button data-dl-adj="${a.id}" class="text-rose-600">Delete</button>` : ''}
                </td>
              </tr>`).join('')}
        </tbody>
      </table>
    </div>
  `;

  const applyAdj = async (prodId, whId, delta) => {
    const allProds = await DB.getAll('products');
    const p = allProds.find(x => x.id === prodId);
    if (!p) return;
    p.stock = p.stock || {};
    p.stock[whId] = Number(p.stock[whId] || 0) + Number(delta);
    await DB.save('products', p);
  };

  const openAdjModal = (existing = null) => {
    const a = existing || { date: Utils.today(), productId: products[0]?.id, warehouseId: warehouses[0]?.id, delta: 1, reason: '' };
    Utils.openModal(existing ? `Edit Adjustment: ${a.adjNo}` : 'New Stock Adjustment (FIFO Synced)', `
      <form id="f-adj" class="space-y-3">
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Date</label><input id="adj-date" type="date" class="input-field" value="${a.date}" required></div>
          <div><label class="text-xs font-semibold">Warehouse</label><select id="adj-wh" class="input-field">${warehouses.map(w => `<option value="${w.id}" ${w.id === a.warehouseId ? 'selected' : ''}>${w.name}</option>`).join('')}</select></div>
        </div>
        <div><label class="text-xs font-semibold">Product</label><select id="adj-prod" class="input-field">${products.map(p => `<option value="${p.id}" ${p.id === a.productId ? 'selected' : ''}>${p.name} (${p.sku})</option>`).join('')}</select></div>
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Adjustment Type</label><select id="adj-type" class="input-field"><option value="ADD" ${a.delta >= 0 ? 'selected' : ''}>Add Stock (+)</option><option value="SUB" ${a.delta < 0 ? 'selected' : ''}>Deduct / Damage (-)</option></select></div>
          <div><label class="text-xs font-semibold">Quantity</label><input id="adj-qty" type="number" min="1" class="input-field" value="${Math.abs(a.delta) || 1}" required></div>
        </div>
        <div><label class="text-xs font-semibold">Reason / Audit Remarks (Paragraph) *</label><textarea id="adj-reason" rows="3" class="input-field" placeholder="Damage, Expired, Physical Cycle Count..." required>${a.reason || ''}</textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t"><button type="submit" class="btn-primary">Save Adjustment</button></div>
      </form>`, 'md');

    document.getElementById('f-adj').onsubmit = async (e) => {
      e.preventDefault();
      const prodId = document.getElementById('adj-prod').value;
      const whId = document.getElementById('adj-wh').value;
      const delta = (document.getElementById('adj-type').value === 'SUB' ? -1 : 1) * Math.abs(Number(document.getElementById('adj-qty').value));
      const prod = products.find(p => p.id === prodId);
      const adjNo = existing?.adjNo || Utils.genDocNo('ADJ');

      if (existing) {
        await applyAdj(existing.productId, existing.warehouseId, -Number(existing.delta));
        if (existing.delta > 0) await FIFO.removeByRef(existing.adjNo);
        else await FIFO.reverseConsumption(existing.fifoBreakdown || []);
      }

      await applyAdj(prodId, whId, delta);
      let fifoBreakdown = [];
      if (delta > 0) await FIFO.addLayer({ productId: prodId, warehouseId: whId, qty: delta, unitCost: prod?.cost || 0, date: document.getElementById('adj-date').value, refNo: adjNo, source: 'ADJUSTMENT' });
      else {
        const res = await FIFO.consume({ productId: prodId, warehouseId: whId, qty: Math.abs(delta), fallbackCost: prod?.cost || 0 });
        fifoBreakdown = res.breakdown;
      }

      await DB.save('adjustments', {
        ...(existing || {}), adjNo, date: document.getElementById('adj-date').value,
        productId: prodId, productName: prod?.name || '',
        warehouseId: whId, warehouseName: warehouses.find(w => w.id === whId)?.name || '',
        delta, fifoBreakdown, reason: document.getElementById('adj-reason').value.trim()
      });
      await Audit.log(existing ? 'ADJ_EDITED' : 'ADJ_CREATED', 'inventory', `${adjNo}: ${prod?.name} (${delta})`);
      Utils.closeModal(); Utils.toast(`Adjustment ${adjNo} saved!`); renderAdjustments(container);
    };
  };

  document.getElementById('btn-new-adj').onclick = () => openAdjModal();
  document.getElementById('btn-exp-adj').onclick = () => ExcelTool.exportJSON(adjustments, `Stock_Adjustments_${Utils.today()}.xlsx`, 'Adjustments');
  document.getElementById('inp-imp-adj').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const p = products.find(x => x.sku === r.SKU || x.name === r.ProductName);
      const w = warehouses.find(x => x.name === r.Warehouse || x.code === r.Warehouse);
      const delta = Number(r.DeltaQty) || 0;
      if (p && w && delta !== 0) {
        const adjNo = Utils.genDocNo('ADJ');
        await applyAdj(p.id, w.id, delta);
        if (delta > 0) await FIFO.addLayer({ productId: p.id, warehouseId: w.id, qty: delta, unitCost: p.cost || 0, refNo: adjNo, source: 'ADJUSTMENT' });
        else await FIFO.consume({ productId: p.id, warehouseId: w.id, qty: Math.abs(delta), fallbackCost: p.cost || 0 });
        await DB.save('adjustments', { adjNo, date: r.Date || Utils.today(), productId: p.id, productName: p.name, warehouseId: w.id, warehouseName: w.name, delta, reason: r.Reason || 'Excel Import' });
      }
    }
    renderAdjustments(container);
  });
  container.querySelectorAll('[data-ed-adj]').forEach(b => b.onclick = () => openAdjModal(adjustments.find(x => x.id === b.dataset.edAdj)));
  container.querySelectorAll('[data-dl-adj]').forEach(b => b.onclick = async () => {
    const a = adjustments.find(x => x.id === b.dataset.dlAdj);
    if (!a || !confirm(`Delete adjustment ${a.adjNo} and reverse FIFO & stock?`)) return;
    await applyAdj(a.productId, a.warehouseId, -Number(a.delta));
    if (a.delta > 0) await FIFO.removeByRef(a.adjNo);
    else await FIFO.reverseConsumption(a.fifoBreakdown || []);
    await DB.remove('adjustments', a.id);
    renderAdjustments(container);
  });
}