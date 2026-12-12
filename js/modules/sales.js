import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Scanner } from '../core/scanner.js';
import { Audit } from '../core/audit.js';
import { explodeBomComponents } from './bom.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;
const canCost = () => window.ERP?.canViewCost ? window.ERP.canViewCost() : false;
const canMargin = () => window.ERP?.canViewMargin ? window.ERP.canViewMargin() : false;

const getTierUnitPrice = (prod, tierId) => {
  const custom = Number(prod?.tierPrices?.[tierId]);
  return custom > 0 ? { price: custom, isCustom: true } : { price: Number(prod?.price || 0), isCustom: false };
};

async function adjustStock(items, multiplier) {
  const allProds = await DB.getAll('products');
  for (const it of (items || [])) {
    const p = allProds.find(x => x.id === it.productId);
    if (p && it.warehouseId) {
      p.stock = p.stock || {};
      p.stock[it.warehouseId] = Number(p.stock[it.warehouseId] || 0) + (multiplier * Number(it.qty || 0));
      await DB.save('products', p);
    }
  }
}

/* =========================================================
   360° SALES ORDER STATUS INSPECTOR (CLICK ROW — NOT EDIT)
   ========================================================= */
async function openSalesInspector(saleId, settings, onEdit) {
  const [sales, payments, deliveries, returns] = await Promise.all([
    DB.getAll('sales'), DB.getAll('payments'), DB.getAll('deliveries'), DB.getAll('returns')
  ]);
  const s = sales.find(x => x.id === saleId);
  if (!s) return;

  const relPays = payments.filter(p => p.refNo === s.invoiceNo);
  const relDels = deliveries.filter(d => d.refDocNo === s.invoiceNo);
  const relRets = returns.filter(r => r.refDocId === s.id || r.refDocNo === s.invoiceNo);

  const totalCogs = Number(s.fifoCogs || (s.items || []).reduce((a, i) => a + (Number(i.cost || 0) * Number(i.qty || 0)), 0));
  const netSalesExTax = Math.max(0, Number(s.grandTotal || 0) - Number(s.tax || 0) - Number(s.deliveryFee || 0));
  const gp = netSalesExTax - totalCogs;
  const gmPct = netSalesExTax > 0 ? ((gp / netSalesExTax) * 100).toFixed(1) : '0.0';

  const delStatus = relDels[0]?.status || (s.deliveryMethod === 'Self-Pickup' ? 'Picked Up / Self' : 'No Dispatch');

  Utils.openModal(`360° Sales Order Status — ${s.invoiceNo}`, `
    <div class="space-y-4 text-xs">
      <!-- Live Status Pills Bar -->
      <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
        <div class="p-3 rounded-xl border ${Number(s.dueAmount) > 0 ? 'bg-amber-50 border-amber-200' : 'bg-emerald-50 border-emerald-200'}">
          <div class="text-[10px] font-bold uppercase text-slate-500">Payment Status</div>
          <div class="text-sm font-extrabold ${Number(s.dueAmount) > 0 ? 'text-amber-700' : 'text-emerald-700'} mt-0.5">${s.paymentStatus || 'Paid'}</div>
          <div class="text-[11px] text-slate-500">Paid: ${Utils.formatMoney(s.paidAmount)} | Due: ${Utils.formatMoney(s.dueAmount)}</div>
        </div>
        <div class="p-3 rounded-xl border bg-blue-50 border-blue-200">
          <div class="text-[10px] font-bold uppercase text-slate-500">Delivery / Pickup</div>
          <div class="text-sm font-extrabold text-blue-800 mt-0.5">${delStatus}</div>
          <div class="text-[11px] text-slate-500">${s.deliveryMethod || 'Self-Pickup'} ${s.isCrossLocation ? '(Cross-WH)' : ''}</div>
        </div>
        <div class="p-3 rounded-xl border bg-slate-50">
          <div class="text-[10px] font-bold uppercase text-slate-500">Returns / Credit Notes</div>
          <div class="text-sm font-extrabold ${relRets.length ? 'text-rose-600' : 'text-slate-700'} mt-0.5">${relRets.length} Return(s)</div>
          <div class="text-[11px] text-slate-500">Value: ${Utils.formatMoney(relRets.reduce((a, r) => a + Number(r.totalAmount || 0), 0))}</div>
        </div>
        <div class="p-3 rounded-xl border bg-indigo-50 border-indigo-200">
          <div class="text-[10px] font-bold uppercase text-slate-500">Order Total</div>
          <div class="text-base font-extrabold text-indigo-800 mt-0.5">${Utils.formatMoney(s.grandTotal)}</div>
          <div class="text-[11px] text-slate-500">Date: ${s.date} • Due: ${s.dueDate || s.date}</div>
        </div>
      </div>

      <!-- Customer & Delivery Details -->
      <div class="grid grid-cols-1 md:grid-cols-2 gap-3 p-3 bg-slate-50 rounded-xl border">
        <div>
          <div class="text-[10px] font-bold uppercase text-slate-400">Customer &amp; Salesperson</div>
          <div class="font-bold text-sm text-slate-900">${s.customerName}</div>
          <div class="text-slate-600 mt-0.5">Staff: ${s.employeeName || '-'} • Method: ${s.paymentMethod}</div>
          ${s.note ? `<div class="mt-1.5 p-2 bg-white rounded border text-slate-600"><strong>Note:</strong> ${Utils.nl2br(s.note)}</div>` : ''}
        </div>
        <div>
          <div class="text-[10px] font-bold uppercase text-slate-400">Delivery / Pickup Address</div>
          <div class="text-slate-700 mt-0.5">${Utils.nl2br(s.deliveryAddress || 'Showroom / Warehouse Pickup')}</div>
          ${relDels[0] ? `<div class="mt-1.5 text-blue-700 font-semibold">DO: ${relDels[0].deliveryNo} | Driver: ${relDels[0].driverName || 'Unassigned'} ${relDels[0].receiverName ? `| Received By: ${relDels[0].receiverName}` : ''}</div>` : ''}
        </div>
      </div>

      <!-- Line Items Table -->
      <div class="border rounded-xl overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-2">Product</th><th class="p-2">Pickup WH</th><th class="p-2 text-right">Qty</th>
              <th class="p-2 text-right">Unit Price</th><th class="p-2 text-right">Line Disc</th>
              ${canCost() ? `<th class="p-2 text-right">FIFO Cost</th>` : ''}
              <th class="p-2 text-right">Net Total</th>
            </tr>
          </thead>
          <tbody class="divide-y">
            ${(s.items || []).map(i => {
              const lNet = Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
              return `
                <tr>
                  <td class="p-2 font-semibold">${i.name} ${i.fromBom ? `<span class="badge bg-purple-100 text-purple-700 ml-1">BOM:${i.fromBom}</span>` : ''}</td>
                  <td class="p-2"><span class="badge bg-slate-100 text-slate-700">${i.warehouseName || '-'}</span></td>
                  <td class="p-2 text-right font-bold">${i.qty}</td>
                  <td class="p-2 text-right">${Utils.formatMoney(i.price)}</td>
                  <td class="p-2 text-right text-emerald-700">${Number(i.discAmt) > 0 ? '-' + Utils.formatMoney(i.discAmt) : '-'}</td>
                  ${canCost() ? `<td class="p-2 text-right text-slate-500">${Utils.formatMoney(i.fifoLineCost ?? (Number(i.cost || 0) * Number(i.qty)))}</td>` : ''}
                  <td class="p-2 text-right font-bold">${Utils.formatMoney(lNet)}</td>
                </tr>`;
            }).join('')}
          </tbody>
        </table>
      </div>

      <!-- Financial Breakdown & GP/GM (Protected by Rights #10) -->
      <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
        <div class="space-y-2">
          ${canMargin() ? `
            <div class="p-3 bg-emerald-50 border border-emerald-200 rounded-xl flex justify-between items-center">
              <div><div class="text-[10px] font-bold uppercase text-emerald-800">FIFO Gross Profit &amp; Margin</div><div class="text-slate-500">FIFO COGS: ${Utils.formatMoney(totalCogs)}</div></div>
              <div class="text-right"><div class="text-base font-extrabold text-emerald-700">${Utils.formatMoney(gp)}</div><div class="font-bold text-emerald-600">GM: ${gmPct}%</div></div>
            </div>` : ''}
          <div class="card p-3">
            <div class="font-bold text-slate-700 mb-1">Linked Payments (${relPays.length})</div>
            ${!relPays.length ? `<p class="text-slate-400">No payments received yet.</p>` : relPays.map(p => `<div class="flex justify-between py-1 border-b last:border-0"><span>${p.date} • ${p.method}</span><strong class="text-emerald-600">+${Utils.formatMoney(p.amount)}</strong></div>`).join('')}
          </div>
        </div>
        <div class="p-3 bg-slate-50 rounded-xl border text-right space-y-1">
          <div>Subtotal (After Line Disc): <strong>${Utils.formatMoney(s.subtotal)}</strong></div>
          ${s.tierDisc > 0 ? `<div class="text-emerald-700">Tier % Discount: -${Utils.formatMoney(s.tierDisc)}</div>` : ''}
          ${s.voucherDiscAmt > 0 ? `<div class="text-emerald-700">Voucher Discount (${s.voucherDiscType === 'pct' ? s.voucherDiscVal + '%' : 'Fixed'}): -${Utils.formatMoney(s.voucherDiscAmt)}</div>` : ''}
          ${s.promoDisc > 0 ? `<div class="text-purple-700">Promo Campaign: -${Utils.formatMoney(s.promoDisc)}</div>` : ''}
          <div>Tax: ${Utils.formatMoney(s.tax || 0)} | Delivery Fee: ${Utils.formatMoney(s.deliveryFee || 0)}</div>
          <div class="text-base font-extrabold text-blue-700 border-t pt-1">GRAND TOTAL: ${Utils.formatMoney(s.grandTotal)}</div>
        </div>
      </div>

      <!-- Quick Actions -->
      <div class="flex flex-wrap justify-end gap-2 pt-3 border-t">
        <button id="insp-so-pr" class="btn-primary text-xs bg-slate-800"><i class="fa-solid fa-print"></i> Print Invoice</button>
        ${relDels[0] ? `<button id="insp-so-wb" class="btn-secondary text-xs"><i class="fa-solid fa-barcode text-amber-600"></i> DHL Waybill</button>` : ''}
        ${canMod() ? `<button id="insp-so-ed" class="btn-primary text-xs"><i class="fa-solid fa-pen"></i> Edit Order</button>` : ''}
      </div>
    </div>
  `, 'xl');

  document.getElementById('insp-so-pr').onclick = () => printSalesInvoice(s, settings);
  if (relDels[0]) document.getElementById('insp-so-wb').onclick = () => Utils.printDHLWaybill(relDels[0], settings);
  if (canMod()) document.getElementById('insp-so-ed').onclick = () => { Utils.closeModal(); onEdit(s); };
}

/* =========================================================
   1. PROFESSIONAL SALES ORDERS (LINE & VOUCHER DISC + BOM + FIFO)
   ========================================================= */
export async function renderSales(container) {
  const [sales, customers, tiers, products, warehouses, promos, taxTiers, payTerms, payMethods, settingsList] = await Promise.all([
    DB.getAll('sales'), DB.getAll('customers'), DB.getAll('customerTiers'), DB.getAll('products'),
    DB.getAll('warehouses'), DB.getAll('promotions'), DB.getAll('taxTiers'),
    DB.getAll('paymentTerms'), DB.getAll('paymentMethods'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const activePromos = promos.filter(p => p.active !== false);
  const bomProducts = products.filter(p => p.type === 'bom');

  const totalRev = sales.reduce((a, s) => a + Number(s.grandTotal || 0), 0);
  const totalDue = sales.reduce((a, s) => a + Number(s.dueAmount || 0), 0);
  const crossCount = sales.filter(s => s.isCrossLocation).length;

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Sales Orders</p><p class="text-xl font-bold text-slate-800">${sales.length}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Gross Sales Value</p><p class="text-xl font-bold text-blue-600">${Utils.formatMoney(totalRev)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Receivables Due (A/R)</p><p class="text-xl font-bold text-amber-600">${Utils.formatMoney(totalDue)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Cross-Location Orders</p><p class="text-xl font-bold text-indigo-600">${crossCount}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-so" class="btn-primary"><i class="fa-solid fa-file-circle-plus"></i> New Sales Order</button>
        <button id="btn-exp-so" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-so" accept=".xlsx,.csv" class="hidden" /></label>
      </div>
      <div class="flex gap-2">
        <select id="so-status-flt" class="input-field w-32 text-xs">
          <option value="">All Status</option><option value="Paid">Paid</option><option value="Partial">Partial</option><option value="Unpaid">Unpaid</option>
        </select>
        <input id="so-search" class="input-field w-48 sm:w-56 text-xs" placeholder="Search Invoice, Customer..." />
      </div>
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr>
            <th class="p-3">Invoice / Date (Click for 360° Status)</th><th class="p-3">Customer</th><th class="p-3">Pickup / Delivery</th>
            <th class="p-3">Payment Status</th><th class="p-3 text-right">Total</th><th class="p-3 text-right">Actions</th>
          </tr>
        </thead>
        <tbody id="so-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const openSalesOrderModal = (existing = null, preloadedItems = null, preloadedNote = '') => {
    const defWh = warehouses[0]?.id || '';
    const so = existing || {
      date: Utils.today(), customerId: customers[0]?.id || '',
      taxTierId: taxTiers[1]?.id || taxTiers[0]?.id || '',
      paymentTermId: payTerms[0]?.id || '', paymentMethod: payMethods[0]?.name || 'Cash',
      promoId: '', voucherDiscVal: 0, voucherDiscType: 'amt',
      deliveryMethod: 'Self-Pickup', deliveryAddress: '', deliveryFee: 0,
      paidAmount: 0, note: preloadedNote,
      items: preloadedItems || (products[0] ? [{ productId: products[0].id, warehouseId: defWh, qty: 1, price: products[0].price, cost: products[0].cost || 0, discVal: 0, discType: 'amt' }] : [])
    };
    const lines = JSON.parse(JSON.stringify(so.items || []));

    Utils.openModal(existing ? `Edit Sales Order: ${so.invoiceNo}` : 'Create Professional Sales Order', `
      <form id="f-so" class="space-y-3">
        <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
          <div><label class="text-[11px] font-semibold">Order Date</label><input id="so-date" type="date" class="input-field text-xs" value="${so.date}" required></div>
          <div><label class="text-[11px] font-semibold">Customer (Tier Pricing)</label>
            <select id="so-cust" class="input-field text-xs">
              ${customers.map(c => {
                const t = tiers.find(x => x.id === c.tierId) || { id: 'ct_reg', name: 'Regular', discountPct: 0 };
                return `<option value="${c.id}" data-tier="${t.id}" data-disc="${t.discountPct}" data-addr="${(c.address || '').replace(/"/g, '&quot;')}" ${c.id === so.customerId ? 'selected' : ''}>${c.name} [${t.name}]</option>`;
              }).join('')}
            </select>
          </div>
          <div><label class="text-[11px] font-semibold">Tax Tier</label><select id="so-tax" class="input-field text-xs">${taxTiers.map(t => `<option value="${t.id}" data-rate="${t.rate}" ${t.id === so.taxTierId ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold">Payment Term</label><select id="so-term" class="input-field text-xs">${payTerms.map(t => `<option value="${t.id}" data-days="${t.days}" ${t.id === so.paymentTermId ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
        </div>

        <!-- Line Items Toolbar: BOM Direct Explosion + Barcode Scanner + Add Line -->
        <div class="flex flex-wrap justify-between items-center gap-2 pt-2 border-t">
          <span class="text-xs font-bold text-slate-700"><i class="fa-solid fa-boxes-stacked mr-1 text-blue-600"></i> Line Items (Line Discount + Cross-Location Pickup)</span>
          <div class="flex flex-wrap gap-1.5 items-center">
            ${bomProducts.length ? `
              <div class="flex gap-1 items-center bg-purple-50 border border-purple-200 rounded-lg px-2 py-0.5">
                <select id="so-bom-sel" class="bg-transparent text-xs font-semibold text-purple-800 outline-none max-w-[160px]">
                  ${bomProducts.map(b => `<option value="${b.id}">BOM: ${b.name}</option>`).join('')}
                </select>
                <button type="button" id="so-bom-exp" class="text-[11px] bg-purple-600 text-white px-2 py-0.5 rounded font-semibold">+ Explode</button>
              </div>` : ''}
            <button type="button" id="so-scan-add" class="btn-secondary text-xs py-1"><i class="fa-solid fa-barcode text-blue-600"></i> Scan</button>
            <button type="button" id="so-add-ln" class="btn-primary text-xs py-1"><i class="fa-solid fa-plus"></i> Add Item</button>
          </div>
        </div>

        <div id="so-stock-alert" class="hidden p-2.5 rounded-lg bg-rose-50 border border-rose-300 text-rose-700 text-xs font-semibold"></div>

        <div class="border rounded-xl overflow-x-auto max-h-64">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr>
                <th class="p-2 min-w-[190px]">Product</th>
                <th class="p-2 min-w-[155px]">Pickup Warehouse</th>
                <th class="p-2 w-16">Qty</th>
                <th class="p-2 w-28">Unit Price</th>
                <th class="p-2 w-36">Line Discount</th>
                <th class="p-2 text-right">Net Total</th>
                <th class="p-2 w-8"></th>
              </tr>
            </thead>
            <tbody id="so-lines-body" class="divide-y"></tbody>
          </table>
        </div>

        <!-- Delivery Options & Paragraph Address -->
        <div class="grid grid-cols-1 md:grid-cols-3 gap-2.5 p-3 bg-slate-50 rounded-xl border">
          <div>
            <label class="text-[11px] font-semibold">Delivery Option</label>
            <select id="so-del-meth" class="input-field text-xs">
              <option value="Self-Pickup" ${so.deliveryMethod === 'Self-Pickup' ? 'selected' : ''}>Self-Pickup (Showroom/WH)</option>
              <option value="Cross-Location Pickup" ${so.deliveryMethod === 'Cross-Location Pickup' ? 'selected' : ''}>Cross-Location Multi-Pickup</option>
              <option value="Company Delivery Van" ${so.deliveryMethod === 'Company Delivery Van' ? 'selected' : ''}>Company Delivery Van</option>
              <option value="Courier / Express" ${so.deliveryMethod === 'Courier / Express' ? 'selected' : ''}>3rd Party Courier / Express</option>
            </select>
            <label class="text-[11px] font-semibold block mt-2">Delivery Fee (Base)</label>
            <input id="so-del-fee" type="number" min="0" class="input-field text-xs" value="${so.deliveryFee || 0}">
          </div>
          <div class="md:col-span-2">
            <label class="text-[11px] font-semibold">Delivery / Shipping Address (Paragraph)</label>
            <textarea id="so-del-addr" rows="3" class="input-field text-xs" placeholder="Full delivery address, floor, landmark...">${so.deliveryAddress || ''}</textarea>
          </div>
        </div>

        <!-- Discounts, Payment, Remarks & Totals -->
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3 items-start pt-1">
          <div class="space-y-2">
            <div class="grid grid-cols-2 gap-2">
              <div>
                <label class="text-[11px] font-semibold">Voucher Discount (% or Amt)</label>
                <div class="flex gap-1">
                  <input id="so-vdisc-val" type="number" min="0" step="0.01" class="input-field text-xs flex-1" value="${so.voucherDiscVal || 0}">
                  <select id="so-vdisc-type" class="input-field text-xs w-16 px-1">
                    <option value="amt" ${so.voucherDiscType !== 'pct' ? 'selected' : ''}>Amt</option>
                    <option value="pct" ${so.voucherDiscType === 'pct' ? 'selected' : ''}>%</option>
                  </select>
                </div>
              </div>
              <div><label class="text-[11px] font-semibold">Promo Campaign</label>
                <select id="so-promo" class="input-field text-xs"><option value="">-- None --</option>${activePromos.map(pr => `<option value="${pr.id}" ${pr.id === so.promoId ? 'selected' : ''}>${pr.code} (${pr.name})</option>`).join('')}</select>
              </div>
            </div>
            <div class="grid grid-cols-2 gap-2">
              <div><label class="text-[11px] font-semibold">Payment Method</label><select id="so-pm" class="input-field text-xs">${payMethods.filter(m => m.active !== false).map(m => `<option value="${m.name}" ${m.name === so.paymentMethod ? 'selected' : ''}>${m.name}</option>`).join('')}</select></div>
              <div><label class="text-[11px] font-semibold">Paid Now (0 = Full Credit)</label><input id="so-paid" type="number" min="0" class="input-field text-xs" value="${so.paidAmount || 0}"></div>
            </div>
            <div><label class="text-[11px] font-semibold">Order Remarks / Notes (Paragraph)</label><textarea id="so-note" rows="2" class="input-field text-xs">${so.note || ''}</textarea></div>
            <label class="flex items-center gap-1.5 text-xs font-semibold text-blue-700"><input id="so-auto-del" type="checkbox" ${!existing ? 'checked' : ''} /> Auto-create DHL Delivery Waybill &amp; Dispatch Ticket</label>
          </div>
          <div id="so-summary" class="p-3.5 bg-blue-50/70 rounded-xl border border-blue-200 text-right text-xs space-y-1"></div>
        </div>

        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary"><i class="fa-solid fa-check"></i> Save Sales Order</button>
        </div>
      </form>
    `, 'xl');

    const getAvail = (prodId, whId) => {
      const prod = products.find(p => p.id === prodId);
      let avail = Number(prod?.stock?.[whId] || 0);
      if (existing) avail += (existing.items || []).filter(i => i.productId === prodId && i.warehouseId === whId).reduce((a, b) => a + Number(b.qty), 0);
      return avail;
    };

    const recalcAndDraw = (autoFillPaid = false, syncTierPrices = false) => {
      const custOpt = document.getElementById('so-cust').selectedOptions[0];
      const tierId = custOpt?.dataset.tier;
      const tierPct = Number(custOpt?.dataset.disc || 0);
      const taxRate = Number(document.getElementById('so-tax').selectedOptions[0]?.dataset.rate || 0);
      const promo = activePromos.find(p => p.id === document.getElementById('so-promo').value);
      const deliveryFee = Number(document.getElementById('so-del-fee').value || 0);
      const vDiscVal = Number(document.getElementById('so-vdisc-val').value || 0);
      const vDiscType = document.getElementById('so-vdisc-type').value;

      let subtotal = 0, totalLineDisc = 0, tierDisc = 0, estCost = 0;
      const stockErrors = [], whUsage = {};

      const tbody = document.getElementById('so-lines-body');
      tbody.innerHTML = lines.map((l, idx) => {
        const prod = products.find(p => p.id === l.productId);
        const tp = getTierUnitPrice(prod, tierId);
        if (syncTierPrices || l.price === undefined) { l.price = tp.price; l.isCustomTierPrice = tp.isCustom; }
        l.cost = Number(prod?.cost || 0);

        const avail = getAvail(l.productId, l.warehouseId);
        const key = `${l.productId}__${l.warehouseId}`;
        whUsage[key] = (whUsage[key] || 0) + Number(l.qty || 0);
        const isShort = whUsage[key] > avail;
        if (isShort) {
          const whName = warehouses.find(w => w.id === l.warehouseId)?.name || l.warehouseId;
          const alt = warehouses.find(w => w.id !== l.warehouseId && Number(prod?.stock?.[w.id] || 0) >= Number(l.qty));
          stockErrors.push(`"${prod?.name}" short in ${whName} (Need ${whUsage[key]}, Have ${avail})${alt ? ` → Try ${alt.name}` : ''}`);
        }

        const grossLine = Number(l.qty || 0) * Number(l.price || 0);
        l.discAmt = Utils.calcDiscount(grossLine, l.discVal, l.discType);
        const netLine = Math.max(0, grossLine - l.discAmt);
        subtotal += netLine;
        totalLineDisc += l.discAmt;
        estCost += Number(l.qty || 0) * l.cost;
        if (!l.isCustomTierPrice) tierDisc += netLine * (tierPct / 100);

        return `
          <tr class="${isShort ? 'bg-rose-50' : ''}">
            <td class="p-1.5">
              <select data-sp="${idx}" class="input-field text-xs py-1">${products.map(p => `<option value="${p.id}" ${p.id === l.productId ? 'selected' : ''}>${p.name} (${p.sku})</option>`).join('')}</select>
              ${l.fromBom ? `<span class="text-[10px] text-purple-600 font-semibold">From BOM: ${l.fromBom}</span>` : ''}
            </td>
            <td class="p-1.5">
              <select data-sw="${idx}" class="input-field text-xs py-1 ${isShort ? 'border-rose-500 text-rose-700 font-bold' : ''}">
                ${warehouses.map(w => `<option value="${w.id}" ${w.id === l.warehouseId ? 'selected' : ''}>${w.code || w.name} (Stk: ${getAvail(l.productId, w.id)})</option>`).join('')}
              </select>
            </td>
            <td class="p-1.5"><input type="number" min="1" data-sq="${idx}" class="input-field text-xs py-1 text-center" value="${l.qty}"></td>
            <td class="p-1.5"><input type="number" min="0" data-spr="${idx}" class="input-field text-xs py-1 text-right" value="${l.price}"></td>
            <td class="p-1.5">
              <div class="flex gap-1">
                <input type="number" min="0" step="0.01" data-sdv="${idx}" class="input-field text-xs py-1 w-20 text-right" value="${l.discVal || 0}">
                <select data-sdt="${idx}" class="input-field text-xs py-1 w-14 px-1">
                  <option value="amt" ${l.discType !== 'pct' ? 'selected' : ''}>Amt</option>
                  <option value="pct" ${l.discType === 'pct' ? 'selected' : ''}>%</option>
                </select>
              </div>
            </td>
            <td class="p-1.5 text-right font-bold">${Utils.formatMoney(netLine)}</td>
            <td class="p-1.5 text-center"><button type="button" data-srm="${idx}" class="text-rose-500"><i class="fa-solid fa-trash"></i></button></td>
          </tr>`;
      }).join('');

      const alertBox = document.getElementById('so-stock-alert');
      if (stockErrors.length) {
        alertBox.classList.remove('hidden');
        alertBox.innerHTML = `<i class="fa-solid fa-triangle-exclamation mr-1"></i> OUT OF STOCK ALERT:<br/>${stockErrors.map(e => `• ${e}`).join('<br/>')}`;
      } else alertBox.classList.add('hidden');

      const afterTier = Math.max(0, subtotal - tierDisc);
      const voucherDiscAmt = Utils.calcDiscount(afterTier, vDiscVal, vDiscType);
      const afterVoucher = Math.max(0, afterTier - voucherDiscAmt);
      let promoDisc = 0;
      if (promo && subtotal >= Number(promo.minSpend || 0)) {
        promoDisc = promo.type === 'percent' ? afterVoucher * (Number(promo.value) / 100) : Number(promo.value);
      }
      const taxable = Math.max(0, afterVoucher - promoDisc);
      const tax = Math.round(taxable * (taxRate / 100));
      const grandTotal = Math.round(taxable + tax + deliveryFee);

      if (autoFillPaid && !existing) {
        document.getElementById('so-paid').value = document.getElementById('so-pm').value.toLowerCase().includes('credit') ? 0 : grandTotal;
      }

      const estGp = taxable - estCost;
      const estGm = taxable > 0 ? ((estGp / taxable) * 100).toFixed(1) : '0.0';

      document.getElementById('so-summary').innerHTML = `
        <div class="flex justify-between"><span>Line Items Net Subtotal:</span><strong>${Utils.formatMoney(subtotal)}</strong></div>
        ${totalLineDisc > 0 ? `<div class="flex justify-between text-slate-500 text-[11px]"><span>(Included Line Discounts):</span><span>-${Utils.formatMoney(totalLineDisc)}</span></div>` : ''}
        <div class="flex justify-between text-emerald-700"><span>Tier % Discount:</span><span>-${Utils.formatMoney(tierDisc)}</span></div>
        <div class="flex justify-between text-emerald-700"><span>Voucher Discount (${vDiscType === 'pct' ? vDiscVal + '%' : 'Amt'}):</span><span>-${Utils.formatMoney(voucherDiscAmt)}</span></div>
        <div class="flex justify-between text-purple-700"><span>Promotion Discount:</span><span>-${Utils.formatMoney(promoDisc)}</span></div>
        <div class="flex justify-between"><span>Tax (${taxRate}%):</span><span>${Utils.formatMoney(tax)}</span></div>
        <div class="flex justify-between"><span>Delivery Fee:</span><span>${Utils.formatMoney(deliveryFee)}</span></div>
        <div class="flex justify-between text-sm font-extrabold text-blue-700 pt-1.5 border-t border-blue-200"><span>Grand Total:</span><span>${Utils.formatMoney(grandTotal)}</span></div>
        ${canMargin() ? `<div class="text-[11px] font-bold text-emerald-700 pt-1">Est. GP: ${Utils.formatMoney(estGp)} (${estGm}% GM)</div>` : ''}
      `;

      tbody.querySelectorAll('[data-sp]').forEach(el => el.onchange = () => {
        const p = products.find(x => x.id === el.value);
        const bestWh = warehouses.find(w => Number(p.stock?.[w.id] || 0) > 0) || warehouses[0];
        const tp = getTierUnitPrice(p, tierId);
        lines[el.dataset.sp] = { ...lines[el.dataset.sp], productId: p.id, warehouseId: bestWh?.id || defWh, price: tp.price, isCustomTierPrice: tp.isCustom, cost: p.cost || 0 };
        recalcAndDraw(true);
      });
      tbody.querySelectorAll('[data-sw]').forEach(el => el.onchange = () => { lines[el.dataset.sw].warehouseId = el.value; recalcAndDraw(false); });
      tbody.querySelectorAll('[data-sq]').forEach(el => el.oninput = () => { lines[el.dataset.sq].qty = Math.max(1, Number(el.value)); recalcAndDraw(true); });
      tbody.querySelectorAll('[data-spr]').forEach(el => el.oninput = () => { lines[el.dataset.spr].price = Number(el.value); lines[el.dataset.spr].isCustomTierPrice = true; recalcAndDraw(true); });
      tbody.querySelectorAll('[data-sdv]').forEach(el => el.oninput = () => { lines[el.dataset.sdv].discVal = Number(el.value); recalcAndDraw(true); });
      tbody.querySelectorAll('[data-sdt]').forEach(el => el.onchange = () => { lines[el.dataset.sdt].discType = el.value; recalcAndDraw(true); });
      tbody.querySelectorAll('[data-srm]').forEach(el => el.onclick = () => { lines.splice(el.dataset.srm, 1); recalcAndDraw(true); });

      return { subtotal, totalLineDisc, tierDisc, voucherDiscVal: vDiscVal, voucherDiscType: vDiscType, voucherDiscAmt, promoDisc, tax, deliveryFee, grandTotal, stockErrors };
    };

    if (!existing) document.getElementById('so-del-addr').value = document.getElementById('so-cust').selectedOptions[0]?.dataset.addr || '';
    recalcAndDraw(!existing, !existing && !preloadedItems);

    document.getElementById('so-cust').onchange = () => {
      document.getElementById('so-del-addr').value = document.getElementById('so-cust').selectedOptions[0]?.dataset.addr || '';
      recalcAndDraw(true, true);
    };
    ['so-tax', 'so-promo', 'so-pm', 'so-vdisc-type'].forEach(id => document.getElementById(id).onchange = () => recalcAndDraw(true));
    ['so-del-fee', 'so-vdisc-val'].forEach(id => document.getElementById(id).oninput = () => recalcAndDraw(true));

    document.getElementById('so-add-ln').onclick = () => {
      if (!products.length) return;
      const p = products[0];
      const bestWh = warehouses.find(w => Number(p.stock?.[w.id] || 0) > 0) || warehouses[0];
      lines.push({ productId: p.id, warehouseId: bestWh?.id || defWh, qty: 1, discVal: 0, discType: 'amt' });
      recalcAndDraw(true, true);
    };

    // BOM Direct Explosion Inside SO Modal (#11)
    const bomBtn = document.getElementById('so-bom-exp');
    if (bomBtn) {
      bomBtn.onclick = () => {
        const bp = products.find(p => p.id === document.getElementById('so-bom-sel').value);
        if (!bp) return;
        const sets = Math.max(1, Number(prompt(`How many sets of "${bp.name}" to explode into components?`, '1')) || 0);
        if (!sets) return;
        const exploded = explodeBomComponents(bp, sets, products, warehouses);
        lines.push(...exploded);
        recalcAndDraw(true, true);
        Utils.toast(`Exploded ${exploded.length} components from ${bp.name}`, 'info');
      };
    }

    document.getElementById('so-scan-add').onclick = () => Scanner.open((code) => {
      const match = products.find(p => (p.barcode || '') === code || p.sku.toLowerCase() === code.toLowerCase());
      if (!match) return Utils.toast(`Barcode "${code}" not found`, 'error');
      const bestWh = warehouses.find(w => Number(match.stock?.[w.id] || 0) > 0) || warehouses[0];
      lines.push({ productId: match.id, warehouseId: bestWh?.id || defWh, qty: 1, discVal: 0, discType: 'amt' });
      recalcAndDraw(true, true);
      Utils.toast(`Added ${match.name}`);
    });

    document.getElementById('f-so').onsubmit = async (e) => {
      e.preventDefault();
      if (!lines.length) return Utils.toast('Add at least one item', 'error');
      const totals = recalcAndDraw(false);
      if (totals.stockErrors.length) return Utils.toast('Insufficient stock! Switch pickup warehouse or reduce qty.', 'error');

      const date = document.getElementById('so-date').value;
      const dueDate = Utils.addDays(date, Number(document.getElementById('so-term').selectedOptions[0]?.dataset.days || 0));
      const cust = customers.find(c => c.id === document.getElementById('so-cust').value);
      const method = document.getElementById('so-pm').value;
      const paidAmount = Math.min(totals.grandTotal, Math.max(0, Number(document.getElementById('so-paid').value) || 0));
      const dueAmount = Math.max(0, totals.grandTotal - paidAmount);
      const paymentStatus = dueAmount === 0 ? 'Paid' : (paidAmount > 0 ? 'Partial' : 'Unpaid');

      // Reverse old Stock & FIFO if Editing
      if (existing) {
        await adjustStock(existing.items, 1);
        await FIFO.reverseConsumption(existing.fifoBreakdown || []);
        const oldPays = await DB.getAll('payments');
        for (const py of oldPays.filter(x => x.refNo === existing.invoiceNo)) await DB.remove('payments', py.id);
      }

      // Deduct Stock & Consume FIFO Oldest Layers (#2)
      let fifoCogs = 0;
      const fifoBreakdown = [];
      const enrichedItems = [];
      for (const l of lines) {
        const prod = products.find(p => p.id === l.productId);
        const wh = warehouses.find(w => w.id === l.warehouseId);
        const fRes = await FIFO.consume({ productId: l.productId, warehouseId: l.warehouseId, qty: l.qty, fallbackCost: prod?.cost || 0 });
        fifoCogs += fRes.totalCost;
        fifoBreakdown.push(...fRes.breakdown);
        enrichedItems.push({
          ...l, name: prod?.name || '', warehouseName: wh?.name || l.warehouseId,
          cost: fRes.avgUnitCost, fifoLineCost: fRes.totalCost
        });
      }
      await adjustStock(enrichedItems, -1);

      const distinctWhs = [...new Set(enrichedItems.map(i => i.warehouseId))];
      const emp = window.ERP?.currentEmployee;
      const invoiceNo = existing?.invoiceNo || Utils.genDocNo('INV');

      const record = await DB.save('sales', {
        ...(existing || {}),
        invoiceNo, date, dueDate,
        warehouseId: distinctWhs[0] || defWh,
        isCrossLocation: distinctWhs.length > 1,
        customerId: cust?.id || '', customerName: cust?.name || 'Walk-in',
        employeeId: emp?.id || '', employeeName: emp?.name || 'Admin',
        commissionAmount: totals.grandTotal * ((Number(emp?.commissionPct) || 0) / 100),
        taxTierId: document.getElementById('so-tax').value,
        paymentTermId: document.getElementById('so-term').value,
        promoId: document.getElementById('so-promo').value,
        deliveryMethod: document.getElementById('so-del-meth').value,
        deliveryAddress: document.getElementById('so-del-addr').value.trim(),
        paymentMethod: method, paidAmount, dueAmount, paymentStatus,
        note: document.getElementById('so-note').value.trim(),
        items: enrichedItems, fifoCogs, fifoBreakdown,
        subtotal: totals.subtotal, totalLineDisc: totals.totalLineDisc, tierDisc: totals.tierDisc,
        voucherDiscVal: totals.voucherDiscVal, voucherDiscType: totals.voucherDiscType, voucherDiscAmt: totals.voucherDiscAmt,
        promoDisc: totals.promoDisc, tax: totals.tax, deliveryFee: totals.deliveryFee, grandTotal: totals.grandTotal
      });

      if (paidAmount > 0) {
        await DB.save('payments', { date, refNo: invoiceNo, partyName: record.customerName, direction: 'IN', method, amount: paidAmount });
      }
      if (!existing && cust && cust.id !== 'c1') {
        cust.totalSpent = Number(cust.totalSpent || 0) + totals.grandTotal;
        const eligible = tiers.filter(t => cust.totalSpent >= Number(t.minSpend || 0)).sort((a, b) => b.discountPct - a.discountPct);
        if (eligible[0] && eligible[0].id !== cust.tierId) { cust.tierId = eligible[0].id; Utils.toast(`${cust.name} upgraded to ${eligible[0].name}!`, 'info'); }
        await DB.save('customers', cust);
      }
      if (document.getElementById('so-auto-del').checked) {
        const delNo = Utils.genDocNo('DEL');
        await DB.save('deliveries', {
          deliveryNo: delNo, trackingNo: `AWB${Date.now().toString().slice(-8)}`,
          date, refDocNo: invoiceNo, customerName: record.customerName, customerPhone: cust?.phone || '',
          address: record.deliveryAddress || cust?.address || '', method: record.deliveryMethod,
          deliveryFee: totals.deliveryFee, codAmount: dueAmount, isCrossLocation: record.isCrossLocation,
          status: 'Pending', driverName: '', pieces: enrichedItems.reduce((a, i) => a + Number(i.qty), 0),
          weightKg: 1, items: enrichedItems, notes: record.note || ''
        });
      }
      await Audit.log(existing ? 'SALE_EDITED' : 'SALE_CREATED', 'sales', `${invoiceNo} (${paymentStatus}) Total: ${totals.grandTotal}`);
      Utils.closeModal(); Utils.toast(`Sales Order ${invoiceNo} saved!`); renderSales(container);
    };
  };

  const drawTable = () => {
    const q = document.getElementById('so-search').value.trim().toLowerCase();
    const st = document.getElementById('so-status-flt').value;
    const list = sales.filter(s => (!st || (s.paymentStatus || 'Paid') === st) && (!q || `${s.invoiceNo} ${s.customerName} ${s.employeeName || ''}`.toLowerCase().includes(q))).slice().reverse();

    const tbody = document.getElementById('so-tbody');
    tbody.innerHTML = !list.length
      ? `<tr><td colspan="6" class="p-8 text-center text-slate-400">No sales orders recorded.</td></tr>`
      : list.map(s => `
          <tr class="clickable-row" data-insp-so="${s.id}">
            <td class="p-3"><div class="font-mono font-bold text-slate-800">${s.invoiceNo}</div><div class="text-[11px] text-slate-400">${s.date} ${s.dueDate ? '• Due: ' + s.dueDate : ''}</div></td>
            <td class="p-3"><div class="font-semibold">${s.customerName}</div><div class="text-[11px] text-slate-400">Staff: ${s.employeeName || '-'} • ${(s.items || []).length} items</div></td>
            <td class="p-3"><span class="badge bg-slate-100 text-slate-700">${s.deliveryMethod || 'Self-Pickup'}</span> ${s.isCrossLocation ? `<span class="badge bg-indigo-100 text-indigo-700 ml-1">Cross-WH</span>` : ''}</td>
            <td class="p-3"><span class="badge ${Number(s.dueAmount) > 0 ? 'bg-amber-100 text-amber-700' : 'bg-emerald-100 text-emerald-700'}">${s.paymentStatus || 'Paid'} ${Number(s.dueAmount) > 0 ? `(Due: ${Utils.formatMoney(s.dueAmount)})` : ''}</span></td>
            <td class="p-3 text-right font-bold text-blue-600 text-sm" data-sort="${s.grandTotal}">${Utils.formatMoney(s.grandTotal)}</td>
            <td class="p-3 text-right whitespace-nowrap space-x-1">
              <button data-pr-so="${s.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
              ${canMod() ? `<button data-ed-so="${s.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-so="${s.id}" class="text-rose-600 px-1">Delete</button>` : ''}
            </td>
          </tr>`).join('');

    tbody.querySelectorAll('[data-insp-so]').forEach(tr => tr.onclick = (e) => {
      if (e.target.closest('button')) return;
      openSalesInspector(tr.dataset.inspSo, settings, (saleObj) => openSalesOrderModal(saleObj));
    });
    tbody.querySelectorAll('[data-pr-so]').forEach(b => b.onclick = () => printSalesInvoice(sales.find(x => x.id === b.dataset.prSo), settings));
    tbody.querySelectorAll('[data-ed-so]').forEach(b => b.onclick = () => openSalesOrderModal(sales.find(x => x.id === b.dataset.edSo)));
    tbody.querySelectorAll('[data-dl-so]').forEach(b => b.onclick = async () => {
      const s = sales.find(x => x.id === b.dataset.dlSo);
      if (!s || !confirm(`Delete Sales Order ${s.invoiceNo} and restore FIFO layers & stock?`)) return;
      await adjustStock(s.items, 1);
      await FIFO.reverseConsumption(s.fifoBreakdown || []);
      const [pays, dels] = await Promise.all([DB.getAll('payments'), DB.getAll('deliveries')]);
      for (const py of pays.filter(x => x.refNo === s.invoiceNo)) await DB.remove('payments', py.id);
      for (const dl of dels.filter(x => x.refDocNo === s.invoiceNo)) await DB.remove('deliveries', dl.id);
      await DB.remove('sales', s.id);
      await Audit.log('SALE_DELETED', 'sales', `Deleted & reversed ${s.invoiceNo}`);
      Utils.toast('Sales Order deleted & FIFO restored!'); renderSales(container);
    });
  };

  document.getElementById('so-search').oninput = drawTable;
  document.getElementById('so-status-flt').onchange = drawTable;
  document.getElementById('btn-new-so').onclick = () => openSalesOrderModal();
  document.getElementById('btn-exp-so').onclick = () => ExcelTool.exportJSON(sales.map(s => ({
    Invoice: s.invoiceNo, Date: s.date, DueDate: s.dueDate, Customer: s.customerName, Status: s.paymentStatus,
    LineDisc: s.totalLineDisc || 0, VoucherDisc: s.voucherDiscAmt || 0, Tax: s.tax, Paid: s.paidAmount, Due: s.dueAmount, Total: s.grandTotal
  })), `Sales_Orders_${Utils.today()}.xlsx`, 'SalesOrders');
  document.getElementById('inp-imp-so').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const prod = products.find(p => p.sku === r.SKU || p.name === r.ProductName);
      const cust = customers.find(c => c.name === r.Customer) || customers[0];
      const wh = warehouses.find(w => w.name === r.Warehouse || w.code === r.Warehouse) || warehouses[0];
      const qty = Number(r.Qty) || 0, price = Number(r.Price) || prod?.price || 0;
      if (prod && wh && qty > 0) {
        const total = qty * price;
        const fRes = await FIFO.consume({ productId: prod.id, warehouseId: wh.id, qty, fallbackCost: prod.cost || 0 });
        const items = [{ productId: prod.id, name: prod.name, warehouseId: wh.id, warehouseName: wh.name, qty, price, cost: fRes.avgUnitCost, fifoLineCost: fRes.totalCost, discVal: 0, discType: 'amt', discAmt: 0 }];
        await adjustStock(items, -1);
        await DB.save('sales', { invoiceNo: Utils.genDocNo('INV'), date: r.Date || Utils.today(), dueDate: r.Date || Utils.today(), warehouseId: wh.id, isCrossLocation: false, customerId: cust?.id || '', customerName: cust?.name || 'Walk-in', paymentMethod: 'Cash', paidAmount: total, dueAmount: 0, paymentStatus: 'Paid', deliveryMethod: 'Self-Pickup', items, fifoCogs: fRes.totalCost, fifoBreakdown: fRes.breakdown, subtotal: total, tierDisc: 0, voucherDiscAmt: 0, promoDisc: 0, tax: 0, deliveryFee: 0, grandTotal: total });
      }
    }
    renderSales(container);
  });

  drawTable();

  // Auto-open SO modal if navigated from BOM Direct SO Explosion (#11)
  if (window.ERP?.pendingOrderExplosion?.targetRoute === 'sales') {
    const exp = window.ERP.pendingOrderExplosion;
    window.ERP.pendingOrderExplosion = null;
    openSalesOrderModal(null, exp.items, `Exploded from BOM: ${exp.bomName}`);
  }
}

export function printSalesInvoice(sale, settings) {
  if (!sale) return;
  Utils.printDocument({
    title: 'SALES INVOICE', docNo: sale.invoiceNo, date: sale.date, dueDate: sale.dueDate,
    statusBadge: (sale.paymentStatus || 'PAID').toUpperCase(),
    partyTitle: 'Bill To', partyName: sale.customerName,
    partyMeta: `Delivery: ${sale.deliveryMethod || 'Self-Pickup'}${sale.deliveryAddress ? '<br/>' + Utils.nl2br(sale.deliveryAddress) : ''}<br/>Salesperson: ${sale.employeeName || '-'} • Payment: ${sale.paymentMethod}`,
    bodyHTML: `<table><thead><tr><th>Item Description</th><th>Pickup Loc</th><th style="text-align:right;">Qty</th><th style="text-align:right;">Unit Price</th><th style="text-align:right;">Disc</th><th style="text-align:right;">Net Total</th></tr></thead>
      <tbody>${(sale.items || []).map(i => {
        const net = Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
        return `<tr><td><strong>${i.name}</strong></td><td>${i.warehouseName || '-'}</td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${Utils.formatMoney(i.price)}</td><td style="text-align:right;">${Number(i.discAmt) > 0 ? '-' + Utils.formatMoney(i.discAmt) : '-'}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney(net)}</td></tr>`;
      }).join('')}</tbody></table>`,
    totalsHTML: `
      <div>Subtotal: <strong>${Utils.formatMoney(sale.subtotal)}</strong></div>
      ${sale.tierDisc > 0 ? `<div>Tier Discount: -${Utils.formatMoney(sale.tierDisc)}</div>` : ''}
      ${sale.voucherDiscAmt > 0 ? `<div>Voucher Discount: -${Utils.formatMoney(sale.voucherDiscAmt)}</div>` : ''}
      ${sale.promoDisc > 0 ? `<div>Promo Discount: -${Utils.formatMoney(sale.promoDisc)}</div>` : ''}
      <div>Tax: ${Utils.formatMoney(sale.tax || 0)}</div>
      ${sale.deliveryFee > 0 ? `<div>Delivery Fee: ${Utils.formatMoney(sale.deliveryFee)}</div>` : ''}
      <div style="font-size:15px;font-weight:800;margin-top:6px;border-top:2px solid #0f172a;padding-top:4px;">GRAND TOTAL: ${Utils.formatMoney(sale.grandTotal)}</div>
      <div>Paid: ${Utils.formatMoney(sale.paidAmount || 0)}</div>
      ${sale.dueAmount > 0 ? `<div style="font-weight:800;color:#b91c1c;">BALANCE DUE: ${Utils.formatMoney(sale.dueAmount)}</div>` : ''}`,
    settings
  });
}

/* =========================================================
   2. WIDE PROFESSIONAL QUOTATIONS (SO-STYLE + LINE/VOUCHER DISC + BOM)
   ========================================================= */
export async function renderQuotations(container) {
  const [quotations, products, customers, tiers, warehouses, taxTiers, settingsList] = await Promise.all([
    DB.getAll('quotations'), DB.getAll('products'), DB.getAll('customers'),
    DB.getAll('customerTiers'), DB.getAll('warehouses'), DB.getAll('taxTiers'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const bomProducts = products.filter(p => p.type === 'bom');

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-qt" class="btn-primary"><i class="fa-solid fa-file-signature"></i> New Quotation</button>
        <button id="btn-exp-qt" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
      </div>
      <input id="qt-search" class="input-field w-52 text-xs" placeholder="Search Quote No, Customer..." />
    </div>
    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr>
            <th class="p-3">Quote No (Click for Details)</th><th class="p-3">Date / Valid Until</th><th class="p-3">Customer</th>
            ${canMargin() ? `<th class="p-3 text-right">Est. GM %</th>` : ''}
            <th class="p-3 text-right">Quoted Total</th><th class="p-3">Status</th><th class="p-3 text-right">Actions</th>
          </tr>
        </thead>
        <tbody id="qt-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const openQtModal = (existing = null, preloadedItems = null, preloadedNote = '') => {
    const q = existing || {
      date: Utils.today(), validUntil: Utils.addDays(Utils.today(), 14),
      customerId: customers[0]?.id || '', taxTierId: taxTiers[0]?.id || '',
      voucherDiscVal: 0, voucherDiscType: 'amt', note: preloadedNote,
      items: preloadedItems || (products[0] ? [{ productId: products[0].id, qty: 1, price: products[0].price, cost: products[0].cost || 0, discVal: 0, discType: 'amt' }] : [])
    };
    const lines = JSON.parse(JSON.stringify(q.items || []));

    Utils.openModal(existing ? `Edit Quotation: ${q.quoteNo}` : 'Create Professional Quotation', `
      <form id="f-qt" class="space-y-3">
        <div class="grid grid-cols-2 md:grid-cols-4 gap-3">
          <div><label class="text-[11px] font-semibold">Quote Date</label><input id="qt-d" type="date" class="input-field text-xs" value="${q.date}" required></div>
          <div><label class="text-[11px] font-semibold">Valid Until</label><input id="qt-v" type="date" class="input-field text-xs" value="${q.validUntil}" required></div>
          <div><label class="text-[11px] font-semibold">Customer</label><select id="qt-c" class="input-field text-xs">${customers.map(c => `<option value="${c.id}" data-tier="${c.tierId}" ${c.id === q.customerId ? 'selected' : ''}>${c.name}</option>`).join('')}</select></div>
          <div><label class="text-[11px] font-semibold">Tax Tier</label><select id="qt-tx" class="input-field text-xs">${taxTiers.map(t => `<option value="${t.id}" data-rate="${t.rate}" ${t.id === q.taxTierId ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
        </div>

        <div class="flex flex-wrap justify-between items-center gap-2 pt-2 border-t">
          <span class="text-xs font-bold text-slate-700">Quoted Line Items (Wide Layout + Line Discount)</span>
          <div class="flex flex-wrap gap-1.5">
            ${bomProducts.length ? `
              <div class="flex gap-1 items-center bg-purple-50 border border-purple-200 rounded-lg px-2 py-0.5">
                <select id="qt-bom-sel" class="bg-transparent text-xs font-semibold text-purple-800 outline-none max-w-[160px]">${bomProducts.map(b => `<option value="${b.id}">BOM: ${b.name}</option>`).join('')}</select>
                <button type="button" id="qt-bom-exp" class="text-[11px] bg-purple-600 text-white px-2 py-0.5 rounded font-semibold">+ Explode</button>
              </div>` : ''}
            <button type="button" id="qt-add" class="btn-primary text-xs py-1"><i class="fa-solid fa-plus"></i> Add Item</button>
          </div>
        </div>

        <div class="border rounded-xl overflow-x-auto max-h-64">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b text-slate-600">
              <tr>
                <th class="p-2 min-w-[230px]">Product</th><th class="p-2 w-20">Qty</th>
                <th class="p-2 w-32">Unit Price</th><th class="p-2 w-36">Line Discount</th>
                <th class="p-2 text-right">Net Total</th><th class="p-2 w-8"></th>
              </tr>
            </thead>
            <tbody id="qt-lines" class="divide-y"></tbody>
          </table>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-3 pt-2 border-t items-start">
          <div class="space-y-2">
            <div>
              <label class="text-[11px] font-semibold">Voucher Discount (% or Amt)</label>
              <div class="flex gap-1">
                <input id="qt-vdv" type="number" min="0" step="0.01" class="input-field text-xs flex-1" value="${q.voucherDiscVal || 0}">
                <select id="qt-vdt" class="input-field text-xs w-16 px-1"><option value="amt" ${q.voucherDiscType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${q.voucherDiscType === 'pct' ? 'selected' : ''}>%</option></select>
              </div>
            </div>
            <div><label class="text-[11px] font-semibold">Terms / Remarks (Paragraph)</label><textarea id="qt-note" rows="3" class="input-field text-xs">${q.note || ''}</textarea></div>
          </div>
          <div id="qt-sum" class="p-3.5 bg-blue-50/70 rounded-xl border border-blue-200 text-right text-xs space-y-1"></div>
        </div>

        <div class="flex justify-end gap-2 pt-2 border-t">
          <button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button>
          <button type="submit" class="btn-primary">Save Quotation</button>
        </div>
      </form>
    `, 'xl');

    const draw = () => {
      const tbody = document.getElementById('qt-lines');
      let subtotal = 0, cost = 0;
      tbody.innerHTML = lines.map((l, idx) => {
        const gross = Number(l.qty || 0) * Number(l.price || 0);
        l.discAmt = Utils.calcDiscount(gross, l.discVal, l.discType);
        const net = Math.max(0, gross - l.discAmt);
        subtotal += net;
        cost += Number(l.qty || 0) * Number(l.cost || 0);
        return `
          <tr>
            <td class="p-1.5"><select data-qp="${idx}" class="input-field text-xs py-1">${products.map(p => `<option value="${p.id}" ${p.id === l.productId ? 'selected' : ''}>${p.name} (${p.sku})</option>`).join('')}</select></td>
            <td class="p-1.5"><input type="number" min="1" data-qq="${idx}" class="input-field text-xs py-1 text-center" value="${l.qty}"></td>
            <td class="p-1.5"><input type="number" min="0" data-qpr="${idx}" class="input-field text-xs py-1 text-right" value="${l.price}"></td>
            <td class="p-1.5"><div class="flex gap-1"><input type="number" min="0" step="0.01" data-qdv="${idx}" class="input-field text-xs py-1 w-20 text-right" value="${l.discVal || 0}"><select data-qdt="${idx}" class="input-field text-xs py-1 w-14 px-1"><option value="amt" ${l.discType !== 'pct' ? 'selected' : ''}>Amt</option><option value="pct" ${l.discType === 'pct' ? 'selected' : ''}>%</option></select></div></td>
            <td class="p-1.5 text-right font-bold">${Utils.formatMoney(net)}</td>
            <td class="p-1.5 text-center"><button type="button" data-qrm="${idx}" class="text-rose-500"><i class="fa-solid fa-trash"></i></button></td>
          </tr>`;
      }).join('');

      const vdv = Number(document.getElementById('qt-vdv').value || 0);
      const vdt = document.getElementById('qt-vdt').value;
      const voucherDiscAmt = Utils.calcDiscount(subtotal, vdv, vdt);
      const taxable = Math.max(0, subtotal - voucherDiscAmt);
      const taxRate = Number(document.getElementById('qt-tx').selectedOptions[0]?.dataset.rate || 0);
      const tax = Math.round(taxable * (taxRate / 100));
      const grandTotal = Math.round(taxable + tax);
      const gp = taxable - cost;
      const marginPct = taxable > 0 ? ((gp / taxable) * 100).toFixed(1) : '0.0';

      document.getElementById('qt-sum').innerHTML = `
        <div class="flex justify-between"><span>Line Items Subtotal:</span><strong>${Utils.formatMoney(subtotal)}</strong></div>
        <div class="flex justify-between text-emerald-700"><span>Voucher Discount:</span><span>-${Utils.formatMoney(voucherDiscAmt)}</span></div>
        <div class="flex justify-between"><span>Tax (${taxRate}%):</span><span>${Utils.formatMoney(tax)}</span></div>
        <div class="flex justify-between text-sm font-extrabold text-blue-700 border-t border-blue-200 pt-1"><span>Quoted Total:</span><span>${Utils.formatMoney(grandTotal)}</span></div>
        ${canMargin() ? `<div class="text-[11px] font-bold text-emerald-700 pt-1">Est. GP: ${Utils.formatMoney(gp)} (${marginPct}% GM)</div>` : ''}
      `;

      tbody.querySelectorAll('[data-qp]').forEach(el => el.onchange = () => {
        const p = products.find(x => x.id === el.value);
        const tierId = document.getElementById('qt-c').selectedOptions[0]?.dataset.tier;
        lines[el.dataset.qp] = { productId: p.id, qty: lines[el.dataset.qp].qty, price: getTierUnitPrice(p, tierId).price, cost: p.cost || 0, discVal: 0, discType: 'amt' };
        draw();
      });
      tbody.querySelectorAll('[data-qq]').forEach(el => el.oninput = () => { lines[el.dataset.qq].qty = Math.max(1, Number(el.value)); draw(); });
      tbody.querySelectorAll('[data-qpr]').forEach(el => el.oninput = () => { lines[el.dataset.qpr].price = Number(el.value); draw(); });
      tbody.querySelectorAll('[data-qdv]').forEach(el => el.oninput = () => { lines[el.dataset.qdv].discVal = Number(el.value); draw(); });
      tbody.querySelectorAll('[data-qdt]').forEach(el => el.onchange = () => { lines[el.dataset.qdt].discType = el.value; draw(); });
      tbody.querySelectorAll('[data-qrm]').forEach(el => el.onclick = () => { lines.splice(el.dataset.qrm, 1); draw(); });
      return { subtotal, voucherDiscVal: vdv, voucherDiscType: vdt, voucherDiscAmt, tax, grandTotal, marginPct };
    };

    draw();
    document.getElementById('qt-vdv').oninput = draw;
    document.getElementById('qt-vdt').onchange = draw;
    document.getElementById('qt-tx').onchange = draw;
    document.getElementById('qt-add').onclick = () => { if (products[0]) { lines.push({ productId: products[0].id, qty: 1, price: products[0].price, cost: products[0].cost || 0, discVal: 0, discType: 'amt' }); draw(); } };
    const bomBtn = document.getElementById('qt-bom-exp');
    if (bomBtn) bomBtn.onclick = () => {
      const bp = products.find(p => p.id === document.getElementById('qt-bom-sel').value);
      const sets = Math.max(1, Number(prompt(`Explode how many sets of "${bp?.name}"?`, '1')) || 0);
      if (bp && sets) { lines.push(...explodeBomComponents(bp, sets, products, warehouses)); draw(); }
    };

    document.getElementById('f-qt').onsubmit = async (e) => {
      e.preventDefault();
      const cust = customers.find(c => c.id === document.getElementById('qt-c').value);
      const t = draw();
      const quoteNo = existing?.quoteNo || Utils.genDocNo('QT');
      await DB.save('quotations', {
        ...(existing || { status: 'Open' }),
        quoteNo, date: document.getElementById('qt-d').value, validUntil: document.getElementById('qt-v').value,
        customerId: cust?.id || '', customerName: cust?.name || 'Walk-in',
        taxTierId: document.getElementById('qt-tx').value,
        note: document.getElementById('qt-note').value.trim(),
        items: lines.map(l => ({ ...l, name: products.find(p => p.id === l.productId)?.name || '' })),
        subtotal: t.subtotal, voucherDiscVal: t.voucherDiscVal, voucherDiscType: t.voucherDiscType,
        voucherDiscAmt: t.voucherDiscAmt, tax: t.tax, grandTotal: t.grandTotal, marginPct: t.marginPct
      });
      Utils.closeModal(); Utils.toast(`Quotation ${quoteNo} saved!`); renderQuotations(container);
    };
  };

  const drawList = () => {
    const qStr = document.getElementById('qt-search').value.trim().toLowerCase();
    const list = quotations.filter(q => !qStr || `${q.quoteNo} ${q.customerName}`.toLowerCase().includes(qStr)).slice().reverse();
    const tbody = document.getElementById('qt-tbody');
    tbody.innerHTML = !list.length ? `<tr><td colspan="7" class="p-8 text-center text-slate-400">No quotations found.</td></tr>` :
      list.map(q => `
        <tr class="clickable-row" data-insp-qt="${q.id}">
          <td class="p-3 font-mono font-bold">${q.quoteNo}</td>
          <td class="p-3">${q.date} → ${q.validUntil}</td>
          <td class="p-3 font-semibold">${q.customerName}</td>
          ${canMargin() ? `<td class="p-3 text-right font-bold text-emerald-700" data-sort="${q.marginPct || 0}">${q.marginPct || 0}%</td>` : ''}
          <td class="p-3 text-right font-bold text-blue-600" data-sort="${q.grandTotal}">${Utils.formatMoney(q.grandTotal)}</td>
          <td class="p-3"><span class="badge ${q.status === 'Converted' ? 'bg-emerald-100 text-emerald-700' : 'bg-blue-100 text-blue-700'}">${q.status}</span></td>
          <td class="p-3 text-right whitespace-nowrap space-x-1">
            ${q.status !== 'Converted' ? `<button data-cv-qt="${q.id}" class="px-2 py-1 bg-emerald-600 text-white rounded text-[11px] font-semibold">To SO</button>` : ''}
            <button data-pr-qt="${q.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
            ${canMod() ? `<button data-ed-qt="${q.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-qt="${q.id}" class="text-rose-600 px-1">Delete</button>` : ''}
          </td>
        </tr>`).join('');

    tbody.querySelectorAll('[data-insp-qt]').forEach(tr => tr.onclick = (e) => {
      if (e.target.closest('button')) return;
      const q = quotations.find(x => x.id === tr.dataset.inspQt);
      if (!q) return;
      Utils.openModal(`Quotation Details — ${q.quoteNo}`, `
        <div class="space-y-3 text-xs">
          <div class="p-3 bg-slate-50 rounded-xl border flex justify-between">
            <div><strong class="text-sm">${q.customerName}</strong><div class="text-slate-500">Valid: ${q.date} to ${q.validUntil}</div></div>
            <div class="text-right"><span class="badge ${q.status === 'Converted' ? 'bg-emerald-100 text-emerald-700' : 'bg-blue-100 text-blue-700'}">${q.status}</span><div class="text-base font-extrabold text-blue-700 mt-1">${Utils.formatMoney(q.grandTotal)}</div></div>
          </div>
          <table class="w-full text-xs text-left border rounded-xl overflow-hidden">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Item</th><th class="p-2 text-right">Qty</th><th class="p-2 text-right">Price</th><th class="p-2 text-right">Disc</th><th class="p-2 text-right">Net</th></tr></thead>
            <tbody class="divide-y">${(q.items || []).map(i => `<tr><td class="p-2 font-semibold">${i.name}</td><td class="p-2 text-right">${i.qty}</td><td class="p-2 text-right">${Utils.formatMoney(i.price)}</td><td class="p-2 text-right">${Number(i.discAmt) > 0 ? '-' + Utils.formatMoney(i.discAmt) : '-'}</td><td class="p-2 text-right font-bold">${Utils.formatMoney((i.qty * i.price) - (i.discAmt || 0))}</td></tr>`).join('')}</tbody>
          </table>
          ${q.note ? `<div class="p-3 bg-slate-50 rounded-xl border"><strong>Remarks:</strong><br/>${Utils.nl2br(q.note)}</div>` : ''}
        </div>`, 'lg');
    });
    tbody.querySelectorAll('[data-ed-qt]').forEach(b => b.onclick = () => openQtModal(quotations.find(x => x.id === b.dataset.edQt)));
    tbody.querySelectorAll('[data-dl-qt]').forEach(b => b.onclick = async () => { if (confirm('Delete quotation?')) { await DB.remove('quotations', b.dataset.dlQt); renderQuotations(container); } });
    tbody.querySelectorAll('[data-pr-qt]').forEach(b => b.onclick = () => {
      const q = quotations.find(x => x.id === b.dataset.prQt);
      Utils.printDocument({
        title: 'QUOTATION', docNo: q.quoteNo, date: q.date, dueDate: q.validUntil, statusBadge: (q.status || 'OPEN').toUpperCase(),
        partyTitle: 'Prepared For', partyName: q.customerName, partyMeta: Utils.nl2br(q.note || ''),
        bodyHTML: `<table><thead><tr><th>Description</th><th style="text-align:right;">Qty</th><th style="text-align:right;">Unit Price</th><th style="text-align:right;">Disc</th><th style="text-align:right;">Net Total</th></tr></thead>
          <tbody>${(q.items || []).map(i => `<tr><td><strong>${i.name}</strong></td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${Utils.formatMoney(i.price)}</td><td style="text-align:right;">${Number(i.discAmt) > 0 ? '-' + Utils.formatMoney(i.discAmt) : '-'}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney((i.qty * i.price) - (i.discAmt || 0))}</td></tr>`).join('')}</tbody></table>`,
        totalsHTML: `<div>Subtotal: ${Utils.formatMoney(q.subtotal)}</div>${q.voucherDiscAmt > 0 ? `<div>Voucher Discount: -${Utils.formatMoney(q.voucherDiscAmt)}</div>` : ''}<div>Tax: ${Utils.formatMoney(q.tax || 0)}</div><div style="font-size:15px;font-weight:800;margin-top:4px;border-top:2px solid #0f172a;padding-top:4px;">QUOTED TOTAL: ${Utils.formatMoney(q.grandTotal)}</div>`,
        settings, forceA4: true
      });
    });
    tbody.querySelectorAll('[data-cv-qt]').forEach(b => b.onclick = async () => {
      const q = quotations.find(x => x.id === b.dataset.cvQt);
      if (!q) return;
      const wh = warehouses[0];
      const items = (q.items || []).map(i => ({ ...i, warehouseId: wh?.id || '' }));
      q.status = 'Converted';
      await DB.save('quotations', q);
      window.ERP.pendingOrderExplosion = { targetRoute: 'sales', bomName: `Quotation ${q.quoteNo}`, items };
      window.ERP.navigate('sales');
    });
  };

  document.getElementById('qt-search').oninput = drawList;
  document.getElementById('btn-new-qt').onclick = () => openQtModal();
  document.getElementById('btn-exp-qt').onclick = () => ExcelTool.exportJSON(quotations, `Quotations_${Utils.today()}.xlsx`, 'Quotations');
  drawList();

  if (window.ERP?.pendingOrderExplosion?.targetRoute === 'quotations') {
    const exp = window.ERP.pendingOrderExplosion;
    window.ERP.pendingOrderExplosion = null;
    openQtModal(null, exp.items, `Exploded from BOM: ${exp.bomName}`);
  }
}

/* =========================================================
   3. COMPREHENSIVE SALES RETURNS / CREDIT NOTES (FULL FIFO + EDIT/DEL)
   ========================================================= */
export async function renderSalesReturns(container) {
  const [allReturns, sales, products, warehouses, settingsList] = await Promise.all([
    DB.getAll('returns'), DB.getAll('sales'), DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const saleReturns = allReturns.filter(r => r.type === 'SALE_RETURN');

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-sret" class="btn-primary"><i class="fa-solid fa-rotate-left"></i> New Sales Return (Credit Note)</button>
        <button id="btn-exp-sret" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
      </div>
      <input id="sr-search" class="input-field w-52 text-xs" placeholder="Search Credit Note, Invoice..." />
    </div>
    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr><th class="p-3">Credit Note (Click for Status)</th><th class="p-3">Date</th><th class="p-3">Ref Invoice</th><th class="p-3">Customer</th><th class="p-3">Settlement</th><th class="p-3 text-right">Return Value</th><th class="p-3 text-right">Actions</th></tr>
        </thead>
        <tbody id="sr-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const reverseSaleReturn = async (ret) => {
    await adjustStock((ret.items || []).map(i => ({ ...i, warehouseId: ret.warehouseId })), -1);
    await FIFO.removeByRef(ret.returnNo);
    if (ret.refundMethod === 'Deduct Credit Due') {
      const allS = await DB.getAll('sales');
      const s = allS.find(x => x.id === ret.refDocId);
      if (s) { s.dueAmount = Number(s.dueAmount || 0) + Number(ret.totalAmount || 0); s.paymentStatus = s.dueAmount > 0 ? 'Partial' : 'Paid'; await DB.save('sales', s); }
    } else {
      const pays = await DB.getAll('payments');
      for (const py of pays.filter(x => x.refNo === ret.returnNo)) await DB.remove('payments', py.id);
    }
  };

  const openSretModal = (existing = null) => {
    if (!sales.length) return Utils.toast('No sales invoices available', 'error');
    const selectedId = existing?.refDocId || sales[sales.length - 1].id;
    Utils.openModal(existing ? `Edit Sales Return: ${existing.returnNo}` : 'Create Sales Return (Credit Note)', `
      <form id="f-sret" class="space-y-3">
        <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
          <div><label class="text-xs font-semibold">Return Date</label><input id="sr-date" type="date" class="input-field text-xs" value="${existing?.date || Utils.today()}" required></div>
          <div><label class="text-xs font-semibold">Reference Invoice</label>
            <select id="sr-doc" class="input-field text-xs" ${existing ? 'disabled' : ''}>${sales.slice().reverse().map(s => `<option value="${s.id}" ${s.id === selectedId ? 'selected' : ''}>${s.invoiceNo} — ${s.customerName}</option>`).join('')}</select>
          </div>
          <div><label class="text-xs font-semibold">Restock Into Warehouse</label>
            <select id="sr-wh" class="input-field text-xs">${warehouses.map(w => `<option value="${w.id}" ${w.id === existing?.warehouseId ? 'selected' : ''}>${w.name}</option>`).join('')}</select>
          </div>
        </div>
        <div class="border rounded-xl overflow-x-auto max-h-56">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Item</th><th class="p-2 text-right">Orig Qty</th><th class="p-2 text-right">Unit Rate</th><th class="p-2 w-24 text-center">Return Qty</th><th class="p-2 text-right">Line Credit</th></tr></thead>
            <tbody id="sr-items" class="divide-y"></tbody>
          </table>
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Refund Settlement</label>
            <select id="sr-meth" class="input-field text-xs">
              <option value="Deduct Credit Due" ${existing?.refundMethod === 'Deduct Credit Due' ? 'selected' : ''}>Deduct from Customer A/R Due</option>
              <option value="Cash Refund" ${existing?.refundMethod === 'Cash Refund' ? 'selected' : ''}>Cash Refund</option>
              <option value="Bank/Wallet Refund" ${existing?.refundMethod === 'Bank/Wallet Refund' ? 'selected' : ''}>Bank / KBZPay Refund</option>
            </select>
          </div>
          <div><label class="text-xs font-semibold">Return Reason / Inspection Notes (Paragraph) *</label><textarea id="sr-reason" rows="2" class="input-field text-xs" required>${existing?.reason || ''}</textarea></div>
        </div>
        <div class="flex justify-between items-center pt-2 border-t">
          <div class="font-bold text-sm">Credit Note Total: <span id="sr-tot" class="text-rose-600">0</span></div>
          <div class="flex gap-2"><button type="button" onclick="window.ERP.closeModal()" class="btn-secondary">${i18n.t('cancel')}</button><button type="submit" class="btn-primary">Save Credit Note</button></div>
        </div>
      </form>
    `, 'xl');

    const draw = () => {
      const sale = sales.find(s => s.id === document.getElementById('sr-doc').value);
      const tbody = document.getElementById('sr-items');
      tbody.innerHTML = (sale?.items || []).map((i, idx) => {
        const netRate = i.qty > 0 ? ((Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0)) / Number(i.qty) : Number(i.price);
        const prev = existing?.items?.find(x => x.productId === i.productId)?.qty || 0;
        return `
          <tr>
            <td class="p-2 font-semibold">${i.name}</td>
            <td class="p-2 text-right">${i.qty}</td>
            <td class="p-2 text-right">${Utils.formatMoney(netRate)}</td>
            <td class="p-2"><input type="number" min="0" max="${i.qty}" value="${prev}" data-sri="${idx}" data-srr="${netRate}" class="input-field text-xs py-1 text-center"></td>
            <td class="p-2 text-right font-bold" id="sr-lt-${idx}">${Utils.formatMoney(prev * netRate)}</td>
          </tr>`;
      }).join('');
      const calc = () => {
        let sum = 0;
        tbody.querySelectorAll('[data-sri]').forEach(el => {
          const v = Number(el.value || 0) * Number(el.dataset.srr);
          sum += v;
          const cell = document.getElementById(`sr-lt-${el.dataset.sri}`);
          if (cell) cell.textContent = Utils.formatMoney(v);
        });
        document.getElementById('sr-tot').textContent = Utils.formatMoney(sum);
      };
      tbody.querySelectorAll('[data-sri]').forEach(el => el.oninput = calc);
      calc();
    };
    document.getElementById('sr-doc').onchange = draw;
    draw();

    document.getElementById('f-sret').onsubmit = async (e) => {
      e.preventDefault();
      const sale = sales.find(s => s.id === document.getElementById('sr-doc').value);
      const whId = document.getElementById('sr-wh').value;
      const date = document.getElementById('sr-date').value;
      const method = document.getElementById('sr-meth').value;
      const retItems = [];
      let totalAmount = 0;
      document.querySelectorAll('[data-sri]').forEach(el => {
        const qty = Number(el.value || 0);
        if (qty > 0) {
          const orig = sale.items[el.dataset.sri];
          const rate = Number(el.dataset.srr);
          retItems.push({ productId: orig.productId, name: orig.name, warehouseId: whId, qty, unitRate: rate, cost: Number(orig.cost || 0) });
          totalAmount += qty * rate;
        }
      });
      if (!retItems.length) return Utils.toast('Enter at least one return quantity', 'error');

      if (existing) await reverseSaleReturn(existing);
      const returnNo = existing?.returnNo || Utils.genDocNo('CN');
      await adjustStock(retItems, 1);
      for (const ri of retItems) {
        await FIFO.addLayer({ productId: ri.productId, warehouseId: whId, qty: ri.qty, unitCost: ri.cost, date, refNo: returnNo, source: 'SALE_RETURN' });
      }

      if (method === 'Deduct Credit Due') {
        sale.dueAmount = Math.max(0, Number(sale.dueAmount || 0) - totalAmount);
        sale.paymentStatus = sale.dueAmount === 0 ? 'Paid' : 'Partial';
        await DB.save('sales', sale);
      } else {
        await DB.save('payments', { date, refNo: returnNo, partyName: `${sale.customerName} (Return)`, direction: 'OUT', method, amount: totalAmount });
      }
      await DB.save('returns', { ...(existing || {}), returnNo, date, type: 'SALE_RETURN', refDocId: sale.id, refDocNo: sale.invoiceNo, partyName: sale.customerName, warehouseId: whId, refundMethod: method, reason: document.getElementById('sr-reason').value.trim(), items: retItems, totalAmount });
      await Audit.log(existing ? 'SALE_RETURN_EDITED' : 'SALE_RETURN', 'sales', `${returnNo}: ${totalAmount}`);
      Utils.closeModal(); Utils.toast(`Credit Note ${returnNo} saved!`); renderSalesReturns(container);
    };
  };

  const drawList = () => {
    const q = document.getElementById('sr-search').value.trim().toLowerCase();
    const list = saleReturns.filter(r => !q || `${r.returnNo} ${r.refDocNo} ${r.partyName}`.toLowerCase().includes(q)).slice().reverse();
    const tbody = document.getElementById('sr-tbody');
    tbody.innerHTML = !list.length ? `<tr><td colspan="7" class="p-8 text-center text-slate-400">No sales returns recorded.</td></tr>` :
      list.map(r => `
        <tr class="clickable-row" data-insp-sr="${r.id}">
          <td class="p-3 font-mono font-bold">${r.returnNo}</td>
          <td class="p-3">${r.date}</td>
          <td class="p-3 font-mono">${r.refDocNo}</td>
          <td class="p-3 font-semibold">${r.partyName}</td>
          <td class="p-3"><span class="badge bg-blue-50 text-blue-700">${r.refundMethod}</span></td>
          <td class="p-3 text-right font-bold text-rose-600" data-sort="${r.totalAmount}">${Utils.formatMoney(r.totalAmount)}</td>
          <td class="p-3 text-right whitespace-nowrap space-x-1">
            <button data-pr-sr="${r.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
            ${canMod() ? `<button data-ed-sr="${r.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-sr="${r.id}" class="text-rose-600 px-1">Delete</button>` : ''}
          </td>
        </tr>`).join('');

    tbody.querySelectorAll('[data-insp-sr]').forEach(tr => tr.onclick = (e) => {
      if (e.target.closest('button')) return;
      const r = saleReturns.find(x => x.id === tr.dataset.inspSr);
      if (!r) return;
      Utils.openModal(`Credit Note Status — ${r.returnNo}`, `
        <div class="space-y-3 text-xs">
          <div class="p-3 bg-emerald-50 border border-emerald-200 rounded-xl flex justify-between">
            <div><strong>Restocked &amp; FIFO Restored</strong><div class="text-slate-600">Ref Invoice: ${r.refDocNo} • Customer: ${r.partyName}</div></div>
            <div class="text-right font-extrabold text-rose-600 text-base">${Utils.formatMoney(r.totalAmount)}<div class="text-[11px] text-slate-500">${r.refundMethod}</div></div>
          </div>
          <table class="w-full text-xs border rounded-xl overflow-hidden"><thead class="bg-slate-50 border-b"><tr><th class="p-2">Item</th><th class="p-2 text-right">Qty</th><th class="p-2 text-right">Rate</th><th class="p-2 text-right">Total</th></tr></thead><tbody class="divide-y">${(r.items || []).map(i => `<tr><td class="p-2 font-semibold">${i.name}</td><td class="p-2 text-right">${i.qty}</td><td class="p-2 text-right">${Utils.formatMoney(i.unitRate)}</td><td class="p-2 text-right font-bold">${Utils.formatMoney(i.qty * i.unitRate)}</td></tr>`).join('')}</tbody></table>
          <div class="p-3 bg-slate-50 rounded-xl border"><strong>Reason:</strong><br/>${Utils.nl2br(r.reason)}</div>
        </div>`, 'lg');
    });
    tbody.querySelectorAll('[data-ed-sr]').forEach(b => b.onclick = () => openSretModal(saleReturns.find(x => x.id === b.dataset.edSr)));
    tbody.querySelectorAll('[data-dl-sr]').forEach(b => b.onclick = async () => {
      const r = saleReturns.find(x => x.id === b.dataset.dlSr);
      if (!r || !confirm(`Delete Credit Note ${r.returnNo} and reverse restock?`)) return;
      await reverseSaleReturn(r); await DB.remove('returns', r.id); renderSalesReturns(container);
    });
    tbody.querySelectorAll('[data-pr-sr]').forEach(b => b.onclick = () => {
      const r = saleReturns.find(x => x.id === b.dataset.prSr);
      Utils.printDocument({
        title: 'CREDIT NOTE (SALES RETURN)', docNo: r.returnNo, date: r.date, statusBadge: 'PROCESSED',
        partyTitle: 'Customer', partyName: r.partyName, partyMeta: `Ref Invoice: ${r.refDocNo}<br/>Reason: ${Utils.nl2br(r.reason)}`,
        bodyHTML: `<table><thead><tr><th>Item</th><th style="text-align:right;">Qty</th><th style="text-align:right;">Rate</th><th style="text-align:right;">Credit</th></tr></thead><tbody>${(r.items || []).map(i => `<tr><td>${i.name}</td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${Utils.formatMoney(i.unitRate)}</td><td style="text-align:right;font-weight:700;">${Utils.formatMoney(i.qty * i.unitRate)}</td></tr>`).join('')}</tbody></table>`,
        totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL CREDIT: ${Utils.formatMoney(r.totalAmount)}</div><div>Settlement: ${r.refundMethod}</div>`,
        settings, forceA4: true
      });
    });
  };

  document.getElementById('sr-search').oninput = drawList;
  document.getElementById('btn-new-sret').onclick = () => openSretModal();
  document.getElementById('btn-exp-sret').onclick = () => ExcelTool.exportJSON(saleReturns, `Sales_Returns_${Utils.today()}.xlsx`, 'SalesReturns');
  drawList();
}

/* =========================================================
   4. CUSTOMERS (360° PROFILE INSPECTOR + PARAGRAPH ADDRESS)
   ========================================================= */
export async function renderCustomers(container) {
  const [customers, tiers, terms, sales, deliveries] = await Promise.all([
    DB.getAll('customers'), DB.getAll('customerTiers'), DB.getAll('paymentTerms'), DB.getAll('sales'), DB.getAll('deliveries')
  ]);

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-add-cust" class="btn-primary"><i class="fa-solid fa-user-plus"></i> Add Customer</button>
        <button id="btn-exp-cust" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-cust" accept=".xlsx,.csv" class="hidden" /></label>
      </div>
      <input id="cust-search" class="input-field w-56 text-xs" placeholder="Search customer..." />
    </div>
    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr><th class="p-3">Customer (Click for 360° Profile)</th><th class="p-3">Contact / Address</th><th class="p-3">Price Tier</th><th class="p-3 text-right">Lifetime Spend</th><th class="p-3 text-right">A/R Due</th><th class="p-3 text-right">Actions</th></tr>
        </thead>
        <tbody id="cust-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const openCustModal = (existing = null) => {
    const c = existing || { code: `CUST-${Math.floor(100 + Math.random() * 900)}`, name: '', phone: '', email: '', address: '', note: '', tierId: tiers[0]?.id || '', paymentTermId: terms[0]?.id || '', totalSpent: 0 };
    Utils.openModal(existing ? 'Edit Customer' : 'Add Customer', `
      <form id="f-cust" class="space-y-3">
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Code</label><input id="cu-code" class="input-field" value="${c.code || ''}" required></div>
          <div><label class="text-xs font-semibold">Customer Name *</label><input id="cu-name" class="input-field" value="${c.name}" required></div>
          <div><label class="text-xs font-semibold">Phone</label><input id="cu-ph" class="input-field" value="${c.phone || ''}"></div>
          <div><label class="text-xs font-semibold">Email</label><input id="cu-em" type="email" class="input-field" value="${c.email || ''}"></div>
          <div><label class="text-xs font-semibold">Price Tier</label><select id="cu-tier" class="input-field">${tiers.map(t => `<option value="${t.id}" ${t.id === c.tierId ? 'selected' : ''}>${t.name} (-${t.discountPct}%)</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">Payment Term</label><select id="cu-term" class="input-field">${terms.map(t => `<option value="${t.id}" ${t.id === c.paymentTermId ? 'selected' : ''}>${t.name}</option>`).join('')}</select></div>
        </div>
        <div><label class="text-xs font-semibold">Full Address (Paragraph)</label><textarea id="cu-addr" rows="3" class="input-field">${c.address || ''}</textarea></div>
        <div><label class="text-xs font-semibold">Customer Notes / Remarks (Paragraph)</label><textarea id="cu-note" rows="2" class="input-field">${c.note || ''}</textarea></div>
        <button type="submit" class="btn-primary w-full justify-center">Save Customer</button>
      </form>`, 'md');
    document.getElementById('f-cust').onsubmit = async (e) => {
      e.preventDefault();
      await DB.save('customers', { ...c, code: document.getElementById('cu-code').value.trim(), name: document.getElementById('cu-name').value.trim(), phone: document.getElementById('cu-ph').value.trim(), email: document.getElementById('cu-em').value.trim(), tierId: document.getElementById('cu-tier').value, paymentTermId: document.getElementById('cu-term').value, address: document.getElementById('cu-addr').value.trim(), note: document.getElementById('cu-note').value.trim() });
      Utils.closeModal(); Utils.toast('Customer saved!'); renderCustomers(container);
    };
  };

  const draw = () => {
    const q = document.getElementById('cust-search').value.trim().toLowerCase();
    const list = customers.filter(c => !q || `${c.code || ''} ${c.name} ${c.phone || ''}`.toLowerCase().includes(q));
    const tbody = document.getElementById('cust-tbody');
    tbody.innerHTML = list.map(c => {
      const t = tiers.find(x => x.id === c.tierId) || { name: 'Regular', discountPct: 0 };
      const arDue = sales.filter(s => s.customerId === c.id).reduce((a, b) => a + Number(b.dueAmount || 0), 0);
      return `
        <tr class="clickable-row" data-insp-c="${c.id}">
          <td class="p-3"><div class="font-bold text-slate-800">${c.name}</div><div class="font-mono text-[11px] text-slate-400">${c.code || '-'}</div></td>
          <td class="p-3"><div>${c.phone || '-'} ${c.email ? '• ' + c.email : ''}</div><div class="text-slate-400 max-w-[200px] truncate">${c.address || ''}</div></td>
          <td class="p-3"><span class="badge bg-indigo-50 text-indigo-700">${t.name} (-${t.discountPct}%)</span></td>
          <td class="p-3 text-right font-semibold" data-sort="${c.totalSpent || 0}">${Utils.formatMoney(c.totalSpent || 0)}</td>
          <td class="p-3 text-right font-bold ${arDue > 0 ? 'text-amber-600' : 'text-emerald-600'}" data-sort="${arDue}">${Utils.formatMoney(arDue)}</td>
          <td class="p-3 text-right whitespace-nowrap space-x-2">${canMod() ? `<button data-ed-c="${c.id}" class="text-blue-600 font-semibold">Edit</button><button data-dl-c="${c.id}" class="text-rose-600">Delete</button>` : ''}</td>
        </tr>`;
    }).join('');

    tbody.querySelectorAll('[data-insp-c]').forEach(tr => tr.onclick = (e) => {
      if (e.target.closest('button')) return;
      const c = customers.find(x => x.id === tr.dataset.inspC);
      const cSales = sales.filter(s => s.customerId === c.id).slice(-8).reverse();
      const cDels = deliveries.filter(d => d.customerName === c.name).slice(-5).reverse();
      const arDue = sales.filter(s => s.customerId === c.id).reduce((a, b) => a + Number(b.dueAmount || 0), 0);
      Utils.openModal(`360° Customer Profile — ${c.name}`, `
        <div class="space-y-3 text-xs">
          <div class="grid grid-cols-3 gap-2.5">
            <div class="p-3 bg-blue-50 rounded-xl border border-blue-200"><div class="text-slate-500">Total Orders</div><div class="text-lg font-extrabold text-blue-700">${sales.filter(s => s.customerId === c.id).length}</div></div>
            <div class="p-3 bg-emerald-50 rounded-xl border border-emerald-200"><div class="text-slate-500">Lifetime Spend</div><div class="text-lg font-extrabold text-emerald-700">${Utils.formatMoney(c.totalSpent || 0)}</div></div>
            <div class="p-3 bg-amber-50 rounded-xl border border-amber-200"><div class="text-slate-500">A/R Balance Due</div><div class="text-lg font-extrabold text-amber-700">${Utils.formatMoney(arDue)}</div></div>
          </div>
          <div class="p-3 bg-slate-50 rounded-xl border"><div><strong>Address:</strong> ${Utils.nl2br(c.address || '-')}</div>${c.note ? `<div class="mt-1"><strong>Note:</strong> ${Utils.nl2br(c.note)}</div>` : ''}</div>
          <div class="card p-3"><div class="font-bold mb-1.5">Recent Orders (${cSales.length})</div>${!cSales.length ? '<p class="text-slate-400">No orders yet.</p>' : cSales.map(s => `<div class="py-1 border-b last:border-0 flex justify-between"><span><strong class="font-mono">${s.invoiceNo}</strong> (${s.date})</span><span><span class="badge bg-slate-100 mr-1">${s.paymentStatus}</span><strong>${Utils.formatMoney(s.grandTotal)}</strong></span></div>`).join('')}</div>
          <div class="card p-3"><div class="font-bold mb-1.5">Recent Deliveries (${cDels.length})</div>${!cDels.length ? '<p class="text-slate-400">No deliveries.</p>' : cDels.map(d => `<div class="py-1 border-b last:border-0 flex justify-between"><span><strong class="font-mono">${d.deliveryNo}</strong> (${d.date})</span><span class="badge bg-blue-100 text-blue-700">${d.status}</span></div>`).join('')}</div>
        </div>`, 'lg');
    });
    tbody.querySelectorAll('[data-ed-c]').forEach(b => b.onclick = () => openCustModal(customers.find(x => x.id === b.dataset.edC)));
    tbody.querySelectorAll('[data-dl-c]').forEach(b => b.onclick = async () => { if (confirm('Delete customer?')) { await DB.remove('customers', b.dataset.dlC); renderCustomers(container); } });
  };

  document.getElementById('cust-search').oninput = draw;
  document.getElementById('btn-add-cust').onclick = () => openCustModal();
  document.getElementById('btn-exp-cust').onclick = () => ExcelTool.exportJSON(customers, `Customers_${Utils.today()}.xlsx`, 'Customers');
  document.getElementById('inp-imp-cust').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) if (r.Name) await DB.save('customers', { code: r.Code || `CUST-${Math.floor(100 + Math.random() * 900)}`, name: r.Name, phone: r.Phone || '', email: r.Email || '', address: r.Address || '', note: r.Note || '', tierId: tiers[0]?.id || '', paymentTermId: terms[0]?.id || '', totalSpent: 0 });
    renderCustomers(container);
  });
  draw();
}