import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Audit } from '../core/audit.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;

export async function renderConsignmentIn(container) {
  return renderConsignmentView(container, 'IN');
}

export async function renderConsignmentOut(container) {
  return renderConsignmentView(container, 'OUT');
}

async function renderConsignmentView(container, mode) {
  const isIn = mode === 'IN'; // IN = Vendor consigned to us | OUT = We consigned to Dealer/Customer
  const [allCons, suppliers, customers, products, warehouses, payMethods, settingsList] = await Promise.all([
    DB.getAll('consignments'), DB.getAll('suppliers'), DB.getAll('customers'),
    DB.getAll('products'), DB.getAll('warehouses'), DB.getAll('paymentMethods'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const parties = isIn ? suppliers : customers;
  const list = allCons.filter(c => c.mode === mode);

  const openCount = list.filter(c => c.status !== 'Closed').length;
  const totalConsignedVal = list.reduce((s, c) => s + Number(c.totalValue || 0), 0);
  const totalSettled = list.reduce((s, c) => s + Number(c.settledAmount || 0), 0);
  const remValue = list.reduce((s, c) => s + (c.items || []).reduce((a, i) => a + (Math.max(0, Number(i.qty) - Number(i.soldQty || 0) - Number(i.returnedQty || 0)) * Number(i.unitPrice || 0)), 0), 0);

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Active ${isIn ? 'Vendor' : 'Dealer'} Consignments</p><p class="text-xl font-bold text-blue-600">${openCount} <span class="text-xs text-slate-400">/ ${list.length}</span></p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Consigned Value</p><p class="text-xl font-bold text-slate-800">${Utils.formatMoney(totalConsignedVal)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Remaining Unsold Value</p><p class="text-xl font-bold text-amber-600">${Utils.formatMoney(remValue)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Settled (${isIn ? 'Paid' : 'Collected'})</p><p class="text-xl font-bold text-emerald-600">${Utils.formatMoney(totalSettled)}</p></div>
    </div>

    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <div class="flex flex-wrap gap-2">
        <button id="btn-new-con" class="btn-primary"><i class="fa-solid fa-plus"></i> New Consignment ${isIn ? 'In (Receive)' : 'Out (Dispatch)'}</button>
        <button id="btn-exp-con" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-con" accept=".xlsx,.csv" class="hidden"></label>
      </div>
      <input id="con-search" class="input-field w-52 text-xs" placeholder="Search Ref, Party..." />
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr>
            <th class="p-3">Consignment No (Click for 360° Status)</th><th class="p-3">Date / Due</th>
            <th class="p-3">${isIn ? 'Vendor / Supplier' : 'Dealer / Customer'}</th><th class="p-3">Warehouse</th>
            <th class="p-3">Progress (Sold / Ret / Rem)</th><th class="p-3 text-right">Settled / Value</th>
            <th class="p-3">Status</th><th class="p-3 text-right">Actions</th>
          </tr>
        </thead>
        <tbody id="con-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const syncStock = async (whId, items, deltaSign) => {
    const allP = await DB.getAll('products');
    for (const i of items) {
      const p = allP.find(x => x.id === i.productId);
      if (p) {
        p.stock = p.stock || {};
        p.stock[whId] = Number(p.stock[whId] || 0) + (deltaSign * Number(i.qty || 0));
        await DB.save('products', p);
      }
    }
  };

  const openInspector = (c) => {
    const totQty = (c.items || []).reduce((a, i) => a + Number(i.qty || 0), 0);
    const soldQty = (c.items || []).reduce((a, i) => a + Number(i.soldQty || 0), 0);
    const retQty = (c.items || []).reduce((a, i) => a + Number(i.returnedQty || 0), 0);
    const remQty = Math.max(0, totQty - soldQty - retQty);

    Utils.openModal(`360° Consignment ${isIn ? 'IN' : 'OUT'} — ${c.consNo}`, `
      <div class="space-y-4 text-xs">
        <div class="grid grid-cols-2 md:grid-cols-4 gap-2.5">
          <div class="p-3 rounded-xl bg-blue-50 border border-blue-200"><div class="text-slate-500">Consigned Qty</div><div class="text-lg font-extrabold text-blue-700">${totQty}</div></div>
          <div class="p-3 rounded-xl bg-emerald-50 border border-emerald-200"><div class="text-slate-500">Sold &amp; Settled</div><div class="text-lg font-extrabold text-emerald-700">${soldQty} (${Utils.formatMoney(c.settledAmount || 0)})</div></div>
          <div class="p-3 rounded-xl bg-slate-50 border"><div class="text-slate-500">Returned Unsold</div><div class="text-lg font-extrabold text-slate-700">${retQty}</div></div>
          <div class="p-3 rounded-xl bg-amber-50 border border-amber-200"><div class="text-slate-500">Remaining Open</div><div class="text-lg font-extrabold text-amber-700">${remQty}</div></div>
        </div>

        <div class="p-3 bg-slate-50 rounded-xl border flex justify-between">
          <div><strong class="text-sm">${c.partyName}</strong><div class="text-slate-500">Warehouse: ${c.warehouseName} | Commission: ${c.commissionPct || 0}%</div></div>
          <div class="text-right"><div>Date: ${c.date} • Settlement Due: ${c.dueDate || '-'}</div><span class="badge ${c.status === 'Closed' ? 'bg-emerald-100 text-emerald-700' : 'bg-blue-100 text-blue-700'} mt-1">${c.status}</span></div>
        </div>

        <table class="w-full text-xs text-left border rounded-xl overflow-hidden">
          <thead class="bg-slate-50 border-b"><tr><th class="p-2">Product</th><th class="p-2 text-right">Consigned</th><th class="p-2 text-right">Sold</th><th class="p-2 text-right">Returned</th><th class="p-2 text-right">Remaining</th><th class="p-2 text-right">Unit Rate</th></tr></thead>
          <tbody class="divide-y">
            ${(c.items || []).map(i => {
              const rem = Math.max(0, Number(i.qty) - Number(i.soldQty || 0) - Number(i.returnedQty || 0));
              return `<tr><td class="p-2 font-semibold">${i.name}</td><td class="p-2 text-right">${i.qty}</td><td class="p-2 text-right text-emerald-700 font-bold">${i.soldQty || 0}</td><td class="p-2 text-right text-slate-500">${i.returnedQty || 0}</td><td class="p-2 text-right font-bold text-amber-700">${rem}</td><td class="p-2 text-right">${Utils.formatMoney(i.unitPrice)}</td></tr>`;
            }).join('')}
          </tbody>
        </table>

        ${(c.settlements || []).length ? `
          <div class="card p-3"><div class="font-bold mb-1">Settlement &amp; Return Log</div>
            ${c.settlements.map(st => `<div class="py-1 border-b last:border-0 flex justify-between"><span><span class="badge bg-slate-100 mr-1">${st.type}</span>${st.date} — ${st.note}</span><strong>${st.amount ? Utils.formatMoney(st.amount) : ''}</strong></div>`).join('')}
          </div>` : ''}

        ${c.note ? `<div class="p-3 bg-slate-50 rounded-xl border"><strong>Agreement / Remarks:</strong><br/>${Utils.nl2br(c.note)}</div>` : ''}

        <div class="flex flex-wrap justify-end gap-2 pt-2 border-t">
          ${remQty > 0 ? `
            <button id="insp-con-settle" class="btn-primary text-xs"><i class="fa-solid fa-hand-holding-dollar"></i> Record Sold &amp; Settle</button>
            <button id="insp-con-ret" class="btn-secondary text-xs"><i class="fa-solid fa-rotate-left text-amber-600"></i> Return Unsold</button>` : ''}
          <button id="insp-con-pr" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Print Note</button>
        </div>
      </div>`, 'xl');

    if (remQty > 0) {
      document.getElementById('insp-con-settle').onclick = () => { Utils.closeModal(); openSettleOrReturnModal(c, 'SETTLE'); };
      document.getElementById('insp-con-ret').onclick = () => { Utils.closeModal(); openSettleOrReturnModal(c, 'RETURN'); };
    }
    document.getElementById('insp-con-pr').onclick = () => printConsignment(c, settings);
  };

  const openSettleOrReturnModal = (c, actionType) => {
    const isSettle = actionType === 'SETTLE';
    Utils.openModal(`${isSettle ? 'Record Consignment Sales & Settlement' : 'Return Unsold Consignment Stock'} — ${c.consNo}`, `
      <form id="f-con-act" class="space-y-3">
        <div class="border rounded-xl overflow-x-auto">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2">Product</th><th class="p-2 text-right">Remaining Qty</th><th class="p-2 text-right">Unit Rate</th><th class="p-2 w-24 text-center">${isSettle ? 'Sold Qty' : 'Return Qty'}</th></tr></thead>
            <tbody class="divide-y">
              ${(c.items || []).map((i, idx) => {
                const rem = Math.max(0, Number(i.qty) - Number(i.soldQty || 0) - Number(i.returnedQty || 0));
                return `<tr><td class="p-2 font-semibold">${i.name}</td><td class="p-2 text-right font-bold">${rem}</td><td class="p-2 text-right">${Utils.formatMoney(i.unitPrice)}</td><td class="p-2"><input type="number" min="0" max="${rem}" value="0" data-ca="${idx}" class="input-field text-xs py-1 text-center" ${rem === 0 ? 'disabled' : ''}></td></tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>
        ${isSettle ? `
          <div class="grid grid-cols-2 gap-3">
            <div><label class="text-xs font-semibold">Settlement Method</label><select id="ca-pm" class="input-field text-xs">${payMethods.filter(m => m.type !== 'Credit').map(m => `<option>${m.name}</option>`).join('')}</select></div>
            <div class="flex items-end justify-end text-sm font-bold">Net Settlement (After ${c.commissionPct || 0}% Comm): <span id="ca-net" class="text-emerald-600 ml-1">0</span></div>
          </div>` : ''}
        <div><label class="text-xs font-semibold">Remarks (Paragraph)</label><textarea id="ca-note" rows="2" class="input-field text-xs"></textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t"><button type="submit" class="btn-primary">Confirm ${isSettle ? 'Settlement' : 'Return'}</button></div>
      </form>`, 'lg');

    const calcNet = () => {
      let gross = 0;
      document.querySelectorAll('[data-ca]').forEach(el => {
        const i = c.items[el.dataset.ca];
        gross += Number(el.value || 0) * Number(i.unitPrice || 0);
      });
      const net = Math.round(gross * (1 - (Number(c.commissionPct || 0) / 100)));
      const elNet = document.getElementById('ca-net');
      if (elNet) elNet.textContent = Utils.formatMoney(net);
      return { gross, net };
    };
    document.querySelectorAll('[data-ca]').forEach(el => el.oninput = calcNet);

    document.getElementById('f-con-act').onsubmit = async (e) => {
      e.preventDefault();
      const moved = [];
      document.querySelectorAll('[data-ca]').forEach(el => {
        const q = Number(el.value || 0);
        if (q > 0) moved.push({ idx: Number(el.dataset.ca), qty: q, item: c.items[el.dataset.ca] });
      });
      if (!moved.length) return Utils.toast('Enter quantity for at least one item', 'error');

      const { net } = calcNet();
      const note = document.getElementById('ca-note').value.trim();
      c.settlements = c.settlements || [];

      if (isSettle) {
        const method = document.getElementById('ca-pm').value;
        moved.forEach(m => { c.items[m.idx].soldQty = Number(c.items[m.idx].soldQty || 0) + m.qty; });
        c.settledAmount = Number(c.settledAmount || 0) + net;
        c.settlements.push({ date: Utils.today(), type: 'SETTLE', amount: net, note: `${moved.reduce((a, b) => a + b.qty, 0)} units via ${method}. ${note}` });
        await DB.save('payments', {
          date: Utils.today(), refNo: c.consNo, partyName: `${c.partyName} (Consignment ${mode})`,
          direction: isIn ? 'OUT' : 'IN', method, amount: net
        });
      } else {
        // Return Unsold: If IN (we return to vendor -> deduct our stock); If OUT (dealer returns to us -> restore our stock)
        for (const m of moved) {
          c.items[m.idx].returnedQty = Number(c.items[m.idx].returnedQty || 0) + m.qty;
          await syncStock(c.warehouseId, [{ productId: m.item.productId, qty: m.qty }], isIn ? -1 : 1);
          if (isIn) await FIFO.consume({ productId: m.item.productId, warehouseId: c.warehouseId, qty: m.qty, fallbackCost: m.item.unitPrice });
          else await FIFO.addLayer({ productId: m.item.productId, warehouseId: c.warehouseId, qty: m.qty, unitCost: m.item.cost || m.item.unitPrice, refNo: `${c.consNo}-RET`, source: 'CONSIGN_RET' });
        }
        c.settlements.push({ date: Utils.today(), type: 'RETURN', amount: 0, note: `Returned ${moved.reduce((a, b) => a + b.qty, 0)} unsold units. ${note}` });
      }

      const stillOpen = c.items.some(i => (Number(i.qty) - Number(i.soldQty || 0) - Number(i.returnedQty || 0)) > 0);
      c.status = stillOpen ? 'Partial' : 'Closed';
      await DB.save('consignments', c);
      await Audit.log(`CONSIGN_${actionType}`, 'consignment', `${c.consNo} (${c.status})`);
      Utils.closeModal(); Utils.toast(`${c.consNo} updated!`); renderConsignmentView(container, mode);
    };
  };

  const openConModal = () => {
    const lines = products[0] ? [{ productId: products[0].id, qty: 5, unitPrice: isIn ? (products[0].cost || 0) : (products[0].price || 0) }] : [];
    Utils.openModal(`New Consignment ${isIn ? 'In (From Vendor)' : 'Out (To Dealer / Customer)'}`, `
      <form id="f-con" class="space-y-3">
        <div class="grid grid-cols-2 md:grid-cols-4 gap-3">
          <div><label class="text-xs font-semibold">Date</label><input id="cn-date" type="date" class="input-field text-xs" value="${Utils.today()}" required></div>
          <div><label class="text-xs font-semibold">Settlement Due Date</label><input id="cn-due" type="date" class="input-field text-xs" value="${Utils.addDays(Utils.today(), 30)}" required></div>
          <div><label class="text-xs font-semibold">${isIn ? 'Vendor / Supplier' : 'Dealer / Customer'}</label><select id="cn-party" class="input-field text-xs">${parties.map(p => `<option value="${p.id}">${p.name}</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">Warehouse</label><select id="cn-wh" class="input-field text-xs">${warehouses.map(w => `<option value="${w.id}">${w.name}</option>`).join('')}</select></div>
        </div>
        <div class="flex justify-between items-center pt-1">
          <span class="text-xs font-bold">Consignment Items</span>
          <button type="button" id="cn-add" class="btn-primary text-xs py-1">+ Add Item</button>
        </div>
        <div class="border rounded-xl overflow-x-auto max-h-56">
          <table class="w-full text-xs text-left">
            <thead class="bg-slate-50 border-b"><tr><th class="p-2 min-w-[220px]">Product</th><th class="p-2 w-20">Qty</th><th class="p-2 w-32">Agreed Unit Price</th><th class="p-2 text-right">Value</th><th class="p-2 w-8"></th></tr></thead>
            <tbody id="cn-lines" class="divide-y"></tbody>
          </table>
        </div>
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Commission / Margin % (Deducted on Settlement)</label><input id="cn-comm" type="number" min="0" max="100" step="0.5" value="10" class="input-field text-xs"></div>
          <div class="flex items-end justify-end font-extrabold text-sm text-blue-700">Total Consigned Value: <span id="cn-tot" class="ml-1">0</span></div>
        </div>
        <div><label class="text-xs font-semibold">Consignment Terms &amp; Remarks (Paragraph)</label><textarea id="cn-note" rows="2" class="input-field text-xs"></textarea></div>
        <div class="flex justify-end gap-2 pt-2 border-t"><button type="submit" class="btn-primary">Confirm Consignment</button></div>
      </form>`, 'xl');

    const drawLines = () => {
      let tot = 0;
      const tbody = document.getElementById('cn-lines');
      tbody.innerHTML = lines.map((l, idx) => {
        const val = Number(l.qty || 0) * Number(l.unitPrice || 0);
        tot += val;
        return `<tr>
          <td class="p-1.5"><select data-cp="${idx}" class="input-field text-xs py-1">${products.map(p => `<option value="${p.id}" ${p.id === l.productId ? 'selected' : ''}>${p.name} (${p.sku})</option>`).join('')}</select></td>
          <td class="p-1.5"><input type="number" min="1" data-cq="${idx}" class="input-field text-xs py-1 text-center" value="${l.qty}"></td>
          <td class="p-1.5"><input type="number" min="0" data-cpr="${idx}" class="input-field text-xs py-1 text-right" value="${l.unitPrice}"></td>
          <td class="p-1.5 text-right font-bold">${Utils.formatMoney(val)}</td>
          <td class="p-1.5 text-center"><button type="button" data-crm="${idx}" class="text-rose-500"><i class="fa-solid fa-trash"></i></button></td>
        </tr>`;
      }).join('');
      document.getElementById('cn-tot').textContent = Utils.formatMoney(tot);
      tbody.querySelectorAll('[data-cp]').forEach(el => el.onchange = () => { const p = products.find(x => x.id === el.value); lines[el.dataset.cp] = { productId: p.id, qty: lines[el.dataset.cp].qty, unitPrice: isIn ? (p.cost || 0) : (p.price || 0) }; drawLines(); });
      tbody.querySelectorAll('[data-cq]').forEach(el => el.oninput = () => { lines[el.dataset.cq].qty = Math.max(1, Number(el.value)); drawLines(); });
      tbody.querySelectorAll('[data-cpr]').forEach(el => el.oninput = () => { lines[el.dataset.cpr].unitPrice = Number(el.value); drawLines(); });
      tbody.querySelectorAll('[data-crm]').forEach(el => el.onclick = () => { lines.splice(el.dataset.crm, 1); drawLines(); });
      return tot;
    };
    drawLines();
    document.getElementById('cn-add').onclick = () => { if (products[0]) { lines.push({ productId: products[0].id, qty: 1, unitPrice: isIn ? (products[0].cost || 0) : (products[0].price || 0) }); drawLines(); } };

    document.getElementById('f-con').onsubmit = async (e) => {
      e.preventDefault();
      if (!lines.length) return Utils.toast('Add at least one item', 'error');
      const wh = warehouses.find(w => w.id === document.getElementById('cn-wh').value);
      const party = parties.find(p => p.id === document.getElementById('cn-party').value);
      const date = document.getElementById('cn-date').value;

      if (!isIn) {
        for (const l of lines) {
          const p = products.find(x => x.id === l.productId);
          if (Number(p?.stock?.[wh.id] || 0) < Number(l.qty)) return Utils.toast(`Insufficient stock of ${p?.name} in ${wh.name}`, 'error');
        }
      }

      const consNo = Utils.genDocNo(isIn ? 'CIN' : 'COUT');
      const enriched = lines.map(l => {
        const p = products.find(x => x.id === l.productId);
        return { ...l, name: p?.name || '', cost: p?.cost || 0, soldQty: 0, returnedQty: 0 };
      });
      await syncStock(wh.id, enriched, isIn ? 1 : -1);

      const fifoBreakdown = [];
      for (const l of enriched) {
        if (isIn) await FIFO.addLayer({ productId: l.productId, warehouseId: wh.id, qty: l.qty, unitCost: l.unitPrice, date, refNo: consNo, source: 'CONSIGN_IN' });
        else { const fr = await FIFO.consume({ productId: l.productId, warehouseId: wh.id, qty: l.qty, fallbackCost: l.cost }); fifoBreakdown.push(...fr.breakdown); }
      }

      const totalValue = drawLines();
      await DB.save('consignments', {
        consNo, mode, date, dueDate: document.getElementById('cn-due').value,
        partyId: party?.id || '', partyName: party?.name || '-',
        warehouseId: wh.id, warehouseName: wh.name,
        commissionPct: Number(document.getElementById('cn-comm').value) || 0,
        note: document.getElementById('cn-note').value.trim(),
        items: enriched, totalValue, settledAmount: 0, status: 'Open', settlements: [], fifoBreakdown
      });
      await Audit.log(`CONSIGN_${mode}_CREATED`, 'consignment', `${consNo}: ${party?.name} (${totalValue})`);
      Utils.closeModal(); Utils.toast(`Consignment ${consNo} saved!`); renderConsignmentView(container, mode);
    };
  };

  const drawTable = () => {
    const q = document.getElementById('con-search').value.trim().toLowerCase();
    const filtered = list.filter(c => !q || `${c.consNo} ${c.partyName} ${c.warehouseName}`.toLowerCase().includes(q)).slice().reverse();
    const tbody = document.getElementById('con-tbody');
    tbody.innerHTML = !filtered.length ? `<tr><td colspan="8" class="p-8 text-center text-slate-400">No consignment ${mode} records yet.</td></tr>` :
      filtered.map(c => {
        const totQ = (c.items || []).reduce((a, i) => a + Number(i.qty || 0), 0);
        const soldQ = (c.items || []).reduce((a, i) => a + Number(i.soldQty || 0), 0);
        const retQ = (c.items || []).reduce((a, i) => a + Number(i.returnedQty || 0), 0);
        const remQ = Math.max(0, totQ - soldQ - retQ);
        return `
          <tr class="clickable-row" data-insp-con="${c.id}">
            <td class="p-3 font-mono font-bold">${c.consNo}</td>
            <td class="p-3"><div>${c.date}</div><div class="text-[10px] text-slate-400">Due: ${c.dueDate || '-'}</div></td>
            <td class="p-3 font-semibold">${c.partyName}</td>
            <td class="p-3">${c.warehouseName}</td>
            <td class="p-3"><span class="text-emerald-700 font-bold">${soldQ}</span> / <span class="text-slate-500">${retQ}</span> / <span class="text-amber-700 font-bold">${remQ} rem</span></td>
            <td class="p-3 text-right" data-sort="${c.totalValue}"><div class="font-bold text-emerald-700">${Utils.formatMoney(c.settledAmount || 0)}</div><div class="text-[10px] text-slate-400">of ${Utils.formatMoney(c.totalValue)}</div></td>
            <td class="p-3"><span class="badge ${c.status === 'Closed' ? 'bg-emerald-100 text-emerald-700' : c.status === 'Partial' ? 'bg-amber-100 text-amber-700' : 'bg-blue-100 text-blue-700'}">${c.status}</span></td>
            <td class="p-3 text-right whitespace-nowrap space-x-1">
              ${remQ > 0 ? `<button data-stl-con="${c.id}" class="px-2 py-1 bg-emerald-600 text-white rounded text-[11px]">Settle</button>` : ''}
              <button data-pr-con="${c.id}" class="btn-secondary text-[11px] py-1 px-2"><i class="fa-solid fa-print"></i></button>
              ${canMod() ? `<button data-dl-con="${c.id}" class="text-rose-600 px-1">Delete</button>` : ''}
            </td>
          </tr>`;
      }).join('');

    tbody.querySelectorAll('[data-insp-con]').forEach(tr => tr.onclick = (e) => { if (!e.target.closest('button')) openInspector(list.find(x => x.id === tr.dataset.inspCon)); });
    tbody.querySelectorAll('[data-stl-con]').forEach(b => b.onclick = () => openSettleOrReturnModal(list.find(x => x.id === b.dataset.stlCon), 'SETTLE'));
    tbody.querySelectorAll('[data-pr-con]').forEach(b => b.onclick = () => printConsignment(list.find(x => x.id === b.dataset.prCon), settings));
    tbody.querySelectorAll('[data-dl-con]').forEach(b => b.onclick = async () => {
      const c = list.find(x => x.id === b.dataset.dlCon);
      if (!c || !confirm(`Delete Consignment ${c.consNo} and reverse remaining stock?`)) return;
      const remItems = (c.items || []).map(i => ({ productId: i.productId, qty: Math.max(0, Number(i.qty) - Number(i.returnedQty || 0)) })).filter(x => x.qty > 0);
      await syncStock(c.warehouseId, remItems, isIn ? -1 : 1);
      if (isIn) await FIFO.removeByRef(c.consNo);
      else await FIFO.reverseConsumption(c.fifoBreakdown || []);
      await DB.remove('consignments', c.id);
      renderConsignmentView(container, mode);
    });
  };

  document.getElementById('con-search').oninput = drawTable;
  document.getElementById('btn-new-con').onclick = openConModal;
  document.getElementById('btn-exp-con').onclick = () => ExcelTool.exportJSON(list, `Consignment_${mode}_${Utils.today()}.xlsx`, `Consignment_${mode}`);
  document.getElementById('inp-imp-con').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) {
      const p = products.find(x => x.sku === r.SKU || x.name === r.ProductName);
      const w = warehouses.find(x => x.name === r.Warehouse || x.code === r.Warehouse) || warehouses[0];
      const qty = Number(r.Qty) || 0, price = Number(r.UnitPrice) || (isIn ? p?.cost : p?.price) || 0;
      if (p && w && qty > 0) {
        const consNo = Utils.genDocNo(isIn ? 'CIN' : 'COUT');
        await syncStock(w.id, [{ productId: p.id, qty }], isIn ? 1 : -1);
        await DB.save('consignments', { consNo, mode, date: r.Date || Utils.today(), dueDate: Utils.addDays(Utils.today(), 30), partyName: r.Party || 'Partner', warehouseId: w.id, warehouseName: w.name, commissionPct: Number(r.CommissionPct) || 0, items: [{ productId: p.id, name: p.name, qty, unitPrice: price, soldQty: 0, returnedQty: 0 }], totalValue: qty * price, settledAmount: 0, status: 'Open', settlements: [] });
      }
    }
    renderConsignmentView(container, mode);
  });
  drawTable();
}

function printConsignment(c, settings) {
  if (!c) return;
  Utils.printDocument({
    title: c.mode === 'IN' ? 'CONSIGNMENT IN NOTE (VENDOR)' : 'CONSIGNMENT OUT NOTE (DEALER)',
    docNo: c.consNo, date: c.date, dueDate: c.dueDate, statusBadge: (c.status || 'OPEN').toUpperCase(),
    partyTitle: c.mode === 'IN' ? 'Consignor (Vendor)' : 'Consignee (Dealer)', partyName: c.partyName,
    partyMeta: `Warehouse: ${c.warehouseName} | Commission: ${c.commissionPct || 0}%${c.note ? '<br/>' + Utils.nl2br(c.note) : ''}`,
    bodyHTML: `<table><thead><tr><th>Item</th><th style="text-align:right;">Consigned</th><th style="text-align:right;">Sold</th><th style="text-align:right;">Returned</th><th style="text-align:right;">Remaining</th><th style="text-align:right;">Rate</th></tr></thead>
      <tbody>${(c.items || []).map(i => `<tr><td><strong>${i.name}</strong></td><td style="text-align:right;">${i.qty}</td><td style="text-align:right;">${i.soldQty || 0}</td><td style="text-align:right;">${i.returnedQty || 0}</td><td style="text-align:right;font-weight:700;">${Math.max(0, i.qty - (i.soldQty || 0) - (i.returnedQty || 0))}</td><td style="text-align:right;">${Utils.formatMoney(i.unitPrice)}</td></tr>`).join('')}</tbody></table>`,
    totalsHTML: `<div>Total Consigned Value: <strong>${Utils.formatMoney(c.totalValue)}</strong></div><div style="font-size:14px;font-weight:800;color:#047857;">Settled To Date: ${Utils.formatMoney(c.settledAmount || 0)}</div>`,
    settings, forceA4: true
  });
}