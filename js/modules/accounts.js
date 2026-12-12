import { DB } from '../core/db.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { Audit } from '../core/audit.js';

const canMod = () => window.ERP?.canEditDelete ? window.ERP.canEditDelete() : true;

/* =========================================================
   1. A/R, A/P & CASHBOOK LEDGER
   ========================================================= */
export async function renderAccounts(container) {
  const [sales, purchases, payments, payMethods, settingsList] = await Promise.all([
    DB.getAll('sales'), DB.getAll('purchases'), DB.getAll('payments'), DB.getAll('paymentMethods'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const receivables = sales.filter(s => Number(s.dueAmount || 0) > 0);
  const payables = purchases.filter(p => Number(p.dueAmount || 0) > 0);

  const totalAR = receivables.reduce((s, x) => s + Number(x.dueAmount || 0), 0);
  const totalAP = payables.reduce((s, x) => s + Number(x.dueAmount || 0), 0);
  const totalIn = payments.filter(p => p.direction === 'IN').reduce((s, p) => s + Number(p.amount || 0), 0);
  const totalOut = payments.filter(p => p.direction === 'OUT').reduce((s, p) => s + Number(p.amount || 0), 0);

  container.innerHTML = `
    <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 mb-4">
      <div class="kpi-card"><p class="text-xs text-slate-500">Customer Receivables (A/R)</p><p class="text-xl font-bold text-amber-600">${Utils.formatMoney(totalAR)}</p><p class="text-[11px] text-slate-400">${receivables.length} open invoices</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Supplier Payables (A/P)</p><p class="text-xl font-bold text-rose-600">${Utils.formatMoney(totalAP)}</p><p class="text-[11px] text-slate-400">${payables.length} open POs</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Total Cash In</p><p class="text-xl font-bold text-emerald-600">${Utils.formatMoney(totalIn)}</p></div>
      <div class="kpi-card"><p class="text-xs text-slate-500">Net Cashflow</p><p class="text-xl font-bold ${(totalIn - totalOut) >= 0 ? 'text-blue-600' : 'text-rose-600'}">${Utils.formatMoney(totalIn - totalOut)}</p></div>
    </div>

    <div class="grid grid-cols-1 lg:grid-cols-2 gap-4 mb-5">
      <div class="card p-4">
        <h3 class="font-bold text-sm mb-3">Pending Customer Receivables (A/R)</h3>
        ${!receivables.length ? `<p class="text-xs text-slate-400">No unpaid customer invoices.</p>` : `
          <div class="divide-y text-xs max-h-60 overflow-y-auto">
            ${receivables.map(s => `
              <div class="py-2 flex justify-between items-center gap-2">
                <div><strong class="font-mono">${s.invoiceNo}</strong> • ${s.customerName}<div class="text-slate-400">Due: ${s.dueDate || s.date} | Total: ${Utils.formatMoney(s.grandTotal)}</div></div>
                <div class="text-right"><div class="font-bold text-amber-600">${Utils.formatMoney(s.dueAmount)}</div><button data-rec="${s.id}" class="px-2 py-0.5 bg-emerald-600 text-white rounded text-[11px] mt-1">Collect</button></div>
              </div>`).join('')}
          </div>`}
      </div>
      <div class="card p-4">
        <h3 class="font-bold text-sm mb-3">Pending Supplier Payables (A/P)</h3>
        ${!payables.length ? `<p class="text-xs text-slate-400">No unpaid supplier bills.</p>` : `
          <div class="divide-y text-xs max-h-60 overflow-y-auto">
            ${payables.map(p => `
              <div class="py-2 flex justify-between items-center gap-2">
                <div><strong class="font-mono">${p.poNo}</strong> • ${p.supplierName}<div class="text-slate-400">Due: ${p.dueDate || p.date} | Total: ${Utils.formatMoney(p.total)}</div></div>
                <div class="text-right"><div class="font-bold text-rose-600">${Utils.formatMoney(p.dueAmount)}</div><button data-pay="${p.id}" class="px-2 py-0.5 bg-blue-600 text-white rounded text-[11px] mt-1">Pay Bill</button></div>
              </div>`).join('')}
          </div>`}
      </div>
    </div>

    <div class="card p-4">
      <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
        <h3 class="font-bold text-sm">Cashbook &amp; Payment Ledger</h3>
        <div class="flex flex-wrap gap-2">
          <select id="cb-dir-flt" class="input-field w-28 text-xs"><option value="">All Flow</option><option value="IN">IN</option><option value="OUT">OUT</option></select>
          <input id="cb-q" class="input-field w-44 text-xs" placeholder="Search Ref, Party..." />
          <button id="btn-add-pay" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Manual Entry</button>
          <button id="btn-exp-pay" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
          <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import<input type="file" id="inp-imp-pay" accept=".xlsx,.csv" class="hidden"></label>
        </div>
      </div>
      <div class="overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-2.5">Date</th><th class="p-2.5">Ref No</th><th class="p-2.5">Party / Description</th><th class="p-2.5">Flow</th><th class="p-2.5">Method</th><th class="p-2.5 text-right">Amount</th><th class="p-2.5 text-right">Actions</th></tr>
          </thead>
          <tbody id="cb-tbody" class="divide-y"></tbody>
        </table>
      </div>
    </div>
  `;

  const openSettle = (dir, docItem) => {
    const isSale = dir === 'IN';
    const refNo = isSale ? docItem.invoiceNo : docItem.poNo;
    const party = isSale ? docItem.customerName : docItem.supplierName;
    Utils.openModal(`${isSale ? 'Collect A/R Payment' : 'Pay A/P Bill'}: ${refNo}`, `
      <form id="f-settle" class="space-y-3">
        <div class="p-3 bg-slate-50 rounded-xl border text-xs"><strong>${party}</strong> • Remaining Due: <strong class="text-rose-600">${Utils.formatMoney(docItem.dueAmount)}</strong></div>
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Amount</label><input id="st-amt" type="number" min="1" max="${docItem.dueAmount}" value="${docItem.dueAmount}" class="input-field" required></div>
          <div><label class="text-xs font-semibold">Payment Method</label><select id="st-m" class="input-field">${payMethods.filter(m => m.active !== false && m.type !== 'Credit').map(m => `<option>${m.name}</option>`).join('')}</select></div>
        </div>
        <div><label class="text-xs font-semibold">Payment Remarks (Paragraph)</label><textarea id="st-note" rows="2" class="input-field"></textarea></div>
        <button type="submit" class="btn-primary w-full justify-center">Confirm Settlement</button>
      </form>`, 'md');
    document.getElementById('f-settle').onsubmit = async (e) => {
      e.preventDefault();
      const amt = Number(document.getElementById('st-amt').value);
      const method = document.getElementById('st-m').value;
      docItem.paidAmount = Number(docItem.paidAmount || 0) + amt;
      docItem.dueAmount = Math.max(0, Number(docItem.dueAmount || 0) - amt);
      docItem.paymentStatus = docItem.dueAmount === 0 ? 'Paid' : 'Partial';
      await DB.save(isSale ? 'sales' : 'purchases', docItem);
      await DB.save('payments', { date: Utils.today(), refNo, partyName: party, direction: dir, method, amount: amt, note: document.getElementById('st-note').value.trim() });
      await Audit.log(isSale ? 'AR_COLLECTED' : 'AP_PAID', 'accounts', `${refNo}: ${amt} (${method})`);
      Utils.closeModal(); Utils.toast('Payment settled!'); renderAccounts(container);
    };
  };

  const openPayEntryModal = (existing = null) => {
    const p = existing || { date: Utils.today(), refNo: Utils.genDocNo('PAY'), partyName: '', direction: 'IN', method: payMethods[0]?.name || 'Cash', amount: 0, note: '' };
    Utils.openModal(existing ? 'Edit Payment Record' : 'Manual Cashbook Entry', `
      <form id="f-py" class="space-y-3">
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Date</label><input id="py-d" type="date" class="input-field" value="${p.date}" required></div>
          <div><label class="text-xs font-semibold">Ref No</label><input id="py-r" class="input-field" value="${p.refNo}" required></div>
        </div>
        <div><label class="text-xs font-semibold">Party / Description *</label><input id="py-p" class="input-field" value="${p.partyName}" required></div>
        <div class="grid grid-cols-3 gap-2">
          <div><label class="text-xs font-semibold">Direction</label><select id="py-dir" class="input-field"><option value="IN" ${p.direction === 'IN' ? 'selected' : ''}>IN (Receipt)</option><option value="OUT" ${p.direction === 'OUT' ? 'selected' : ''}>OUT (Payment)</option></select></div>
          <div><label class="text-xs font-semibold">Method</label><select id="py-m" class="input-field">${payMethods.map(m => `<option ${m.name === p.method ? 'selected' : ''}>${m.name}</option>`).join('')}</select></div>
          <div><label class="text-xs font-semibold">Amount</label><input id="py-a" type="number" min="1" class="input-field" value="${p.amount}" required></div>
        </div>
        <div><label class="text-xs font-semibold">Remarks (Paragraph)</label><textarea id="py-n" rows="2" class="input-field">${p.note || ''}</textarea></div>
        <button type="submit" class="btn-primary w-full justify-center">Save Entry</button>
      </form>`, 'md');
    document.getElementById('f-py').onsubmit = async (e) => {
      e.preventDefault();
      await DB.save('payments', { ...p, date: document.getElementById('py-d').value, refNo: document.getElementById('py-r').value.trim(), partyName: document.getElementById('py-p').value.trim(), direction: document.getElementById('py-dir').value, method: document.getElementById('py-m').value, amount: Number(document.getElementById('py-a').value), note: document.getElementById('py-n').value.trim() });
      Utils.closeModal(); renderAccounts(container);
    };
  };

  const drawCB = () => {
    const dir = document.getElementById('cb-dir-flt').value;
    const q = document.getElementById('cb-q').value.trim().toLowerCase();
    const list = payments.filter(p => (!dir || p.direction === dir) && (!q || `${p.refNo} ${p.partyName} ${p.method}`.toLowerCase().includes(q))).slice().reverse();
    const tbody = document.getElementById('cb-tbody');
    tbody.innerHTML = !list.length ? `<tr><td colspan="7" class="p-6 text-center text-slate-400">No cashbook entries.</td></tr>` :
      list.map(p => `
        <tr class="clickable-row" data-insp-py="${p.id}">
          <td class="p-2.5">${p.date}</td>
          <td class="p-2.5 font-mono font-bold">${p.refNo}</td>
          <td class="p-2.5 font-medium">${p.partyName}</td>
          <td class="p-2.5"><span class="badge ${p.direction === 'IN' ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-100 text-rose-700'}">${p.direction}</span></td>
          <td class="p-2.5">${p.method}</td>
          <td class="p-2.5 text-right font-bold ${p.direction === 'IN' ? 'text-emerald-600' : 'text-rose-600'}" data-sort="${p.amount}">${p.direction === 'IN' ? '+' : '-'}${Utils.formatMoney(p.amount)}</td>
          <td class="p-2.5 text-right whitespace-nowrap space-x-1">
            <button data-pr-py="${p.id}" class="btn-secondary text-[11px] py-0.5 px-1.5"><i class="fa-solid fa-print"></i></button>
            ${canMod() ? `<button data-ed-py="${p.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-py="${p.id}" class="text-rose-600 px-1">Delete</button>` : ''}
          </td>
        </tr>`).join('');

    tbody.querySelectorAll('[data-pr-py]').forEach(b => b.onclick = () => {
      const p = payments.find(x => x.id === b.dataset.prPy);
      Utils.printDocument({
        title: p.direction === 'IN' ? 'OFFICIAL RECEIPT VOUCHER' : 'PAYMENT VOUCHER', docNo: p.refNo, date: p.date, statusBadge: p.direction,
        partyTitle: p.direction === 'IN' ? 'Received From' : 'Paid To', partyName: p.partyName, partyMeta: `Payment Method: ${p.method}${p.note ? '<br/>' + Utils.nl2br(p.note) : ''}`,
        bodyHTML: `<table><thead><tr><th>Reference</th><th>Description</th><th>Method</th><th style="text-align:right;">Amount</th></tr></thead><tbody><tr><td>${p.refNo}</td><td>${p.partyName}</td><td>${p.method}</td><td style="text-align:right;font-weight:800;">${Utils.formatMoney(p.amount)}</td></tr></tbody></table>`,
        totalsHTML: `<div style="font-size:15px;font-weight:800;">AMOUNT: ${Utils.formatMoney(p.amount)}</div>`, settings, forceA4: true
      });
    });
    tbody.querySelectorAll('[data-ed-py]').forEach(b => b.onclick = () => openPayEntryModal(payments.find(x => x.id === b.dataset.edPy)));
    tbody.querySelectorAll('[data-dl-py]').forEach(b => b.onclick = async () => { if (confirm('Delete this cashbook entry?')) { await DB.remove('payments', b.dataset.dlPy); renderAccounts(container); } });
  };

  document.getElementById('cb-dir-flt').onchange = drawCB;
  document.getElementById('cb-q').oninput = drawCB;
  container.querySelectorAll('[data-rec]').forEach(b => b.onclick = () => openSettle('IN', sales.find(x => x.id === b.dataset.rec)));
  container.querySelectorAll('[data-pay]').forEach(b => b.onclick = () => openSettle('OUT', purchases.find(x => x.id === b.dataset.pay)));
  document.getElementById('btn-add-pay').onclick = () => openPayEntryModal();
  document.getElementById('btn-exp-pay').onclick = () => ExcelTool.exportJSON(payments, `Cashbook_Payments_${Utils.today()}.xlsx`, 'Payments');
  document.getElementById('inp-imp-pay').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) if (r.Amount) await DB.save('payments', { date: r.Date || Utils.today(), refNo: r.RefNo || Utils.genDocNo('PAY'), partyName: r.Party || 'Import', direction: r.Direction === 'OUT' ? 'OUT' : 'IN', method: r.Method || 'Cash', amount: Number(r.Amount), note: r.Note || '' });
    renderAccounts(container);
  });
  drawCB();
}

/* =========================================================
   2. OPERATING EXPENSES (DYNAMIC EXPENSE CATEGORIES #19)
   ========================================================= */
export async function renderExpenses(container) {
  const [expenses, expCats, payMethods, settingsList] = await Promise.all([
    DB.getAll('expenses'), DB.getAll('expenseCategories'), DB.getAll('paymentMethods'), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const catNames = expCats.length ? expCats.map(c => c.name) : ['Rent & Warehouse', 'Salaries & Wages', 'Utilities', 'Other'];
  const totalExp = expenses.reduce((s, e) => s + Number(e.amount || 0), 0);

  container.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-4">
      <div class="flex flex-wrap gap-2">
        <button id="btn-add-exp" class="btn-primary"><i class="fa-solid fa-plus"></i> Record Expense</button>
        <button id="btn-exp-ex" class="btn-secondary"><i class="fa-solid fa-file-excel text-emerald-600"></i> ${i18n.t('export_excel')}</button>
        <label class="btn-secondary cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> ${i18n.t('import_excel')}<input type="file" id="inp-imp-ex" accept=".xlsx,.csv" class="hidden"></label>
      </div>
      <div class="flex gap-2 items-center">
        <select id="ex-cat-flt" class="input-field w-44 text-xs"><option value="">All Categories</option>${catNames.map(c => `<option>${c}</option>`).join('')}</select>
        <span class="font-bold text-sm text-rose-600 whitespace-nowrap">Total: ${Utils.formatMoney(totalExp)}</span>
      </div>
    </div>

    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600">
          <tr><th class="p-3">Ref / Date</th><th class="p-3">Category</th><th class="p-3">Description / Remarks</th><th class="p-3">Method</th><th class="p-3 text-right">Amount</th><th class="p-3 text-right">Actions</th></tr>
        </thead>
        <tbody id="ex-tbody" class="divide-y"></tbody>
      </table>
    </div>
  `;

  const openExpModal = (existing = null) => {
    const ex = existing || { date: Utils.today(), category: catNames[0] || 'Other', description: '', method: payMethods[0]?.name || 'Cash', amount: 0 };
    Utils.openModal(existing ? `Edit Expense: ${ex.refNo}` : 'Record Operating Expense', `
      <form id="f-ex" class="space-y-3">
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Date</label><input id="ex-d" type="date" class="input-field" value="${ex.date}" required></div>
          <div><label class="text-xs font-semibold">Expense Category (From Settings)</label><select id="ex-c" class="input-field">${catNames.map(c => `<option ${c === ex.category ? 'selected' : ''}>${c}</option>`).join('')}</select></div>
        </div>
        <div><label class="text-xs font-semibold">Description / Payee Remarks (Paragraph) *</label><textarea id="ex-ds" rows="3" class="input-field" required>${ex.description}</textarea></div>
        <div class="grid grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Amount (Base)</label><input id="ex-a" type="number" min="1" class="input-field" value="${ex.amount}" required></div>
          <div><label class="text-xs font-semibold">Payment Method</label><select id="ex-m" class="input-field">${payMethods.filter(m => m.type !== 'Credit').map(m => `<option ${m.name === ex.method ? 'selected' : ''}>${m.name}</option>`).join('')}</select></div>
        </div>
        <button type="submit" class="btn-primary w-full justify-center">Save Expense</button>
      </form>`, 'md');
    document.getElementById('f-ex').onsubmit = async (e) => {
      e.preventDefault();
      const refNo = existing?.refNo || Utils.genDocNo('EXP');
      const data = { ...(existing || {}), refNo, date: document.getElementById('ex-d').value, category: document.getElementById('ex-c').value, description: document.getElementById('ex-ds').value.trim(), method: document.getElementById('ex-m').value, amount: Number(document.getElementById('ex-a').value) };
      await DB.save('expenses', data);
      const pays = await DB.getAll('payments');
      for (const py of pays.filter(x => x.refNo === refNo)) await DB.remove('payments', py.id);
      await DB.save('payments', { date: data.date, refNo, partyName: `${data.category}: ${data.description.slice(0, 60)}`, direction: 'OUT', method: data.method, amount: data.amount });
      await Audit.log(existing ? 'EXPENSE_EDITED' : 'EXPENSE_RECORDED', 'accounts', `${refNo}: ${data.amount}`);
      Utils.closeModal(); renderExpenses(container);
    };
  };

  const drawEx = () => {
    const cf = document.getElementById('ex-cat-flt').value;
    const list = expenses.filter(e => !cf || e.category === cf).slice().reverse();
    const tbody = document.getElementById('ex-tbody');
    tbody.innerHTML = !list.length ? `<tr><td colspan="6" class="p-8 text-center text-slate-400">No expenses recorded.</td></tr>` :
      list.map(e => `
        <tr class="hover:bg-slate-50">
          <td class="p-3"><div class="font-mono font-bold">${e.refNo || '-'}</div><div class="text-slate-400">${e.date}</div></td>
          <td class="p-3"><span class="badge bg-slate-100 text-slate-700">${e.category}</span></td>
          <td class="p-3 font-medium max-w-[260px]">${Utils.nl2br(e.description)}</td>
          <td class="p-3">${e.method}</td>
          <td class="p-3 text-right font-bold text-rose-600" data-sort="${e.amount}">${Utils.formatMoney(e.amount)}</td>
          <td class="p-3 text-right whitespace-nowrap space-x-1">
            <button data-pr-ex="${e.id}" class="btn-secondary text-[11px] py-0.5 px-1.5"><i class="fa-solid fa-print"></i></button>
            ${canMod() ? `<button data-ed-ex="${e.id}" class="text-blue-600 font-semibold px-1">Edit</button><button data-dl-ex="${e.id}" class="text-rose-600 px-1">Delete</button>` : ''}
          </td>
        </tr>`).join('');
    tbody.querySelectorAll('[data-pr-ex]').forEach(b => b.onclick = () => {
      const e = expenses.find(x => x.id === b.dataset.prEx);
      Utils.printDocument({
        title: 'EXPENSE VOUCHER', docNo: e.refNo || e.id, date: e.date, statusBadge: e.category.toUpperCase(),
        partyTitle: 'Expense Category', partyName: e.category, partyMeta: `Payment Method: ${e.method}`,
        bodyHTML: `<table><thead><tr><th>Date</th><th>Description</th><th style="text-align:right;">Amount</th></tr></thead><tbody><tr><td>${e.date}</td><td>${Utils.nl2br(e.description)}</td><td style="text-align:right;font-weight:800;">${Utils.formatMoney(e.amount)}</td></tr></tbody></table>`,
        totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL EXPENSE: ${Utils.formatMoney(e.amount)}</div>`, settings, forceA4: true
      });
    });
    tbody.querySelectorAll('[data-ed-ex]').forEach(b => b.onclick = () => openExpModal(expenses.find(x => x.id === b.dataset.edEx)));
    tbody.querySelectorAll('[data-dl-ex]').forEach(b => b.onclick = async () => {
      const ex = expenses.find(x => x.id === b.dataset.dlEx);
      if (!ex || !confirm(`Delete expense ${ex.refNo}?`)) return;
      const pays = await DB.getAll('payments');
      for (const py of pays.filter(x => x.refNo === ex.refNo)) await DB.remove('payments', py.id);
      await DB.remove('expenses', ex.id); renderExpenses(container);
    });
  };

  document.getElementById('ex-cat-flt').onchange = drawEx;
  document.getElementById('btn-add-exp').onclick = () => openExpModal();
  document.getElementById('btn-exp-ex').onclick = () => ExcelTool.exportJSON(expenses, `Operating_Expenses_${Utils.today()}.xlsx`, 'Expenses');
  document.getElementById('inp-imp-ex').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) if (r.Amount) {
      const refNo = Utils.genDocNo('EXP');
      const d = { refNo, date: r.Date || Utils.today(), category: r.Category || catNames[0] || 'Other', description: r.Description || 'Imported Expense', method: r.Method || 'Cash', amount: Number(r.Amount) };
      await DB.save('expenses', d);
      await DB.save('payments', { date: d.date, refNo, partyName: `${d.category}: ${d.description}`, direction: 'OUT', method: d.method, amount: d.amount });
    }
    renderExpenses(container);
  });
  drawEx();
}