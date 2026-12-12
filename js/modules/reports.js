import { DB } from '../core/db.js';
import { FIFO } from '../core/fifo.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';

const canCost = () => window.ERP?.canViewCost ? window.ERP.canViewCost() : false;
const canPnL = () => window.ERP?.canViewPnL ? window.ERP.canViewPnL() : false;
const canMargin = () => window.ERP?.canViewMargin ? window.ERP.canViewMargin() : false;

let biCharts = {};
function destroyCharts() {
  Object.values(biCharts).forEach(ch => { try { ch?.destroy(); } catch (_) {} });
  biCharts = {};
}

function getFiscalRange(fyStartYear, quarter) {
  const y = Number(fyStartYear);
  const ranges = {
    ALL: [`${y}-04-01`, `${y + 1}-03-31`],
    Q1: [`${y}-04-01`, `${y}-06-30`],
    Q2: [`${y}-07-01`, `${y}-09-30`],
    Q3: [`${y}-10-01`, `${y}-12-31`],
    Q4: [`${y + 1}-01-01`, `${y + 1}-03-31`]
  };
  return ranges[quarter] || ranges.ALL;
}

/* =========================================================
   1. INTERACTIVE BI DASHBOARD (CLICK-TO-CROSS-FILTER #1, #10)
   ========================================================= */
export async function renderDashboard(container) {
  destroyCharts();
  const [sales, purchases, products, warehouses, categories, employees, deliveries, expenses, returns, consignments] = await Promise.all([
    DB.getAll('sales'), DB.getAll('purchases'), DB.getAll('products'), DB.getAll('warehouses'),
    DB.getAll('productCategories'), DB.getAll('employees'), DB.getAll('deliveries'),
    DB.getAll('expenses'), DB.getAll('returns'), DB.getAll('consignments')
  ]);

  const l1Cats = categories.filter(c => c.level === 1);
  const now = new Date();
  const defaultFY = now.getMonth() >= 3 ? now.getFullYear() : now.getFullYear() - 1;

  // Cross-Filter State (Updated by Dropdowns OR Clicking Charts/KPIs/Lists!)
  const biState = {
    period: 'ALL', start: `${now.getFullYear()}-01-01`, end: Utils.today(),
    warehouseId: '', catL1: '', employeeId: '', paymentMethod: '',
    month: '', payStatus: '', productId: '', customerId: ''
  };

  container.innerHTML = `
    <!-- BI Multi-Filter Bar -->
    <div class="card p-3.5 mb-3 space-y-2.5">
      <div class="flex flex-wrap gap-2 items-end justify-between">
        <div class="flex flex-wrap gap-2 items-end">
          <div><label class="text-[10px] font-bold uppercase text-slate-400 block">Period</label>
            <select id="bi-per" class="input-field text-xs w-36">
              <option value="ALL">All Time</option>
              <option value="30">Last 30 Days</option>
              <option value="90">Last 90 Days</option>
              <option value="FY_${defaultFY}">FY ${defaultFY}-${defaultFY + 1}</option>
              <option value="CUSTOM">Custom Range</option>
            </select>
          </div>
          <div id="bi-cust-dates" class="hidden flex gap-1.5">
            <div><label class="text-[10px] font-bold uppercase text-slate-400 block">Start</label><input id="bi-st" type="date" class="input-field text-xs w-32" value="${biState.start}"></div>
            <div><label class="text-[10px] font-bold uppercase text-slate-400 block">End</label><input id="bi-en" type="date" class="input-field text-xs w-32" value="${biState.end}"></div>
          </div>
          <div><label class="text-[10px] font-bold uppercase text-slate-400 block">Location</label>
            <select id="bi-wh" class="input-field text-xs w-36"><option value="">All Locations</option>${warehouses.map(w => `<option value="${w.id}">${w.name}</option>`).join('')}</select>
          </div>
          <div><label class="text-[10px] font-bold uppercase text-slate-400 block">Category (L1)</label>
            <select id="bi-cat" class="input-field text-xs w-36"><option value="">All Categories</option>${l1Cats.map(c => `<option value="${c.id}">${c.name}</option>`).join('')}</select>
          </div>
          <div><label class="text-[10px] font-bold uppercase text-slate-400 block">Staff</label>
            <select id="bi-emp" class="input-field text-xs w-32"><option value="">All Staff</option>${employees.map(e => `<option value="${e.id}">${e.name}</option>`).join('')}</select>
          </div>
        </div>
        <div class="flex gap-1.5">
          <button id="bi-reset" class="btn-secondary text-xs py-1.5"><i class="fa-solid fa-rotate-left"></i> Reset Filters</button>
          <button onclick="window.ERP.navigate('sales')" class="btn-primary text-xs py-1.5"><i class="fa-solid fa-plus"></i> New SO</button>
        </div>
      </div>

      <!-- Active Cross-Filter Chips (Click any chart/card/item to drill down) -->
      <div id="bi-chips" class="flex flex-wrap gap-1.5 items-center text-[11px]"></div>
    </div>

    <!-- Interactive Clickable KPI Cards -->
    <div id="bi-kpis" class="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-2.5 mb-4"></div>

    <!-- Interactive Charts Grid (All Click-to-Filter) -->
    <div class="grid grid-cols-1 lg:grid-cols-3 gap-4 mb-4">
      <div class="card p-4 lg:col-span-2">
        <div class="flex justify-between items-center mb-2">
          <h3 class="font-bold text-sm">Revenue &amp; Profit Trend <span class="text-[11px] font-normal text-slate-400">(Click bar to filter month)</span></h3>
          <span class="badge bg-blue-50 text-blue-700">${Utils.activeCurrency.code}</span>
        </div>
        <div class="h-60"><canvas id="bi-ch-trend"></canvas></div>
      </div>
      <div class="card p-4">
        <h3 class="font-bold text-sm mb-2">Payment Methods <span class="text-[11px] font-normal text-slate-400">(Click slice)</span></h3>
        <div class="h-60"><canvas id="bi-ch-pay"></canvas></div>
      </div>
    </div>

    <div class="grid grid-cols-1 lg:grid-cols-2 gap-4 mb-4">
      <div class="card p-4">
        <h3 class="font-bold text-sm mb-2">Sales by Category <span class="text-[11px] font-normal text-slate-400">(Click bar to drill down)</span></h3>
        <div class="h-52"><canvas id="bi-ch-cat"></canvas></div>
      </div>
      <div class="card p-4">
        <h3 class="font-bold text-sm mb-2">Sales by Location / Warehouse <span class="text-[11px] font-normal text-slate-400">(Click bar)</span></h3>
        <div class="h-52"><canvas id="bi-ch-wh"></canvas></div>
      </div>
    </div>

    <!-- Interactive Drill-Down Lists (Click Product or Customer to Cross-Filter!) -->
    <div class="grid grid-cols-1 lg:grid-cols-3 gap-4">
      <div class="card p-4">
        <h3 class="font-bold text-sm mb-2.5">Top Products <span class="text-[10px] font-normal text-slate-400">(Click to filter)</span></h3>
        <div id="bi-top-prod" class="space-y-1.5 text-xs max-h-60 overflow-y-auto"></div>
      </div>
      <div class="card p-4">
        <h3 class="font-bold text-sm mb-2.5">Top Customers <span class="text-[10px] font-normal text-slate-400">(Click to filter)</span></h3>
        <div id="bi-top-cust" class="space-y-1.5 text-xs max-h-60 overflow-y-auto"></div>
      </div>
      <div class="card p-4">
        <h3 class="font-bold text-sm mb-2.5">Filtered Live Orders (<span id="bi-ord-cnt">0</span>)</h3>
        <div id="bi-live-ord" class="space-y-1.5 text-xs max-h-60 overflow-y-auto"></div>
      </div>
    </div>
  `;

  const prodMap = new Map(products.map(p => [p.id, p]));
  const catMap = new Map(categories.map(c => [c.id, c]));

  const toggleCross = (key, val) => {
    biState[key] = biState[key] === val ? '' : val;
    renderBI();
  };

  const renderBI = () => {
    // Determine Date Bounds
    let start = '', end = '';
    if (biState.period === '30' || biState.period === '90') {
      start = Utils.addDays(Utils.today(), -Number(biState.period));
      end = Utils.today();
    } else if (biState.period.startsWith('FY_')) {
      [start, end] = getFiscalRange(biState.period.slice(3), 'ALL');
    } else if (biState.period === 'CUSTOM') {
      start = biState.start; end = biState.end;
    }

    // Apply All Active BI Filters + Cross-Filters
    const fSales = sales.filter(s => {
      if (start && (s.date < start || s.date > end)) return false;
      if (biState.month && !(s.date || '').startsWith(biState.month)) return false;
      if (biState.warehouseId && s.warehouseId !== biState.warehouseId && !(s.items || []).some(i => i.warehouseId === biState.warehouseId)) return false;
      if (biState.employeeId && s.employeeId !== biState.employeeId) return false;
      if (biState.paymentMethod && s.paymentMethod !== biState.paymentMethod) return false;
      if (biState.payStatus === 'DUE' && Number(s.dueAmount || 0) <= 0) return false;
      if (biState.payStatus === 'PAID' && Number(s.dueAmount || 0) > 0) return false;
      if (biState.customerId && s.customerId !== biState.customerId) return false;
      if (biState.productId && !(s.items || []).some(i => i.productId === biState.productId)) return false;
      if (biState.catL1 && !(s.items || []).some(i => prodMap.get(i.productId)?.catL1 === biState.catL1)) return false;
      return true;
    });

    const fExp = expenses.filter(e => (!start || (e.date >= start && e.date <= end)) && (!biState.month || (e.date || '').startsWith(biState.month)));
    const fRet = returns.filter(r => r.type === 'SALE_RETURN' && (!start || (r.date >= start && r.date <= end)) && (!biState.month || (r.date || '').startsWith(biState.month)));

    // Render Active Filter Chips
    const chips = [];
    if (biState.month) chips.push({ k: 'month', lbl: `Month: ${biState.month}` });
    if (biState.paymentMethod) chips.push({ k: 'paymentMethod', lbl: `Payment: ${biState.paymentMethod}` });
    if (biState.payStatus) chips.push({ k: 'payStatus', lbl: `Status: ${biState.payStatus}` });
    if (biState.productId) chips.push({ k: 'productId', lbl: `Product: ${prodMap.get(biState.productId)?.name || biState.productId}` });
    if (biState.customerId) chips.push({ k: 'customerId', lbl: `Customer Selected` });
    if (biState.catL1) chips.push({ k: 'catL1', lbl: `Category: ${catMap.get(biState.catL1)?.name || ''}` });
    if (biState.warehouseId) chips.push({ k: 'warehouseId', lbl: `Location: ${warehouses.find(w => w.id === biState.warehouseId)?.name || ''}` });

    document.getElementById('bi-chips').innerHTML = chips.length
      ? `<span class="text-slate-400 font-semibold">Active Cross-Filters:</span>` + chips.map(c => `<button data-rm-chip="${c.k}" class="badge bg-blue-600 text-white hover:bg-blue-700 gap-1">${c.lbl} <i class="fa-solid fa-xmark"></i></button>`).join('')
      : `<span class="text-slate-400"><i class="fa-solid fa-wand-magic-sparkles text-blue-500 mr-1"></i>Tip: Click any KPI card, chart bar/slice, or top product/customer below to cross-filter instantly.</span>`;
    document.querySelectorAll('[data-rm-chip]').forEach(b => b.onclick = () => {
      biState[b.dataset.rmChip] = '';
      if (b.dataset.rmChip === 'warehouseId') document.getElementById('bi-wh').value = '';
      if (b.dataset.rmChip === 'catL1') document.getElementById('bi-cat').value = '';
      renderBI();
    });

    // Compute Metrics
    const grossRev = fSales.reduce((a, s) => a + Number(s.grandTotal || 0), 0);
    const retVal = fRet.reduce((a, r) => a + Number(r.totalAmount || 0), 0);
    const netRev = grossRev - retVal;
    const fifoCogs = fSales.reduce((a, s) => a + Number(s.fifoCogs ?? (s.items || []).reduce((x, i) => x + (Number(i.cost || 0) * Number(i.qty || 0)), 0)), 0);
    const gp = netRev - fifoCogs;
    const opExp = fExp.reduce((a, e) => a + Number(e.amount || 0), 0);
    const netProfit = gp - opExp;
    const arDue = fSales.reduce((a, s) => a + Number(s.dueAmount || 0), 0);
    const openDels = deliveries.filter(d => d.status !== 'Delivered' && d.status !== 'Failed').length;
    const lowStockCnt = products.filter(p => warehouses.reduce((a, w) => a + Number(p.stock?.[w.id] || 0), 0) <= Number(p.minStock || 5)).length;
    const openCons = consignments.filter(c => c.status !== 'Closed').length;

    // Interactive KPI Cards (Protected by Cost/P&L/Margin Rights!)
    document.getElementById('bi-kpis').innerHTML = `
      <div id="kpi-paid" class="kpi-card interactive ${biState.payStatus === 'PAID' ? 'active-filter' : ''}">
        <p class="text-[11px] text-slate-500 font-semibold">Net Revenue</p>
        <p class="text-lg font-extrabold text-blue-600 mt-0.5">${Utils.formatMoney(netRev)}</p>
        <p class="text-[10px] text-slate-400">${fSales.length} orders • Click Paid</p>
      </div>
      ${canPnL() ? `
        <div class="kpi-card">
          <p class="text-[11px] text-slate-500 font-semibold">FIFO Net Profit</p>
          <p class="text-lg font-extrabold ${netProfit >= 0 ? 'text-emerald-600' : 'text-rose-600'} mt-0.5">${Utils.formatMoney(netProfit)}</p>
          <p class="text-[10px] text-slate-400">GP: ${Utils.formatMoney(gp)}</p>
        </div>` : `
        <div class="kpi-card">
          <p class="text-[11px] text-slate-500 font-semibold">Avg Order Value</p>
          <p class="text-lg font-extrabold text-emerald-600 mt-0.5">${Utils.formatMoney(fSales.length ? netRev / fSales.length : 0)}</p>
          <p class="text-[10px] text-slate-400">Per Invoice</p>
        </div>`}
      <div id="kpi-due" class="kpi-card interactive ${biState.payStatus === 'DUE' ? 'active-filter' : ''}">
        <p class="text-[11px] text-slate-500 font-semibold">A/R Balance Due</p>
        <p class="text-lg font-extrabold text-amber-600 mt-0.5">${Utils.formatMoney(arDue)}</p>
        <p class="text-[10px] text-slate-400">Click to filter Due</p>
      </div>
      <div onclick="window.ERP.navigate('deliveries')" class="kpi-card interactive">
        <p class="text-[11px] text-slate-500 font-semibold">Active Deliveries</p>
        <p class="text-lg font-extrabold text-indigo-600 mt-0.5">${openDels}</p>
        <p class="text-[10px] text-slate-400">In pipeline →</p>
      </div>
      <div onclick="window.ERP.navigate('inventory')" class="kpi-card interactive">
        <p class="text-[11px] text-slate-500 font-semibold">Low Stock SKUs</p>
        <p class="text-lg font-extrabold text-rose-600 mt-0.5">${lowStockCnt}</p>
        <p class="text-[10px] text-slate-400">Needs restock →</p>
      </div>
      <div onclick="window.ERP.navigate('consignment_out')" class="kpi-card interactive">
        <p class="text-[11px] text-slate-500 font-semibold">Open Consignments</p>
        <p class="text-lg font-extrabold text-purple-600 mt-0.5">${openCons}</p>
        <p class="text-[10px] text-slate-400">Active batches →</p>
      </div>
    `;
    document.getElementById('kpi-paid').onclick = () => toggleCross('payStatus', 'PAID');
    document.getElementById('kpi-due').onclick = () => toggleCross('payStatus', 'DUE');

    // Interactive Charts (Chart.js with onClick cross-filtering!)
    if (window.Chart) {
      const rate = Number(Utils.activeCurrency.rate) || 1;
      destroyCharts();

      // 1. Trend Chart (Click Bar -> Filter Month)
      const mMap = {};
      fSales.forEach(s => {
        const m = (s.date || '').slice(0, 7) || 'N/A';
        mMap[m] = mMap[m] || { rev: 0, gp: 0 };
        const c = Number(s.fifoCogs ?? (s.items || []).reduce((x, i) => x + (Number(i.cost || 0) * Number(i.qty || 0)), 0));
        mMap[m].rev += Number(s.grandTotal || 0);
        mMap[m].gp += (Number(s.grandTotal || 0) - c);
      });
      const mLabels = Object.keys(mMap).sort();
      const trendDatasets = [{ label: 'Revenue', data: mLabels.map(l => +(mMap[l].rev / rate).toFixed(2)), backgroundColor: '#2563eb', borderRadius: 5 }];
      if (canMargin()) trendDatasets.push({ label: 'Gross Profit', data: mLabels.map(l => +(mMap[l].gp / rate).toFixed(2)), backgroundColor: '#10b981', borderRadius: 5 });

      biCharts.trend = new Chart(document.getElementById('bi-ch-trend'), {
        type: 'bar',
        data: { labels: mLabels.length ? mLabels : ['No Data'], datasets: trendDatasets },
        options: {
          responsive: true, maintainAspectRatio: false,
          onClick: (_, els) => { if (els.length && mLabels[els[0].index]) toggleCross('month', mLabels[els[0].index]); }
        }
      });

      // 2. Payment Method Doughnut (Click Slice -> Filter Payment Method)
      const pMap = {};
      fSales.forEach(s => { const k = s.paymentMethod || 'Other'; pMap[k] = (pMap[k] || 0) + Number(s.grandTotal || 0); });
      const pLabels = Object.keys(pMap);
      biCharts.pay = new Chart(document.getElementById('bi-ch-pay'), {
        type: 'doughnut',
        data: {
          labels: pLabels.length ? pLabels : ['No Data'],
          datasets: [{ data: pLabels.length ? pLabels.map(l => +(pMap[l] / rate).toFixed(2)) : [1], backgroundColor: ['#2563eb', '#10b981', '#f59e0b', '#8b5cf6', '#ef4444'] }]
        },
        options: {
          responsive: true, maintainAspectRatio: false,
          onClick: (_, els) => { if (els.length && pLabels[els[0].index]) toggleCross('paymentMethod', pLabels[els[0].index]); }
        }
      });

      // 3. Category Sales Bar (Click Bar -> Filter Layer 1 Category)
      const cMap = {};
      fSales.forEach(s => (s.items || []).forEach(i => {
        const cid = prodMap.get(i.productId)?.catL1 || 'other';
        cMap[cid] = (cMap[cid] || 0) + Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
      }));
      const cKeys = Object.keys(cMap);
      biCharts.cat = new Chart(document.getElementById('bi-ch-cat'), {
        type: 'bar',
        data: {
          labels: cKeys.length ? cKeys.map(k => catMap.get(k)?.name || 'General') : ['No Data'],
          datasets: [{ label: 'Sales', data: cKeys.length ? cKeys.map(k => +(cMap[k] / rate).toFixed(2)) : [0], backgroundColor: '#6366f1', borderRadius: 5 }]
        },
        options: {
          indexAxis: 'y', responsive: true, maintainAspectRatio: false,
          onClick: (_, els) => {
            if (els.length && cKeys[els[0].index] && cKeys[els[0].index] !== 'other') {
              const target = biState.catL1 === cKeys[els[0].index] ? '' : cKeys[els[0].index];
              biState.catL1 = target;
              document.getElementById('bi-cat').value = target;
              renderBI();
            }
          }
        }
      });

      // 4. Warehouse Sales Bar (Click Bar -> Filter Warehouse)
      const wMap = {};
      warehouses.forEach(w => { wMap[w.id] = 0; });
      fSales.forEach(s => (s.items || []).forEach(i => {
        const wid = i.warehouseId || s.warehouseId;
        if (wid) wMap[wid] = (wMap[wid] || 0) + Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
      }));
      const wKeys = Object.keys(wMap);
      biCharts.wh = new Chart(document.getElementById('bi-ch-wh'), {
        type: 'bar',
        data: {
          labels: wKeys.map(k => warehouses.find(w => w.id === k)?.name || k),
          datasets: [{ label: 'Location Sales', data: wKeys.map(k => +(wMap[k] / rate).toFixed(2)), backgroundColor: '#0ea5e9', borderRadius: 5 }]
        },
        options: {
          responsive: true, maintainAspectRatio: false,
          onClick: (_, els) => {
            if (els.length && wKeys[els[0].index]) {
              const target = biState.warehouseId === wKeys[els[0].index] ? '' : wKeys[els[0].index];
              biState.warehouseId = target;
              document.getElementById('bi-wh').value = target;
              renderBI();
            }
          }
        }
      });
    }

    // Drill-Down Lists (Clickable!)
    const prodAgg = {}, custAgg = {};
    fSales.forEach(s => {
      const ck = s.customerId || s.customerName;
      custAgg[ck] = custAgg[ck] || { id: s.customerId, name: s.customerName, rev: 0, cnt: 0 };
      custAgg[ck].rev += Number(s.grandTotal || 0); custAgg[ck].cnt++;
      (s.items || []).forEach(i => {
        prodAgg[i.productId] = prodAgg[i.productId] || { id: i.productId, name: i.name, qty: 0, rev: 0 };
        prodAgg[i.productId].qty += Number(i.qty || 0);
        prodAgg[i.productId].rev += Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
      });
    });

    const topProds = Object.values(prodAgg).sort((a, b) => b.rev - a.rev).slice(0, 8);
    document.getElementById('bi-top-prod').innerHTML = !topProds.length ? `<p class="text-slate-400">No data.</p>` :
      topProds.map(p => `<div data-bi-p="${p.id}" class="p-2 rounded-lg flex justify-between cursor-pointer ${biState.productId === p.id ? 'bg-blue-600 text-white' : 'bg-slate-50 hover:bg-blue-50'}"><span class="font-semibold truncate pr-2">${p.name} (${p.qty})</span><span class="font-bold whitespace-nowrap">${Utils.formatMoney(p.rev)}</span></div>`).join('');
    document.querySelectorAll('[data-bi-p]').forEach(el => el.onclick = () => toggleCross('productId', el.dataset.biP));

    const topCusts = Object.values(custAgg).sort((a, b) => b.rev - a.rev).slice(0, 8);
    document.getElementById('bi-top-cust').innerHTML = !topCusts.length ? `<p class="text-slate-400">No data.</p>` :
      topCusts.map(c => `<div data-bi-c="${c.id}" class="p-2 rounded-lg flex justify-between cursor-pointer ${biState.customerId === c.id ? 'bg-blue-600 text-white' : 'bg-slate-50 hover:bg-blue-50'}"><span class="font-semibold truncate pr-2">${c.name} (${c.cnt})</span><span class="font-bold whitespace-nowrap">${Utils.formatMoney(c.rev)}</span></div>`).join('');
    document.querySelectorAll('[data-bi-c]').forEach(el => el.onclick = () => toggleCross('customerId', el.dataset.biC));

    document.getElementById('bi-ord-cnt').textContent = fSales.length;
    document.getElementById('bi-live-ord').innerHTML = !fSales.length ? `<p class="text-slate-400">No matching orders.</p>` :
      fSales.slice(-10).reverse().map(s => `<div onclick="window.ERP.navigate('sales')" class="p-2 bg-slate-50 hover:bg-blue-50 rounded-lg flex justify-between cursor-pointer"><div><strong class="font-mono">${s.invoiceNo}</strong> • ${s.customerName}<div class="text-[10px] text-slate-400">${s.date} • ${s.paymentMethod}</div></div><div class="text-right"><div class="font-bold text-blue-600">${Utils.formatMoney(s.grandTotal)}</div><span class="badge ${s.dueAmount > 0 ? 'bg-amber-100 text-amber-700' : 'bg-emerald-100 text-emerald-700'}">${s.paymentStatus}</span></div></div>`).join('');
  };

  // Wire Top Controls
  document.getElementById('bi-per').onchange = (e) => {
    biState.period = e.target.value;
    document.getElementById('bi-cust-dates').classList.toggle('hidden', biState.period !== 'CUSTOM');
    renderBI();
  };
  document.getElementById('bi-st').onchange = (e) => { biState.start = e.target.value; renderBI(); };
  document.getElementById('bi-en').onchange = (e) => { biState.end = e.target.value; renderBI(); };
  document.getElementById('bi-wh').onchange = (e) => { biState.warehouseId = e.target.value; renderBI(); };
  document.getElementById('bi-cat').onchange = (e) => { biState.catL1 = e.target.value; renderBI(); };
  document.getElementById('bi-emp').onchange = (e) => { biState.employeeId = e.target.value; renderBI(); };
  document.getElementById('bi-reset').onclick = () => {
    Object.assign(biState, { period: 'ALL', warehouseId: '', catL1: '', employeeId: '', paymentMethod: '', month: '', payStatus: '', productId: '', customerId: '' });
    ['bi-wh', 'bi-cat', 'bi-emp'].forEach(id => document.getElementById(id).value = '');
    document.getElementById('bi-per').value = 'ALL';
    document.getElementById('bi-cust-dates').classList.add('hidden');
    renderBI();
  };

  renderBI();
}

/* =========================================================
   2. ENTERPRISE REPORT CENTER (17 REPORTS — LIVE + EXCEL + PRINT/PDF)
   ========================================================= */
export async function renderReports(container) {
  const [sales, purchases, products, warehouses, categories, employees, returns, expenses, deliveries, payments, consignments, productions, fifoVal, settingsList] = await Promise.all([
    DB.getAll('sales'), DB.getAll('purchases'), DB.getAll('products'), DB.getAll('warehouses'),
    DB.getAll('productCategories'), DB.getAll('employees'), DB.getAll('returns'), DB.getAll('expenses'),
    DB.getAll('deliveries'), DB.getAll('payments'), DB.getAll('consignments'), DB.getAll('productions'),
    FIFO.getValuationReport(), DB.getAll('settings')
  ]);
  const settings = settingsList[0] || {};
  const now = new Date();
  const defaultFY = now.getMonth() >= 3 ? now.getFullYear() : now.getFullYear() - 1;
  const defaultStart = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-01`;

  const REPORT_CATALOG = [
    ...(canPnL() ? [{ id: 'PNL', grp: 'Financial', name: '1. Profit & Loss Statement (FIFO COGS)' }] : []),
    { id: 'SALES_REG', grp: 'Sales', name: '2. Detailed Sales Register & Tax Summary' },
    { id: 'SALES_CUST', grp: 'Sales', name: '3. Sales by Customer & Lifetime Value' },
    { id: 'SALES_PROD', grp: 'Sales', name: '4. Sales by Product (Qty, Rev' + (canMargin() ? ', FIFO GP/GM)' : ')') },
    { id: 'SALES_CAT', grp: 'Sales', name: '5. Sales by 3-Layer Category' },
    { id: 'DISCOUNTS', grp: 'Sales', name: '6. Line, Voucher & Promo Discounts Report' },
    { id: 'PUR_REG', grp: 'Purchasing', name: '7. Purchase Orders & Supplier Spend' },
    { id: 'PUR_SUP', grp: 'Purchasing', name: '8. Purchases Grouped by Supplier' },
    { id: 'FIFO_VAL', grp: 'Inventory', name: '9. Full FIFO Inventory Valuation' },
    { id: 'FIFO_BATCH', grp: 'Inventory', name: '10. Active FIFO Cost Batches / Layers' },
    { id: 'LOW_STOCK', grp: 'Inventory', name: '11. Multi-Warehouse Stock & Reorder Alerts' },
    { id: 'AR_AGING', grp: 'Accounts', name: '12. Accounts Receivable (A/R) Aging' },
    { id: 'AP_AGING', grp: 'Accounts', name: '13. Accounts Payable (A/P) Aging' },
    { id: 'CASHFLOW', grp: 'Accounts', name: '14. Cashbook & Cashflow by Method' },
    { id: 'EXP_CAT', grp: 'Accounts', name: '15. Operating Expenses by Category' },
    { id: 'COMMISSION', grp: 'Operations', name: '16. Employee Sales & Commission Payable' },
    { id: 'DELIVERY', grp: 'Operations', name: '17. Delivery, Waybill & POD Performance' },
    { id: 'RETURNS', grp: 'Operations', name: '18. Sales & Purchase Returns (CN / DN)' },
    { id: 'CONSIGN', grp: 'Operations', name: '19. Consignment In/Out & Settlements' },
    { id: 'BOM_PROD', grp: 'Operations', name: '20. BOM Work Orders & Production Log' }
  ];

  container.innerHTML = `
    <!-- Filter Controls -->
    <div class="card p-4 mb-4 space-y-3">
      <div class="flex flex-wrap gap-2.5 items-end justify-between">
        <div class="flex flex-wrap gap-2.5 items-end">
          <div><label class="text-[11px] font-semibold block mb-1">Report Type (20 Reports)</label>
            <select id="rc-type" class="input-field text-xs w-72 font-semibold text-blue-800">
              ${REPORT_CATALOG.map(r => `<option value="${r.id}">[${r.grp}] ${r.name}</option>`).join('')}
            </select>
          </div>
          <div><label class="text-[11px] font-semibold block mb-1">Period / Fiscal Year</label>
            <select id="rc-fy" class="input-field text-xs w-40">
              <option value="ALL_TIME">All Time</option>
              <option value="${defaultFY}" selected>FY ${defaultFY}-${defaultFY + 1}</option>
              <option value="${defaultFY - 1}">FY ${defaultFY - 1}-${defaultFY}</option>
              <option value="CUSTOM">Custom Date Range</option>
            </select>
          </div>
          <div id="rc-q-wrap"><label class="text-[11px] font-semibold block mb-1">Quarter</label>
            <select id="rc-q" class="input-field text-xs w-28">
              <option value="ALL">Full Year</option><option value="Q1">Q1</option><option value="Q2">Q2</option><option value="Q3">Q3</option><option value="Q4">Q4</option>
            </select>
          </div>
          <div id="rc-cust-wrap" class="hidden flex gap-2">
            <div><label class="text-[11px] font-semibold block mb-1">Start</label><input id="rc-st" type="date" class="input-field text-xs w-32" value="${defaultStart}"></div>
            <div><label class="text-[11px] font-semibold block mb-1">End</label><input id="rc-en" type="date" class="input-field text-xs w-32" value="${Utils.today()}"></div>
          </div>
          <div><label class="text-[11px] font-semibold block mb-1">Warehouse</label>
            <select id="rc-wh" class="input-field text-xs w-36"><option value="">All Locations</option>${warehouses.map(w => `<option value="${w.id}">${w.name}</option>`).join('')}</select>
          </div>
        </div>

        <!-- Print/PDF + Excel + Full Pack Buttons -->
        <div class="flex flex-wrap gap-1.5">
          <button id="rc-print" class="btn-primary text-xs bg-slate-800 hover:bg-slate-900"><i class="fa-solid fa-print"></i> Print / Save PDF (A4)</button>
          <button id="rc-excel" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export Excel</button>
          <button id="rc-pack" class="btn-secondary text-xs"><i class="fa-solid fa-layer-group text-purple-600"></i> All-in-One Pack</button>
        </div>
      </div>
    </div>

    <!-- Live Interactive Report Preview Card -->
    <div class="card p-4">
      <div class="flex flex-wrap justify-between items-center gap-2 mb-3 pb-2 border-b">
        <div>
          <h3 id="rc-title" class="font-extrabold text-base text-slate-800">Report Preview</h3>
          <p id="rc-sub" class="text-xs text-slate-500"></p>
        </div>
        <div id="rc-summary-badge" class="text-sm font-extrabold text-blue-700"></div>
      </div>
      <div id="rc-table-wrap" class="overflow-x-auto"></div>
    </div>
  `;

  const prodMap = new Map(products.map(p => [p.id, p]));
  const daysOverdue = (dueStr) => Math.max(0, Math.floor((new Date(Utils.today()) - new Date(dueStr || Utils.today())) / 86400000));
  const agingBucket = (d) => d === 0 ? 'Current' : d <= 30 ? '1-30 Days' : d <= 60 ? '31-60 Days' : '60+ Days';

  let currentReport = { title: '', sub: '', cols: [], rows: [], rawExcel: [], totalsHTML: '' };

  const buildReportData = (typeId, start, end, whId) => {
    const inR = (d) => !start || (d >= start && d <= end);
    const fSales = sales.filter(s => inR(s.date) && (!whId || s.warehouseId === whId || (s.items || []).some(i => i.warehouseId === whId)));
    const fPur = purchases.filter(p => inR(p.date) && (!whId || p.warehouseId === whId));
    const fRetSale = returns.filter(r => r.type === 'SALE_RETURN' && inR(r.date));
    const fRetAll = returns.filter(r => inR(r.date));
    const fExp = expenses.filter(e => inR(e.date));
    const fDel = deliveries.filter(d => inR(d.date));
    const fPay = payments.filter(p => inR(p.date));
    const fCon = consignments.filter(c => inR(c.date));
    const fProd = productions.filter(p => inR(p.date));

    const fmt = (n) => Utils.formatMoney(n);
    const info = REPORT_CATALOG.find(r => r.id === typeId) || { name: typeId };

    if (typeId === 'PNL') {
      const gross = fSales.reduce((a, s) => a + Number(s.grandTotal || 0), 0);
      const ret = fRetSale.reduce((a, r) => a + Number(r.totalAmount || 0), 0);
      const netRev = gross - ret;
      const gCogs = fSales.reduce((a, s) => a + Number(s.fifoCogs ?? (s.items || []).reduce((x, i) => x + (Number(i.cost || 0) * Number(i.qty || 0)), 0)), 0);
      const rCogs = fRetSale.reduce((a, r) => a + (r.items || []).reduce((x, i) => x + (Number(i.cost || 0) * Number(i.qty || 0)), 0), 0);
      const netCogs = Math.max(0, gCogs - rCogs);
      const gp = netRev - netCogs;
      const opExp = fExp.reduce((a, e) => a + Number(e.amount || 0), 0);
      const np = gp - opExp;
      const expCatMap = {};
      fExp.forEach(e => { expCatMap[e.category || 'Other'] = (expCatMap[e.category || 'Other'] || 0) + Number(e.amount || 0); });
      const rows = [
        ['1. Gross Sales Revenue', fmt(gross)],
        ['Less: Sales Returns', `-${fmt(ret)}`],
        ['NET SALES REVENUE', fmt(netRev)],
        ['Less: FIFO Cost of Goods Sold (COGS)', `-${fmt(netCogs)}`],
        [`GROSS PROFIT (GM: ${netRev > 0 ? ((gp / netRev) * 100).toFixed(1) : '0.0'}%)`, fmt(gp)],
        ...Object.entries(expCatMap).map(([c, a]) => [`  Expense — ${c}`, `-${fmt(a)}`]),
        ['Total Operating Expenses', `-${fmt(opExp)}`],
        [`NET PROFIT / (LOSS) (Margin: ${netRev > 0 ? ((np / netRev) * 100).toFixed(1) : '0.0'}%)`, fmt(np)]
      ];
      return {
        title: info.name, cols: ['Account / Line Item', `Amount (${Utils.activeCurrency.code})`], rows,
        rawExcel: rows.map(([Account, Amount]) => ({ Account, Amount })),
        summaryText: `Net Profit: ${fmt(np)}`,
        totalsHTML: `<div>Net Revenue: ${fmt(netRev)}</div><div>Gross Profit: ${fmt(gp)}</div><div style="font-size:15px;font-weight:800;margin-top:4px;">NET PROFIT: ${fmt(np)}</div>`
      };
    }

    if (typeId === 'SALES_REG') {
      const tot = fSales.reduce((a, s) => a + Number(s.grandTotal || 0), 0);
      const rows = fSales.map(s => [s.invoiceNo, s.date, s.customerName, s.paymentMethod, s.paymentStatus || 'Paid', fmt(s.tax || 0), fmt(s.grandTotal)]);
      return {
        title: info.name, cols: ['Invoice', 'Date', 'Customer', 'Method', 'Status', 'Tax', 'Grand Total'], rows,
        rawExcel: fSales.map(s => ({ Invoice: s.invoiceNo, Date: s.date, Customer: s.customerName, Method: s.paymentMethod, Status: s.paymentStatus, Tax: s.tax, Paid: s.paidAmount, Due: s.dueAmount, Total: s.grandTotal })),
        summaryText: `Total: ${fmt(tot)} (${fSales.length} orders)`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL SALES: ${fmt(tot)}</div>`
      };
    }

    if (typeId === 'SALES_CUST') {
      const map = {};
      fSales.forEach(s => { const k = s.customerName || 'Walk-in'; map[k] = map[k] || { name: k, orders: 0, rev: 0, due: 0 }; map[k].orders++; map[k].rev += Number(s.grandTotal || 0); map[k].due += Number(s.dueAmount || 0); });
      const arr = Object.values(map).sort((a, b) => b.rev - a.rev);
      return {
        title: info.name, cols: ['Customer', 'Orders', 'Total Sales', 'Balance Due (A/R)'],
        rows: arr.map(c => [c.name, c.orders, fmt(c.rev), fmt(c.due)]),
        rawExcel: arr, summaryText: `${arr.length} Customers`
      };
    }

    if (typeId === 'SALES_PROD') {
      const map = {};
      fSales.forEach(s => (s.items || []).forEach(i => {
        const k = i.productId || i.name;
        map[k] = map[k] || { sku: prodMap.get(i.productId)?.sku || '-', name: i.name, qty: 0, rev: 0, cogs: 0 };
        map[k].qty += Number(i.qty || 0);
        map[k].rev += Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
        map[k].cogs += Number(i.fifoLineCost ?? (Number(i.cost || 0) * Number(i.qty || 0)));
      }));
      const arr = Object.values(map).sort((a, b) => b.rev - a.rev);
      const cols = canMargin() ? ['SKU', 'Product', 'Qty Sold', 'Net Revenue', 'FIFO COGS', 'Gross Profit', 'GM %'] : ['SKU', 'Product', 'Qty Sold', 'Net Revenue'];
      const rows = arr.map(p => {
        const gp = p.rev - p.cogs;
        const gm = p.rev > 0 ? ((gp / p.rev) * 100).toFixed(1) + '%' : '0%';
        return canMargin() ? [p.sku, p.name, p.qty, fmt(p.rev), fmt(p.cogs), fmt(gp), gm] : [p.sku, p.name, p.qty, fmt(p.rev)];
      });
      return { title: info.name, cols, rows, rawExcel: arr.map(p => canMargin() ? { ...p, GP: p.rev - p.cogs } : { SKU: p.sku, Name: p.name, Qty: p.qty, Revenue: p.rev }), summaryText: `${arr.length} Products` };
    }

    if (typeId === 'SALES_CAT') {
      const map = {};
      fSales.forEach(s => (s.items || []).forEach(i => {
        const cat = prodMap.get(i.productId)?.category || 'General';
        map[cat] = map[cat] || { Category: cat, Qty: 0, Revenue: 0 };
        map[cat].Qty += Number(i.qty || 0);
        map[cat].Revenue += Math.max(0, (Number(i.qty) * Number(i.price)) - Number(i.discAmt || 0));
      }));
      const arr = Object.values(map).sort((a, b) => b.Revenue - a.Revenue);
      return { title: info.name, cols: ['3-Layer Category Path', 'Units Sold', 'Net Sales'], rows: arr.map(c => [c.Category, c.Qty, fmt(c.Revenue)]), rawExcel: arr, summaryText: `${arr.length} Categories` };
    }

    if (typeId === 'DISCOUNTS') {
      const rows = fSales.filter(s => (s.totalLineDisc || 0) + (s.tierDisc || 0) + (s.voucherDiscAmt || 0) + (s.promoDisc || 0) > 0)
        .map(s => [s.invoiceNo, s.date, s.customerName, fmt(s.totalLineDisc || 0), fmt(s.tierDisc || 0), fmt(s.voucherDiscAmt || 0), fmt(s.promoDisc || 0)]);
      return { title: info.name, cols: ['Invoice', 'Date', 'Customer', 'Line Disc', 'Tier % Disc', 'Voucher Disc', 'Promo Disc'], rows, rawExcel: fSales.map(s => ({ Invoice: s.invoiceNo, LineDisc: s.totalLineDisc || 0, TierDisc: s.tierDisc || 0, VoucherDisc: s.voucherDiscAmt || 0, PromoDisc: s.promoDisc || 0 })), summaryText: `${rows.length} Discounted Orders` };
    }

    if (typeId === 'PUR_REG') {
      const tot = fPur.reduce((a, p) => a + Number(p.total || 0), 0);
      return {
        title: info.name, cols: ['PO No', 'Date', 'Supplier', 'Warehouse', 'Status', 'Total', 'Due (A/P)'],
        rows: fPur.map(p => [p.poNo, p.date, p.supplierName, p.warehouseName, p.paymentStatus, fmt(p.total), fmt(p.dueAmount || 0)]),
        rawExcel: fPur, summaryText: `Total Spend: ${fmt(tot)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL PURCHASES: ${fmt(tot)}</div>`
      };
    }

    if (typeId === 'PUR_SUP') {
      const map = {};
      fPur.forEach(p => { map[p.supplierName] = map[p.supplierName] || { Supplier: p.supplierName, Orders: 0, Total: 0, Due: 0 }; map[p.supplierName].Orders++; map[p.supplierName].Total += Number(p.total || 0); map[p.supplierName].Due += Number(p.dueAmount || 0); });
      const arr = Object.values(map).sort((a, b) => b.Total - a.Total);
      return { title: info.name, cols: ['Supplier', 'PO Count', 'Total Purchased', 'Payable Due'], rows: arr.map(s => [s.Supplier, s.Orders, fmt(s.Total), fmt(s.Due)]), rawExcel: arr, summaryText: `${arr.length} Suppliers` };
    }

    if (typeId === 'FIFO_VAL') {
      const cols = canCost() ? ['SKU', 'Product', 'Qty', 'FIFO Avg Cost', 'FIFO Value', 'Retail Value'] : ['SKU', 'Product', 'Qty', 'Retail Value'];
      const rows = fifoVal.byProduct.map(p => canCost() ? [p.sku, p.name, p.qty, fmt(p.fifoAvgCost), fmt(p.fifoValue), fmt(p.retailValue)] : [p.sku, p.name, p.qty, fmt(p.retailValue)]);
      return {
        title: info.name, cols, rows,
        rawExcel: fifoVal.byProduct.map(p => canCost() ? { SKU: p.sku, Name: p.name, Qty: p.qty, FIFO_AvgCost: Math.round(p.fifoAvgCost), FIFO_Value: Math.round(p.fifoValue), RetailValue: p.retailValue } : { SKU: p.sku, Name: p.name, Qty: p.qty, RetailValue: p.retailValue }),
        summaryText: canCost() ? `FIFO Value: ${fmt(fifoVal.grandFifoValue)}` : `${products.length} SKUs`,
        totalsHTML: canCost() ? `<div style="font-size:15px;font-weight:800;">TOTAL FIFO VALUE: ${fmt(fifoVal.grandFifoValue)}</div>` : ''
      };
    }

    if (typeId === 'FIFO_BATCH') {
      const layers = fifoVal.activeLayers.filter(l => !whId || l.warehouseId === whId);
      const cols = canCost() ? ['Date', 'Ref / Source', 'Product', 'Warehouse', 'Rem / Orig Qty', 'Unit Cost', 'Batch Value'] : ['Date', 'Ref / Source', 'Product', 'Warehouse', 'Rem / Orig Qty'];
      const rows = layers.map(l => {
        const p = prodMap.get(l.productId), w = warehouses.find(x => x.id === l.warehouseId);
        return canCost() ? [l.date, `${l.refNo} (${l.source})`, p?.name || l.productId, w?.name || l.warehouseId, `${l.remQty} / ${l.origQty}`, fmt(l.unitCost), fmt(l.remQty * l.unitCost)] : [l.date, `${l.refNo} (${l.source})`, p?.name || l.productId, w?.name || l.warehouseId, `${l.remQty} / ${l.origQty}`];
      });
      return { title: info.name, cols, rows, rawExcel: layers, summaryText: `${layers.length} Active Batches` };
    }

    if (typeId === 'LOW_STOCK') {
      const lows = products.map(p => {
        const q = whId ? Number(p.stock?.[whId] || 0) : warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
        return { SKU: p.sku, Name: p.name, Category: p.category || '', Stock: q, MinStock: Number(p.minStock || 5), Status: q <= Number(p.minStock || 5) ? 'REORDER' : 'OK' };
      }).sort((a, b) => (a.Stock - a.MinStock) - (b.Stock - b.MinStock));
      return { title: info.name, cols: ['SKU', 'Product', 'Category', 'Current Stock', 'Min Alert', 'Status'], rows: lows.map(x => [x.SKU, x.Name, x.Category, x.Stock, x.MinStock, x.Status]), rawExcel: lows, summaryText: `${lows.filter(x => x.Status === 'REORDER').length} Low Stock Alerts` };
    }

    if (typeId === 'AR_AGING') {
      const open = sales.filter(s => Number(s.dueAmount || 0) > 0);
      const rows = open.map(s => { const ov = daysOverdue(s.dueDate || s.date); return [s.invoiceNo, s.date, s.dueDate || s.date, s.customerName, `${ov} days`, agingBucket(ov), fmt(s.dueAmount)]; });
      const tot = open.reduce((a, s) => a + Number(s.dueAmount || 0), 0);
      return { title: info.name, cols: ['Invoice', 'Date', 'Due Date', 'Customer', 'Overdue', 'Aging Bucket', 'Balance Due'], rows, rawExcel: open, summaryText: `Total A/R: ${fmt(tot)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL A/R DUE: ${fmt(tot)}</div>` };
    }

    if (typeId === 'AP_AGING') {
      const open = purchases.filter(p => Number(p.dueAmount || 0) > 0);
      const rows = open.map(p => { const ov = daysOverdue(p.dueDate || p.date); return [p.poNo, p.date, p.dueDate || p.date, p.supplierName, `${ov} days`, agingBucket(ov), fmt(p.dueAmount)]; });
      const tot = open.reduce((a, p) => a + Number(p.dueAmount || 0), 0);
      return { title: info.name, cols: ['PO No', 'Date', 'Due Date', 'Supplier', 'Overdue', 'Aging Bucket', 'Payable Due'], rows, rawExcel: open, summaryText: `Total A/P: ${fmt(tot)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL A/P DUE: ${fmt(tot)}</div>` };
    }

    if (typeId === 'CASHFLOW') {
      const map = {};
      fPay.forEach(p => { const m = p.method || 'Cash'; map[m] = map[m] || { Method: m, CashIn: 0, CashOut: 0 }; if (p.direction === 'IN') map[m].CashIn += Number(p.amount || 0); else map[m].CashOut += Number(p.amount || 0); });
      const arr = Object.values(map).map(x => ({ ...x, Net: x.CashIn - x.CashOut }));
      const net = arr.reduce((a, x) => a + x.Net, 0);
      return { title: info.name, cols: ['Payment Method', 'Total Cash In', 'Total Cash Out', 'Net Cashflow'], rows: arr.map(x => [x.Method, fmt(x.CashIn), fmt(x.CashOut), fmt(x.Net)]), rawExcel: arr, summaryText: `Net Cashflow: ${fmt(net)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">NET CASHFLOW: ${fmt(net)}</div>` };
    }

    if (typeId === 'EXP_CAT') {
      const map = {};
      fExp.forEach(e => { const c = e.category || 'Other'; map[c] = map[c] || { Category: c, Entries: 0, Amount: 0 }; map[c].Entries++; map[c].Amount += Number(e.amount || 0); });
      const arr = Object.values(map).sort((a, b) => b.Amount - a.Amount);
      const tot = arr.reduce((a, x) => a + x.Amount, 0);
      return { title: info.name, cols: ['Expense Category', 'Entries', 'Share %', 'Total Amount'], rows: arr.map(x => [x.Category, x.Entries, tot > 0 ? ((x.Amount / tot) * 100).toFixed(1) + '%' : '0%', fmt(x.Amount)]), rawExcel: arr, summaryText: `Total Expenses: ${fmt(tot)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL EXPENSES: ${fmt(tot)}</div>` };
    }

    if (typeId === 'COMMISSION') {
      const arr = employees.map(e => {
        const es = fSales.filter(s => s.employeeId === e.id);
        return { Staff: e.name, Tier: e.tier, RatePct: e.commissionPct || 0, Orders: es.length, Sales: es.reduce((a, b) => a + Number(b.grandTotal || 0), 0), Commission: es.reduce((a, b) => a + Number(b.commissionAmount || 0), 0) };
      });
      const totC = arr.reduce((a, x) => a + x.Commission, 0);
      return { title: info.name, cols: ['Staff', 'Tier', 'Rate %', 'Orders', 'Sales Value', 'Commission Payable'], rows: arr.map(x => [x.Staff, x.Tier, x.RatePct + '%', x.Orders, fmt(x.Sales), fmt(x.Commission)]), rawExcel: arr, summaryText: `Total Comm: ${fmt(totC)}`, totalsHTML: `<div style="font-size:15px;font-weight:800;">TOTAL COMMISSION: ${fmt(totC)}</div>` };
    }

    if (typeId === 'DELIVERY') {
      const rows = fDel.map(d => [d.deliveryNo, d.trackingNo || '-', d.date, d.customerName, d.method, d.driverName || '-', d.status, d.signatureData ? 'Signed ✓' : 'No', fmt(d.deliveryFee || 0)]);
      return { title: info.name, cols: ['DO No', 'AWB', 'Date', 'Customer', 'Method', 'Driver', 'Status', 'E-Sign', 'Fee'], rows, rawExcel: fDel, summaryText: `${fDel.length} Deliveries (${fDel.filter(d => d.status === 'Delivered').length} Completed)` };
    }

    if (typeId === 'RETURNS') {
      const rows = fRetAll.map(r => [r.returnNo, r.date, r.type, r.refDocNo, r.partyName, r.refundMethod, fmt(r.totalAmount)]);
      return { title: info.name, cols: ['Note No', 'Date', 'Type', 'Ref Doc', 'Party', 'Settlement', 'Amount'], rows, rawExcel: fRetAll, summaryText: `${fRetAll.length} Return Notes` };
    }

    if (typeId === 'CONSIGN') {
      const rows = fCon.map(c => [c.consNo, c.mode, c.date, c.partyName, c.warehouseName, c.status, fmt(c.totalValue), fmt(c.settledAmount || 0)]);
      return { title: info.name, cols: ['Ref No', 'Mode', 'Date', 'Partner', 'Warehouse', 'Status', 'Consigned Val', 'Settled'], rows, rawExcel: fCon, summaryText: `${fCon.length} Consignments` };
    }

    // BOM_PROD
    const rows = fProd.map(p => [p.batchNo, p.date, p.action, p.productName, p.warehouseName, p.qty, canCost() ? fmt(p.totalCost) : '-']);
    return { title: info.name, cols: ['Batch / WO', 'Date', 'Action', 'BOM Product', 'Warehouse', 'Qty', 'FIFO Cost'], rows, rawExcel: fProd, summaryText: `${fProd.length} Work Orders` };
  };

  const syncInputs = () => {
    const mode = document.getElementById('rc-fy').value;
    document.getElementById('rc-q-wrap').classList.toggle('hidden', mode === 'CUSTOM' || mode === 'ALL_TIME');
    document.getElementById('rc-cust-wrap').classList.toggle('hidden', mode !== 'CUSTOM');
  };

  const renderPreview = () => {
    const typeId = document.getElementById('rc-type').value;
    const fy = document.getElementById('rc-fy').value;
    const q = document.getElementById('rc-q').value;
    const whId = document.getElementById('rc-wh').value;

    let start = '', end = '', periodLabel = 'All Time';
    if (fy === 'CUSTOM') {
      start = document.getElementById('rc-st').value; end = document.getElementById('rc-en').value;
      if (start > end) return Utils.toast('Start Date cannot exceed End Date', 'error');
      periodLabel = `${start} to ${end}`;
    } else if (fy !== 'ALL_TIME') {
      [start, end] = getFiscalRange(fy, q);
      periodLabel = `FY ${fy}-${Number(fy) + 1} (${q}: ${start} to ${end})`;
    }

    const rep = buildReportData(typeId, start, end, whId);
    const whName = whId ? (warehouses.find(w => w.id === whId)?.name || whId) : 'All Locations';
    currentReport = { ...rep, sub: `Period: ${periodLabel} • Location: ${whName} • Currency: ${Utils.activeCurrency.code}` };

    document.getElementById('rc-title').textContent = currentReport.title;
    document.getElementById('rc-sub').textContent = currentReport.sub;
    document.getElementById('rc-summary-badge').textContent = currentReport.summaryText || '';

    const wrap = document.getElementById('rc-table-wrap');
    wrap.innerHTML = !currentReport.rows.length
      ? `<p class="p-8 text-center text-slate-400 text-sm">No records found for this report and filter selection.</p>`
      : `<table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600"><tr>${currentReport.cols.map(c => `<th class="p-2.5">${c}</th>`).join('')}</tr></thead>
          <tbody class="divide-y">${currentReport.rows.map(r => `<tr class="hover:bg-slate-50">${r.map((cell, i) => `<td class="p-2.5 ${i === r.length - 1 ? 'font-bold' : ''}">${cell}</td>`).join('')}</tr>`).join('')}</tbody>
        </table>`;
    Utils.enableTableSort(wrap);
  };

  ['rc-type', 'rc-q', 'rc-st', 'rc-en', 'rc-wh'].forEach(id => document.getElementById(id).onchange = renderPreview);
  document.getElementById('rc-fy').onchange = () => { syncInputs(); renderPreview(); };

  // Print / Save PDF (A4 Modernized Report Layout) (#1, #16)
  document.getElementById('rc-print').onclick = () => {
    const bodyHTML = `<table><thead><tr>${currentReport.cols.map(c => `<th>${c}</th>`).join('')}</tr></thead>
      <tbody>${currentReport.rows.map(r => `<tr>${r.map((c, idx) => `<td style="${idx === r.length - 1 ? 'font-weight:700;' : ''}">${c}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
    Utils.printDocument({
      title: currentReport.title.replace(/^\d+\.\s*/, ''),
      docNo: `RPT-${Utils.today()}`, date: Utils.today(),
      partyTitle: 'Report Scope & Filters', partyName: currentReport.sub,
      bodyHTML, totalsHTML: currentReport.totalsHTML || `<div style="font-weight:700;">${currentReport.summaryText || ''}</div>`,
      settings, forceA4: true
    });
  };

  // Single Report Excel Export
  document.getElementById('rc-excel').onclick = () => {
    const id = document.getElementById('rc-type').value;
    ExcelTool.exportJSON(currentReport.rawExcel, `SmartBiz_${id}_${Utils.today()}.xlsx`, id);
  };

  // Complete All-in-One Multi-Sheet Excel Management Pack
  document.getElementById('rc-pack').onclick = () => {
    const fy = document.getElementById('rc-fy').value;
    const q = document.getElementById('rc-q').value;
    const whId = document.getElementById('rc-wh').value;
    let start = '', end = '';
    if (fy === 'CUSTOM') { start = document.getElementById('rc-st').value; end = document.getElementById('rc-en').value; }
    else if (fy !== 'ALL_TIME') [start, end] = getFiscalRange(fy, q);

    const sheets = {};
    REPORT_CATALOG.forEach(r => {
      sheets[r.id] = buildReportData(r.id, start, end, whId).rawExcel;
    });
    ExcelTool.exportMultiSheet(sheets, `SmartBiz_Complete_BI_Pack_${Utils.today()}.xlsx`);
  };

  syncInputs();
  renderPreview();
}