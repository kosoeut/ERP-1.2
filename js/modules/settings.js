import { DB } from '../core/db.js';
import { Auth } from '../core/auth.js';
import { i18n } from '../core/i18n.js';
import { Utils } from '../core/utils.js';
import { ExcelTool } from '../core/excel.js';
import { BackupTool } from '../core/backup.js';
import { Audit } from '../core/audit.js';

const ALL_PERMS = [
  'dashboard', 'reports', 'sales', 'quotations', 'deliveries', 'customers',
  'purchases', 'suppliers', 'inventory', 'bom', 'consignment', 'accounts', 'settings'
];

export async function renderSettings(container, initialTab = 'company') {
  const [settingsList, employees, categories, expCats, payMethods, taxTiers, payTerms, custTiers, promos, warehouses, logs] = await Promise.all([
    DB.getAll('settings'), DB.getAll('employees'), DB.getAll('productCategories'),
    DB.getAll('expenseCategories'), DB.getAll('paymentMethods'), DB.getAll('taxTiers'),
    DB.getAll('paymentTerms'), DB.getAll('customerTiers'), DB.getAll('promotions'),
    DB.getAll('warehouses'), DB.getAll('auditLogs')
  ]);
  const s = settingsList[0] || { id: 'main', currencies: [], printConfig: {}, barcodeConfig: {} };
  const pc = s.printConfig || {};

  const TABS = [
    { id: 'company', label: i18n.t('set_company'), icon: 'fa-building' },
    { id: 'users', label: i18n.t('set_users'), icon: 'fa-user-shield' },
    { id: 'categories', label: i18n.t('set_categories'), icon: 'fa-sitemap' },
    { id: 'exp_cats', label: i18n.t('set_exp_cats'), icon: 'fa-folder-tree' },
    { id: 'payments', label: i18n.t('set_payments'), icon: 'fa-credit-card' },
    { id: 'tax', label: i18n.t('set_tax'), icon: 'fa-percent' },
    { id: 'terms', label: i18n.t('set_terms'), icon: 'fa-calendar-check' },
    { id: 'tiers', label: i18n.t('set_tiers'), icon: 'fa-medal' },
    { id: 'promotions', label: i18n.t('set_promotions'), icon: 'fa-tags' },
    { id: 'warehouses', label: i18n.t('set_warehouses'), icon: 'fa-map-location-dot' },
    { id: 'print', label: i18n.t('set_print'), icon: 'fa-print' },
    { id: 'activity', label: i18n.t('set_activity'), icon: 'fa-clock-rotate-left' },
    { id: 'backup', label: i18n.t('set_backup'), icon: 'fa-database' }
  ];

  container.innerHTML = `
    <div class="card p-2 mb-4 flex gap-1.5 overflow-x-auto">
      ${TABS.map(t => `
        <button data-stab="${t.id}" class="tab-btn ${initialTab === t.id ? 'active' : ''}">
          <i class="fa-solid ${t.icon} mr-1"></i>${t.label}
        </button>`).join('')}
    </div>
    <div id="settings-panel"></div>
  `;

  container.querySelectorAll('[data-stab]').forEach(btn => {
    btn.onclick = () => renderSettings(container, btn.dataset.stab);
  });

  const panel = document.getElementById('settings-panel');

  // 1. COMPANY & LOGO SETUP
  if (initialTab === 'company') {
    panel.innerHTML = `
      <form id="f-company" class="card p-5 max-w-3xl space-y-4">
        <h3 class="font-bold text-base border-b pb-2">Company Profile &amp; Branding Logo</h3>
        <div class="flex flex-wrap items-center gap-4 p-4 bg-slate-50 rounded-xl border">
          <div id="logo-preview-box" class="w-24 h-20 rounded-lg bg-white border flex items-center justify-center overflow-hidden p-1">
            ${s.logoUrl ? `<img src="${s.logoUrl}" class="max-h-full max-w-full object-contain">` : `<i class="fa-solid fa-image text-slate-300 text-2xl"></i>`}
          </div>
          <div class="flex-1 min-w-[200px] space-y-2">
            <label class="text-xs font-semibold block">Company Logo (Transparent PNG recommended for Waybill &amp; App)</label>
            <div class="flex flex-wrap gap-2">
              <label class="btn-secondary text-xs cursor-pointer">
                <i class="fa-solid fa-upload"></i> Upload Logo
                <input type="file" id="co-logo-file" accept="image/*" class="hidden" />
              </label>
              <button type="button" id="co-logo-clear" class="btn-secondary text-xs text-rose-600">Remove</button>
            </div>
            <input id="co-logo-url" class="input-field text-xs" value="${s.logoUrl || ''}" placeholder="Or paste image URL (https://...)" />
          </div>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div><label class="text-xs font-semibold">Company Name *</label><input id="co-name" class="input-field" value="${s.companyName || ''}" required></div>
          <div><label class="text-xs font-semibold">Tax / Registration ID</label><input id="co-taxid" class="input-field" value="${s.taxId || ''}"></div>
          <div><label class="text-xs font-semibold">Phone</label><input id="co-phone" class="input-field" value="${s.phone || ''}"></div>
          <div><label class="text-xs font-semibold">Email</label><input id="co-email" class="input-field" value="${s.email || ''}"></div>
        </div>
        <div><label class="text-xs font-semibold">Company Address (Paragraph)</label><textarea id="co-addr" rows="3" class="input-field">${s.address || ''}</textarea></div>
        <div><label class="text-xs font-semibold">Bank &amp; Payment Accounts (Paragraph)</label><textarea id="co-bank" rows="3" class="input-field">${s.bankInfo || ''}</textarea></div>
        <button type="submit" class="btn-primary"><i class="fa-solid fa-floppy-disk"></i> Save Company &amp; Logo</button>
      </form>
    `;
    document.getElementById('co-logo-file').onchange = async (e) => {
      const data = await Utils.compressImage(e.target.files[0], 360, 0.85);
      document.getElementById('co-logo-url').value = data;
      document.getElementById('logo-preview-box').innerHTML = `<img src="${data}" class="max-h-full max-w-full object-contain">`;
    };
    document.getElementById('co-logo-clear').onclick = () => {
      document.getElementById('co-logo-url').value = '';
      document.getElementById('logo-preview-box').innerHTML = `<i class="fa-solid fa-image text-slate-300 text-2xl"></i>`;
    };
    document.getElementById('f-company').onsubmit = async (e) => {
      e.preventDefault();
      try {
        const updated = {
          ...s,
          companyName: document.getElementById('co-name').value.trim(),
          taxId: document.getElementById('co-taxid').value.trim(),
          phone: document.getElementById('co-phone').value.trim(),
          email: document.getElementById('co-email').value.trim(),
          address: document.getElementById('co-addr').value.trim(),
          bankInfo: document.getElementById('co-bank').value.trim(),
          logoUrl: document.getElementById('co-logo-url').value.trim()
        };
        await DB.save('settings', updated);
        Utils.applyBrandIdentity(updated);
        await Audit.log('COMPANY_UPDATED', 'settings', 'Updated company profile & logo');
        Utils.toast('Company profile & logo saved!');
      } catch (err) { Utils.toast('Save failed: ' + err.message, 'error'); }
    };
  }

  // 2. USERS, AUTO-LOGIN & GRANULAR FINANCIAL RIGHTS
  else if (initialTab === 'users') {
    panel.innerHTML = `
      <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
        <div class="flex flex-wrap gap-2">
          <button id="btn-add-usr" class="btn-primary text-xs"><i class="fa-solid fa-user-plus"></i> Add User + Auto Login</button>
          <button id="btn-exp-usr" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
          <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import<input type="file" id="imp-usr" accept=".xlsx,.csv" class="hidden"></label>
        </div>
        <span class="text-xs text-slate-500"><i class="fa-solid fa-lock text-blue-600 mr-1"></i>Creates Firebase Auth login automatically</span>
      </div>
      <div class="card overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr>
              <th class="p-3">User / Login Email</th><th class="p-3">Tier / Dept</th><th class="p-3">Comm %</th>
              <th class="p-3">Financial Visibility Rights</th><th class="p-3">Module Access</th><th class="p-3">Status</th><th class="p-3 text-right">Actions</th>
            </tr>
          </thead>
          <tbody class="divide-y">
            ${employees.map(u => {
              const isAll = (u.permissions || []).includes('all');
              return `
                <tr class="hover:bg-slate-50">
                  <td class="p-3"><strong>${u.name}</strong><div class="text-slate-400">${u.email || '-'} • ${u.phone || ''}</div></td>
                  <td class="p-3"><span class="badge bg-indigo-100 text-indigo-700">${u.tier}</span><div class="text-[10px] text-slate-400 mt-0.5">${u.department || ''}</div></td>
                  <td class="p-3 font-semibold">${u.commissionPct || 0}%</td>
                  <td class="p-3 space-x-1 whitespace-nowrap">
                    <span class="badge ${isAll || u.viewCostPrice ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-50 text-rose-500'}">Cost: ${isAll || u.viewCostPrice ? 'Yes' : 'Hide'}</span>
                    <span class="badge ${isAll || u.viewPnL ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-50 text-rose-500'}">P&amp;L: ${isAll || u.viewPnL ? 'Yes' : 'Hide'}</span>
                    <span class="badge ${isAll || u.viewGPMargin ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-50 text-rose-500'}">GP/GM: ${isAll || u.viewGPMargin ? 'Yes' : 'Hide'}</span>
                  </td>
                  <td class="p-3 max-w-[190px] text-slate-500">${isAll ? 'Full Admin Access' : (u.permissions || []).join(', ')}</td>
                  <td class="p-3"><span class="badge ${u.active !== false ? 'bg-emerald-100 text-emerald-700' : 'bg-rose-100 text-rose-700'}">${u.active !== false ? 'Active' : 'Disabled'}</span></td>
                  <td class="p-3 text-right whitespace-nowrap space-x-2">
                    <button data-ed-u="${u.id}" class="text-blue-600 font-semibold">Edit</button>
                    <button data-dl-u="${u.id}" class="text-rose-600">Delete</button>
                  </td>
                </tr>`;
            }).join('')}
          </tbody>
        </table>
      </div>
    `;

    const openUserModal = (u = null) => {
      const isEdit = !!u;
      const user = u || {
        name: '', email: '', phone: '', tier: 'Sales Staff', department: 'Sales',
        commissionPct: 2, active: true, canEditDelete: false,
        viewCostPrice: false, viewPnL: false, viewGPMargin: false,
        permissions: ['dashboard', 'sales', 'quotations', 'deliveries', 'customers']
      };
      const isAll = (user.permissions || []).includes('all');

      Utils.openModal(isEdit ? `Edit User & Rights: ${user.name}` : 'Create User / Employee + Login Setup', `
        <form id="f-usr" class="space-y-3" novalidate>
          <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
            <div><label class="text-xs font-semibold">Full Name *</label><input id="u-name" class="input-field" value="${user.name}" required></div>
            <div><label class="text-xs font-semibold">Login Email *</label><input id="u-email" type="email" class="input-field" value="${user.email || ''}" ${isEdit ? 'readonly' : ''} required></div>
            <div><label class="text-xs font-semibold">Phone</label><input id="u-phone" class="input-field" value="${user.phone || ''}"></div>
            <div><label class="text-xs font-semibold">User Tier / Role *</label><input id="u-tier" class="input-field" value="${user.tier}" required></div>
            <div><label class="text-xs font-semibold">Department</label><input id="u-dept" class="input-field" value="${user.department || ''}"></div>
            <div><label class="text-xs font-semibold">Sales Commission %</label><input id="u-comm" type="number" step="0.5" class="input-field" value="${user.commissionPct || 0}"></div>
          </div>

          <div class="p-3 bg-blue-50 rounded-xl border border-blue-200 space-y-2">
            <label class="flex items-center gap-2 text-xs font-bold text-blue-900 cursor-pointer">
              <input id="u-mk-login" type="checkbox" ${!isEdit ? 'checked' : ''} />
              ${isEdit ? 'Provision Login Account (if not created in Firebase Auth yet)' : 'Create Login Credentials Automatically Now'}
            </label>
            <div id="u-pw-wrap" class="${isEdit ? 'hidden' : ''} grid grid-cols-1 md:grid-cols-2 gap-2">
              <div>
                <label class="text-[11px] font-semibold text-blue-800">Initial Login Password (min 6 chars)</label>
                <input id="u-pw" type="password" class="input-field text-xs" placeholder="e.g. Staff@123" />
              </div>
              <div class="flex items-end text-[11px] text-blue-700 pb-1">Admin stays signed in while new login is created.</div>
            </div>
          </div>

          <div class="p-3 bg-amber-50/70 rounded-xl border border-amber-200 space-y-2">
            <div class="text-xs font-bold text-amber-900"><i class="fa-solid fa-eye-slash mr-1"></i> Sensitive Financial &amp; Action Rights</div>
            <div class="grid grid-cols-2 md:grid-cols-3 gap-2 text-xs font-semibold">
              <label class="flex items-center gap-1.5"><input id="u-cost" type="checkbox" ${isAll || user.viewCostPrice ? 'checked' : ''}> View Cost Price &amp; FIFO</label>
              <label class="flex items-center gap-1.5"><input id="u-pnl" type="checkbox" ${isAll || user.viewPnL ? 'checked' : ''}> View P&amp;L Statement</label>
              <label class="flex items-center gap-1.5"><input id="u-gp" type="checkbox" ${isAll || user.viewGPMargin ? 'checked' : ''}> View GP &amp; GM %</label>
              <label class="flex items-center gap-1.5"><input id="u-ced" type="checkbox" ${user.canEditDelete !== false ? 'checked' : ''}> Allow Edit &amp; Delete</label>
              <label class="flex items-center gap-1.5"><input id="u-act" type="checkbox" ${user.active !== false ? 'checked' : ''}> Active Account</label>
              <label class="flex items-center gap-1.5 text-blue-700"><input id="u-all" type="checkbox" ${isAll ? 'checked' : ''}> Full Admin (All)</label>
            </div>
          </div>

          <div class="grid grid-cols-2 md:grid-cols-4 gap-2 p-3 bg-slate-50 rounded-xl border text-xs">
            ${ALL_PERMS.map(p => `<label class="flex items-center gap-1.5"><input type="checkbox" name="uperm" value="${p}" ${isAll || (user.permissions || []).includes(p) ? 'checked' : ''}> ${p}</label>`).join('')}
          </div>

          <button type="submit" id="btn-usr-submit" class="btn-primary w-full justify-center">Save User &amp; Permissions</button>
        </form>
      `);

      const mkLogin = document.getElementById('u-mk-login');
      const pwWrap = document.getElementById('u-pw-wrap');
      const pwInput = document.getElementById('u-pw');
      mkLogin.onchange = () => { pwWrap.classList.toggle('hidden', !mkLogin.checked); };
      const allChk = document.getElementById('u-all');
      const rightIds = ['u-cost', 'u-pnl', 'u-gp', 'u-ced', 'u-act'];
      const permChks = [...document.querySelectorAll('input[name="uperm"]')];

      const setAllBoxes = (checked) => {
        rightIds.forEach(id => { document.getElementById(id).checked = checked; });
        permChks.forEach(c => { c.checked = checked; });
      };

      allChk.onchange = () => setAllBoxes(allChk.checked);

      [...rightIds.map(id => document.getElementById(id)), ...permChks].forEach(el => {
        el.onchange = () => {
          if (!el.checked) allChk.checked = false;
          else if (rightIds.every(id => document.getElementById(id).checked) && permChks.every(c => c.checked)) {
            allChk.checked = true;
          }
        };
      });

      if (allChk.checked) setAllBoxes(true);

      document.getElementById('f-usr').onsubmit = async (e) => {
        e.preventDefault();
        const name = document.getElementById('u-name').value.trim();
        const email = document.getElementById('u-email').value.trim();
        if (!name || !email) return Utils.toast('Enter Name and Email', 'error');
        const password = pwInput.value;
        const submitBtn = document.getElementById('btn-usr-submit');

        if (mkLogin.checked) {
          if (!password || password.length < 6) return Utils.toast('Password must be at least 6 characters', 'error');
          submitBtn.disabled = true;
          submitBtn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Provisioning Login...`;
          try {
            await Auth.createEmployeeLogin(email, password);
            Utils.toast(`Login created for ${email}!`, 'info');
          } catch (err) {
            submitBtn.disabled = false;
            submitBtn.innerHTML = 'Save User & Permissions';
            if (!String(err.message).includes('email-already-in-use')) {
              return Utils.toast(`Login setup failed: ${err.message}`, 'error');
            }
            Utils.toast('Email already exists in Auth — updating profile & rights.', 'warning');
          }
        }

        const isAdmin = document.getElementById('u-all').checked;
        const perms = isAdmin ? ['all'] : [...document.querySelectorAll('input[name="uperm"]:checked')].map(c => c.value);

        await DB.save('employees', {
          ...user, name, email,
          phone: document.getElementById('u-phone').value.trim(),
          tier: document.getElementById('u-tier').value.trim() || 'Staff',
          department: document.getElementById('u-dept').value.trim(),
          commissionPct: Number(document.getElementById('u-comm').value) || 0,
          active: document.getElementById('u-act').checked,
          canEditDelete: isAdmin || document.getElementById('u-ced').checked,
          viewCostPrice: isAdmin || document.getElementById('u-cost').checked,
          viewPnL: isAdmin || document.getElementById('u-pnl').checked,
          viewGPMargin: isAdmin || document.getElementById('u-gp').checked,
          ...(mkLogin.checked && password ? { demoPassword: password } : {}),
          permissions: perms
        });
        await Audit.log(isEdit ? 'USER_UPDATED' : 'USER_CREATED', 'settings', `${email}`);
        Utils.closeModal(); Utils.toast('User & Rights saved!'); renderSettings(container, 'users');
      };
    };

    document.getElementById('btn-add-usr').onclick = () => openUserModal();
    document.getElementById('btn-exp-usr').onclick = () => ExcelTool.exportJSON(employees, 'Users_Access_List.xlsx', 'Users');
    document.getElementById('imp-usr').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
      for (const r of rows) if (r.Name && r.Email) {
        await DB.save('employees', { name: r.Name, email: r.Email, phone: r.Phone || '', tier: r.Tier || 'Staff', department: r.Department || '', commissionPct: Number(r.CommissionPct) || 0, active: true, canEditDelete: false, viewCostPrice: false, viewPnL: false, viewGPMargin: false, permissions: ['dashboard', 'sales'] });
      }
      renderSettings(container, 'users');
    });
    panel.querySelectorAll('[data-ed-u]').forEach(b => b.onclick = () => openUserModal(employees.find(x => x.id === b.dataset.edU)));
    panel.querySelectorAll('[data-dl-u]').forEach(b => b.onclick = async () => { if (confirm('Delete user profile?')) { await DB.remove('employees', b.dataset.dlU); renderSettings(container, 'users'); } });
  }

  // 3. 3-LAYER PRODUCT CATEGORY SETUP
  else if (initialTab === 'categories') {
    const getPath = (c) => {
      if (c.level === 1) return c.name;
      const p1 = categories.find(x => x.id === c.parentId);
      if (c.level === 2) return `${p1?.name || '?'} > ${c.name}`;
      const p0 = categories.find(x => x.id === p1?.parentId);
      return `${p0?.name || '?'} > ${p1?.name || '?'} > ${c.name}`;
    };

    panel.innerHTML = `
      <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
        <div class="flex flex-wrap gap-2">
          <button id="btn-add-cat" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Add Category (L1 / L2 / L3)</button>
          <button id="btn-exp-cat" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
          <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import<input type="file" id="imp-cat" accept=".xlsx,.csv" class="hidden"></label>
        </div>
        <span class="text-xs text-slate-500">Layer 1 (Main) → Layer 2 (Sub) → Layer 3 (Child)</span>
      </div>
      <div class="card overflow-x-auto">
        <table class="w-full text-xs text-left">
          <thead class="bg-slate-50 border-b text-slate-600">
            <tr><th class="p-3">Layer</th><th class="p-3">Category Name</th><th class="p-3">Full 3-Layer Path</th><th class="p-3 text-right">Actions</th></tr>
          </thead>
          <tbody class="divide-y">
            ${categories.sort((a, b) => a.level - b.level || getPath(a).localeCompare(getPath(b))).map(c => `
              <tr class="hover:bg-slate-50">
                <td class="p-3"><span class="badge ${c.level === 1 ? 'bg-blue-100 text-blue-800' : c.level === 2 ? 'bg-indigo-100 text-indigo-700' : 'bg-emerald-100 text-emerald-700'}">Layer ${c.level}</span></td>
                <td class="p-3 font-bold">${c.name}</td>
                <td class="p-3 text-slate-600">${getPath(c)}</td>
                <td class="p-3 text-right space-x-2 whitespace-nowrap">
                  <button data-ed-cat="${c.id}" class="text-blue-600 font-semibold">Edit</button>
                  <button data-dl-cat="${c.id}" class="text-rose-600">Delete</button>
                </td>
              </tr>`).join('')}
          </tbody>
        </table>
      </div>
    `;

    const openCatModal = (existing = null) => {
      const c = existing || { name: '', level: 1, parentId: '' };
      Utils.openModal(existing ? 'Edit Category' : 'Add 3-Layer Product Category', `
        <form id="f-cat" class="space-y-3">
          <div>
            <label class="text-xs font-semibold">Category Layer</label>
            <select id="cat-lvl" class="input-field">
              <option value="1" ${c.level === 1 ? 'selected' : ''}>Layer 1 — Main Category</option>
              <option value="2" ${c.level === 2 ? 'selected' : ''}>Layer 2 — Sub Category (Under L1)</option>
              <option value="3" ${c.level === 3 ? 'selected' : ''}>Layer 3 — Child Category (Under L2)</option>
            </select>
          </div>
          <div id="cat-parent-wrap" class="${c.level === 1 ? 'hidden' : ''}">
            <label class="text-xs font-semibold">Parent Category</label>
            <select id="cat-par" class="input-field"></select>
          </div>
          <div><label class="text-xs font-semibold">Category Name *</label><input id="cat-name" class="input-field" value="${c.name}" required></div>
          <button type="submit" class="btn-primary w-full justify-center">Save Category</button>
        </form>
      `, 'md');

      const fillParents = () => {
        const lvl = Number(document.getElementById('cat-lvl').value);
        const wrap = document.getElementById('cat-parent-wrap');
        const sel = document.getElementById('cat-par');
        wrap.classList.toggle('hidden', lvl === 1);
        if (lvl > 1) {
          const parents = categories.filter(x => x.level === lvl - 1 && x.id !== c.id);
          sel.innerHTML = parents.map(p => `<option value="${p.id}" ${p.id === c.parentId ? 'selected' : ''}>${getPath(p)}</option>`).join('');
        }
      };
      document.getElementById('cat-lvl').onchange = fillParents;
      fillParents();

      document.getElementById('f-cat').onsubmit = async (e) => {
        e.preventDefault();
        const level = Number(document.getElementById('cat-lvl').value);
        const parentId = level === 1 ? '' : document.getElementById('cat-par').value;
        if (level > 1 && !parentId) return Utils.toast(`Create a Layer ${level - 1} category first`, 'error');
        await DB.save('productCategories', { ...c, name: document.getElementById('cat-name').value.trim(), level, parentId });
        Utils.closeModal(); Utils.toast('Category saved!'); renderSettings(container, 'categories');
      };
    };

    document.getElementById('btn-add-cat').onclick = () => openCatModal();
    document.getElementById('btn-exp-cat').onclick = () => ExcelTool.exportJSON(categories.map(c => ({ ID: c.id, Layer: c.level, Name: c.name, Path: getPath(c) })), 'Product_Categories_3Layer.xlsx', 'Categories');
    document.getElementById('imp-cat').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
      let current = await DB.getAll('productCategories');
      const ensure = async (name, level, parentId) => {
        let found = current.find(x => x.level === level && x.parentId === parentId && x.name.toLowerCase() === name.toLowerCase());
        if (!found) { found = await DB.save('productCategories', { name, level, parentId }); current.push(found); }
        return found;
      };
      for (const r of rows) {
        if (r.Layer1) {
          const l1 = await ensure(String(r.Layer1).trim(), 1, '');
          if (r.Layer2) {
            const l2 = await ensure(String(r.Layer2).trim(), 2, l1.id);
            if (r.Layer3) await ensure(String(r.Layer3).trim(), 3, l2.id);
          }
        } else if (r.Name) await ensure(String(r.Name).trim(), Number(r.Layer) || 1, '');
      }
      renderSettings(container, 'categories');
    });
    panel.querySelectorAll('[data-ed-cat]').forEach(b => b.onclick = () => openCatModal(categories.find(x => x.id === b.dataset.edCat)));
    panel.querySelectorAll('[data-dl-cat]').forEach(b => b.onclick = async () => { if (confirm('Delete category?')) { await DB.remove('productCategories', b.dataset.dlCat); renderSettings(container, 'categories'); } });
  }

  // 4. EXPENSE CATEGORIES SETUP
  else if (initialTab === 'exp_cats') {
    renderSimpleCrud(panel, {
      title: 'Expense Categories Setup', col: 'expenseCategories', list: expCats, tab: 'exp_cats', container,
      columns: ['Code', 'Expense Category Name', 'Description / Note', 'Status'],
      rowFn: x => `<td class="p-3 font-mono font-bold">${x.code || '-'}</td><td class="p-3 font-semibold">${x.name}</td><td class="p-3 text-slate-500">${x.note || '-'}</td><td class="p-3"><span class="badge bg-emerald-100 text-emerald-700">Active</span></td>`,
      fields: [
        { id: 'code', label: 'Category Code (e.g. EXP-RENT)', req: true },
        { id: 'name', label: 'Expense Category Name *', req: true },
        { id: 'note', label: 'Description / Remark', type: 'textarea', def: '' }
      ]
    });
  }

  // 5-10. PAYMENT METHODS, TAX, TERMS, TIERS, PROMOTIONS, WAREHOUSES
  else if (initialTab === 'payments') {
    renderSimpleCrud(panel, {
      title: 'Payment Methods Setup', col: 'paymentMethods', list: payMethods, tab: 'payments', container,
      columns: ['Name', 'Type', 'Account No', 'Status'],
      rowFn: x => `<td class="p-3 font-semibold">${x.name}</td><td class="p-3">${x.type}</td><td class="p-3 font-mono">${x.accountNo || '-'}</td><td class="p-3"><span class="badge ${x.active !== false ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-200'}">${x.active !== false ? 'Active' : 'Disabled'}</span></td>`,
      fields: [
        { id: 'name', label: 'Method Name (e.g. KBZPay)', req: true },
        { id: 'type', label: 'Category (Cash / Bank / Mobile Wallet / Credit)', def: 'Mobile Wallet' },
        { id: 'accountNo', label: 'Account / Phone Number', def: '' }
      ]
    });
  } else if (initialTab === 'tax') {
    renderSimpleCrud(panel, {
      title: 'Tax Tiers Setup', col: 'taxTiers', list: taxTiers, tab: 'tax', container,
      columns: ['Tax Name', 'Rate %', 'Mode'],
      rowFn: x => `<td class="p-3 font-semibold">${x.name}</td><td class="p-3 font-bold text-blue-600">${x.rate}%</td><td class="p-3">${x.inclusive ? 'Tax Inclusive' : 'Tax Exclusive'}</td>`,
      fields: [
        { id: 'name', label: 'Tax Tier Name', req: true },
        { id: 'rate', label: 'Tax Rate %', type: 'number', def: 5, req: true }
      ]
    });
  } else if (initialTab === 'terms') {
    renderSimpleCrud(panel, {
      title: 'Payment Terms Setup', col: 'paymentTerms', list: payTerms, tab: 'terms', container,
      columns: ['Term Name', 'Credit Days', 'Note'],
      rowFn: x => `<td class="p-3 font-semibold">${x.name}</td><td class="p-3 font-bold">${x.days} Days</td><td class="p-3 text-slate-500">${x.note || ''}</td>`,
      fields: [
        { id: 'name', label: 'Term Name (e.g. Net 30 Days)', req: true },
        { id: 'days', label: 'Due Days', type: 'number', def: 15, req: true },
        { id: 'note', label: 'Terms Note / Remarks', type: 'textarea', def: '' }
      ]
    });
  } else if (initialTab === 'tiers') {
    renderSimpleCrud(panel, {
      title: 'Customer Price Tiers & Discounts', col: 'customerTiers', list: custTiers, tab: 'tiers', container,
      columns: ['Tier Name', 'Default Discount %', 'Min Spend Auto-Upgrade'],
      rowFn: x => `<td class="p-3 font-semibold">${x.name}</td><td class="p-3 font-bold text-emerald-600">-${x.discountPct}%</td><td class="p-3">${Utils.formatMoney(x.minSpend)}</td>`,
      fields: [
        { id: 'name', label: 'Tier Name', req: true },
        { id: 'discountPct', label: 'Default Discount %', type: 'number', def: 5, req: true },
        { id: 'minSpend', label: 'Min Lifetime Spend (Base)', type: 'number', def: 0 }
      ]
    });
  } else if (initialTab === 'promotions') {
    renderSimpleCrud(panel, {
      title: 'Promotion Campaigns Setup', col: 'promotions', list: promos, tab: 'promotions', container,
      columns: ['Code', 'Campaign Name', 'Discount', 'Min Spend', 'Validity'],
      rowFn: x => `<td class="p-3 font-mono font-bold text-purple-700">${x.code}</td><td class="p-3 font-semibold">${x.name}</td><td class="p-3">${x.type === 'percent' ? x.value + '%' : Utils.formatMoney(x.value)}</td><td class="p-3">${Utils.formatMoney(x.minSpend)}</td><td class="p-3 text-[11px]">${x.startDate} → ${x.endDate}</td>`,
      fields: [
        { id: 'code', label: 'Promo Code', req: true },
        { id: 'name', label: 'Campaign Name', req: true },
        { id: 'type', label: 'Type (percent or fixed)', def: 'percent' },
        { id: 'value', label: 'Discount Value', type: 'number', def: 10, req: true },
        { id: 'minSpend', label: 'Min Spend', type: 'number', def: 0 },
        { id: 'startDate', label: 'Start Date', type: 'date', def: Utils.today() },
        { id: 'endDate', label: 'End Date', type: 'date', def: '2026-12-31' }
      ]
    });
  } else if (initialTab === 'warehouses') {
    renderSimpleCrud(panel, {
      title: 'Multi-Locations / Warehouses Setup', col: 'warehouses', list: warehouses, tab: 'warehouses', container,
      columns: ['Code', 'Warehouse / Branch Name', 'Address', 'Phone'],
      rowFn: x => `<td class="p-3 font-mono font-bold">${x.code || '-'}</td><td class="p-3 font-semibold">${x.name}</td><td class="p-3 text-slate-600">${Utils.nl2br(x.location)}</td><td class="p-3">${x.phone || ''}</td>`,
      fields: [
        { id: 'code', label: 'Location Code (e.g. YGN-HQ)', req: true },
        { id: 'name', label: 'Location / Warehouse Name', req: true },
        { id: 'location', label: 'Full Address (Paragraph)', type: 'textarea', def: '' },
        { id: 'phone', label: 'Branch Phone', def: '' }
      ]
    });
  }

  // 11. DETAILED PRINT, LAYOUT & BARCODE STICKER SIZE/GAP SETUP
  else if (initialTab === 'print') {
    const bc = s.barcodeConfig || { labelWidthMm: 50, labelHeightMm: 30, columns: 3, gapXMm: 4, gapYMm: 4, pageMarginMm: 5, barcodeHeightPx: 32, fontSizePx: 10, showCompany: true, showPrice: true, showSku: true };
    panel.innerHTML = `
      <div class="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <form id="f-print" class="card p-5 space-y-3.5">
          <div class="flex justify-between items-center border-b pb-2">
            <h3 class="font-bold text-sm">Document Print &amp; Layout Settings</h3>
            <button type="button" id="btn-test-print" class="btn-secondary text-xs"><i class="fa-solid fa-print"></i> Test A4</button>
          </div>
          <div class="grid grid-cols-2 gap-3">
            <div><label class="text-xs font-semibold">Default Layout</label>
              <select id="pc-layout" class="input-field">
                <option value="a4_modern" ${pc.layout === 'a4_modern' ? 'selected' : ''}>A4 Modern Enterprise</option>
                <option value="thermal" ${pc.layout === 'thermal' ? 'selected' : ''}>80mm Thermal Receipt</option>
              </select>
            </div>
            <div><label class="text-xs font-semibold">Brand Accent Color</label><input id="pc-color" type="color" class="input-field h-9 p-1" value="${pc.accentColor || '#1e40af'}"></div>
            <div><label class="text-xs font-semibold">Body Font Size (px)</label><input id="pc-font" type="number" min="9" max="16" class="input-field" value="${pc.fontSize || 12}"></div>
            <div><label class="text-xs font-semibold">Logo Height (px)</label><input id="pc-logoh" type="number" min="28" max="90" class="input-field" value="${pc.logoHeight || 54}"></div>
          </div>
          <div class="grid grid-cols-2 gap-2 text-xs font-semibold p-3 bg-slate-50 rounded-xl border">
            <label class="flex items-center gap-1.5"><input id="pc-slogo" type="checkbox" ${pc.showLogo !== false ? 'checked' : ''}> Show Logo</label>
            <label class="flex items-center gap-1.5"><input id="pc-stax" type="checkbox" ${pc.showTaxId !== false ? 'checked' : ''}> Show Tax ID</label>
            <label class="flex items-center gap-1.5"><input id="pc-sbank" type="checkbox" ${pc.showBankInfo !== false ? 'checked' : ''}> Show Bank Info</label>
            <label class="flex items-center gap-1.5"><input id="pc-ssign" type="checkbox" ${pc.showSignatures !== false ? 'checked' : ''}> Signature Lines</label>
          </div>
          <div><label class="text-xs font-semibold">Header Note</label><textarea id="pc-head" rows="2" class="input-field">${pc.headerNote || ''}</textarea></div>
          <div><label class="text-xs font-semibold">Footer Note</label><textarea id="pc-foot" rows="2" class="input-field">${pc.footerNote || ''}</textarea></div>
          <div><label class="text-xs font-semibold">Terms &amp; Conditions (Paragraph)</label><textarea id="pc-terms" rows="3" class="input-field">${pc.termsText || ''}</textarea></div>
          <button type="submit" class="btn-primary w-full justify-center"><i class="fa-solid fa-floppy-disk"></i> Save Document Layout</button>
        </form>

        <form id="f-bc-cfg" class="card p-5 space-y-3.5 h-fit">
          <div class="border-b pb-2">
            <h3 class="font-bold text-sm"><i class="fa-solid fa-barcode text-blue-600 mr-1"></i> Barcode Sticker Size &amp; Gap Setup</h3>
            <p class="text-[11px] text-slate-400">Configure exact dimensions (mm) for Thermal Roll or A4 Sticker Sheets</p>
          </div>
          <div class="grid grid-cols-2 md:grid-cols-3 gap-3">
            <div><label class="text-xs font-semibold">Sticker Width (mm)</label><input id="bc-w" type="number" min="20" max="150" step="0.5" class="input-field" value="${bc.labelWidthMm || 50}"></div>
            <div><label class="text-xs font-semibold">Sticker Height (mm)</label><input id="bc-h" type="number" min="12" max="120" step="0.5" class="input-field" value="${bc.labelHeightMm || 30}"></div>
            <div><label class="text-xs font-semibold">Columns per Row</label><input id="bc-cols" type="number" min="1" max="6" class="input-field" value="${bc.columns || 3}"></div>
            <div><label class="text-xs font-semibold">Horizontal Gap (mm)</label><input id="bc-gx" type="number" min="0" max="30" step="0.5" class="input-field" value="${bc.gapXMm ?? 4}"></div>
            <div><label class="text-xs font-semibold">Vertical Gap (mm)</label><input id="bc-gy" type="number" min="0" max="30" step="0.5" class="input-field" value="${bc.gapYMm ?? 4}"></div>
            <div><label class="text-xs font-semibold">Page Margin (mm)</label><input id="bc-mg" type="number" min="0" max="25" step="0.5" class="input-field" value="${bc.pageMarginMm ?? 5}"></div>
            <div><label class="text-xs font-semibold">Barcode Height (px)</label><input id="bc-bh" type="number" min="18" max="70" class="input-field" value="${bc.barcodeHeightPx || 32}"></div>
            <div><label class="text-xs font-semibold">Label Font (px)</label><input id="bc-fs" type="number" min="7" max="16" class="input-field" value="${bc.fontSizePx || 10}"></div>
          </div>
          <div class="flex flex-wrap gap-4 p-3 bg-slate-50 rounded-xl border text-xs font-semibold">
            <label class="flex items-center gap-1.5"><input id="bc-sco" type="checkbox" ${bc.showCompany !== false ? 'checked' : ''}> Show Company</label>
            <label class="flex items-center gap-1.5"><input id="bc-ssku" type="checkbox" ${bc.showSku !== false ? 'checked' : ''}> Show SKU</label>
            <label class="flex items-center gap-1.5"><input id="bc-spr" type="checkbox" ${bc.showPrice !== false ? 'checked' : ''}> Show Price</label>
          </div>
          <button type="submit" class="btn-primary w-full justify-center"><i class="fa-solid fa-floppy-disk"></i> Save Barcode Sticker Setup</button>
        </form>
      </div>
    `;

    const readPC = () => ({
      layout: document.getElementById('pc-layout').value,
      accentColor: document.getElementById('pc-color').value,
      fontSize: Number(document.getElementById('pc-font').value) || 12,
      logoHeight: Number(document.getElementById('pc-logoh').value) || 54,
      showLogo: document.getElementById('pc-slogo').checked,
      showTaxId: document.getElementById('pc-stax').checked,
      showBankInfo: document.getElementById('pc-sbank').checked,
      showSignatures: document.getElementById('pc-ssign').checked,
      headerNote: document.getElementById('pc-head').value,
      footerNote: document.getElementById('pc-foot').value,
      termsText: document.getElementById('pc-terms').value
    });

    document.getElementById('f-print').onsubmit = async (e) => {
      e.preventDefault();
      await DB.save('settings', { ...s, printConfig: readPC() });
      Utils.toast('Document Print settings saved!');
    };

    document.getElementById('f-bc-cfg').onsubmit = async (e) => {
      e.preventDefault();
      const barcodeConfig = {
        labelWidthMm: Number(document.getElementById('bc-w').value) || 50,
        labelHeightMm: Number(document.getElementById('bc-h').value) || 30,
        columns: Number(document.getElementById('bc-cols').value) || 3,
        gapXMm: Number(document.getElementById('bc-gx').value) || 0,
        gapYMm: Number(document.getElementById('bc-gy').value) || 0,
        pageMarginMm: Number(document.getElementById('bc-mg').value) || 0,
        barcodeHeightPx: Number(document.getElementById('bc-bh').value) || 32,
        fontSizePx: Number(document.getElementById('bc-fs').value) || 10,
        showCompany: document.getElementById('bc-sco').checked,
        showSku: document.getElementById('bc-ssku').checked,
        showPrice: document.getElementById('bc-spr').checked
      };
      await DB.save('settings', { ...s, barcodeConfig });
      Utils.toast('Barcode Sticker Size & Gap saved!');
    };

    document.getElementById('btn-test-print').onclick = () => Utils.printDocument({
      title: 'SAMPLE INVOICE', docNo: 'INV-PREVIEW-01', date: Utils.today(), dueDate: Utils.addDays(Utils.today(), 15), statusBadge: 'PAID',
      partyTitle: 'Bill To', partyName: 'Sample Enterprise Co., Ltd', partyMeta: 'Yangon, Myanmar • 09-5551234',
      bodyHTML: `<table><thead><tr><th>Description</th><th>Qty</th><th style="text-align:right;">Total</th></tr></thead><tbody><tr><td>Premium Coffee Beans (1kg)</td><td>2</td><td style="text-align:right;">${Utils.formatMoney(70000)}</td></tr></tbody></table>`,
      totalsHTML: `<div>Subtotal: ${Utils.formatMoney(70000)}</div><div style="font-size:15px;font-weight:800;margin-top:4px;">TOTAL: ${Utils.formatMoney(70000)}</div>`,
      settings: { ...s, printConfig: readPC() }
    });
  }

  // 12. GROUP-FILTERED ACTIVITY LOG
  else if (initialTab === 'activity') {
    const modules = [...new Set(logs.map(l => l.module || 'other'))];
    const actors = [...new Set(logs.map(l => l.employeeName || 'System'))];
    panel.innerHTML = `
      <div class="card p-4 space-y-3">
        <div class="flex flex-wrap gap-2 items-end justify-between">
          <div class="flex flex-wrap gap-2 items-end">
            <div><label class="text-[11px] font-semibold block">Module Group</label><select id="al-mod" class="input-field text-xs w-36"><option value="">All Modules</option>${modules.map(m => `<option>${m}</option>`).join('')}</select></div>
            <div><label class="text-[11px] font-semibold block">User / Staff</label><select id="al-usr" class="input-field text-xs w-40"><option value="">All Users</option>${actors.map(a => `<option>${a}</option>`).join('')}</select></div>
            <div><label class="text-[11px] font-semibold block">From Date</label><input id="al-from" type="date" class="input-field text-xs w-36"></div>
            <div><label class="text-[11px] font-semibold block">Keyword</label><input id="al-q" class="input-field text-xs w-40" placeholder="Search..."></div>
          </div>
          <button id="btn-exp-al" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export Log</button>
        </div>
        <div id="al-list" class="max-h-[460px] overflow-y-auto divide-y text-xs border rounded-xl"></div>
      </div>
    `;
    let filtered = [];
    const drawLogs = () => {
      const m = document.getElementById('al-mod').value;
      const u = document.getElementById('al-usr').value;
      const d = document.getElementById('al-from').value;
      const q = document.getElementById('al-q').value.toLowerCase();
      filtered = logs.filter(l => (!m || l.module === m) && (!u || l.employeeName === u) && (!d || (l.timestamp || '').slice(0, 10) >= d) && (!q || `${l.action} ${l.details}`.toLowerCase().includes(q))).slice().reverse();
      document.getElementById('al-list').innerHTML = !filtered.length
        ? `<p class="p-6 text-center text-slate-400">No matching activity logs.</p>`
        : filtered.map(l => `
            <div class="p-2.5 flex justify-between gap-3 hover:bg-slate-50">
              <div><span class="badge bg-blue-50 text-blue-700 mr-1">${l.module}</span><span class="badge bg-slate-100 text-slate-700 mr-1.5">${l.action}</span><strong>${l.employeeName}</strong>: ${l.details}</div>
              <span class="text-slate-400 font-mono whitespace-nowrap">${(l.timestamp || '').replace('T', ' ').slice(0, 16)}</span>
            </div>`).join('');
    };
    ['al-mod', 'al-usr', 'al-from', 'al-q'].forEach(id => document.getElementById(id).oninput = drawLogs);
    document.getElementById('btn-exp-al').onclick = () => ExcelTool.exportJSON(filtered, `Activity_Log_${Utils.today()}.xlsx`, 'ActivityLog');
    drawLogs();
  }

  // 13. BACKUP & CURRENCIES
  else if (initialTab === 'backup') {
    panel.innerHTML = `
      <div class="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div class="card p-5 space-y-3">
          <div class="flex justify-between items-center"><h3 class="font-bold">Currencies &amp; Exchange Rates</h3><button id="btn-add-cur" class="btn-secondary text-xs">+ Add Currency</button></div>
          <div class="divide-y text-sm">
            ${(s.currencies || []).map((c, idx) => `
              <div class="py-2 flex justify-between items-center">
                <span><strong>${c.code}</strong> (${c.symbol}) — 1 ${c.code} = ${c.rate} ${s.baseCurrency}</span>
                ${c.code !== 'MMK' ? `<button data-rm-cur="${idx}" class="text-rose-500 text-xs">Delete</button>` : ''}
              </div>`).join('')}
          </div>
        </div>
        <div class="card p-5 space-y-3">
          <h3 class="font-bold">Database Backup, Restore &amp; Cache</h3>
          <p class="text-xs text-slate-500">Full v1.2 JSON snapshot (26 collections including FIFO layers &amp; Consignments).</p>
          <div class="flex flex-wrap gap-2">
            <button id="btn-bk-exp" class="btn-primary text-xs"><i class="fa-solid fa-cloud-arrow-down"></i> Download Backup</button>
            <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-cloud-arrow-up text-blue-600"></i> Restore JSON<input type="file" id="inp-bk-res" accept=".json" class="hidden"></label>
            <button id="btn-clr-cache" class="btn-secondary text-xs text-amber-700"><i class="fa-solid fa-broom"></i> Clear Local Cache</button>
          </div>
        </div>
      </div>
    `;
    document.getElementById('btn-bk-exp').onclick = () => BackupTool.exportAllJSON();
    document.getElementById('inp-bk-res').onchange = (e) => BackupTool.importAllJSON(e.target.files[0], () => window.location.reload());
    document.getElementById('btn-clr-cache').onclick = () => { DB.clearCache(); Utils.toast('Cache cleared — next view fetches fresh data'); };
    document.getElementById('btn-add-cur').onclick = () => {
      Utils.openModal('Add Currency', `
        <form id="f-cur" class="space-y-3">
          <input id="c-code" class="input-field" placeholder="Code (e.g. SGD)" required>
          <input id="c-sym" class="input-field" placeholder="Symbol (e.g. S$)" required>
          <input id="c-rate" type="number" class="input-field" placeholder="Rate to Base MMK" required>
          <button class="btn-primary w-full justify-center">Save</button>
        </form>`, 'md');
      document.getElementById('f-cur').onsubmit = async (e) => {
        e.preventDefault();
        s.currencies = s.currencies || [];
        s.currencies.push({ code: document.getElementById('c-code').value.toUpperCase(), symbol: document.getElementById('c-sym').value, rate: Number(document.getElementById('c-rate').value) });
        await DB.save('settings', s); Utils.closeModal(); window.ERP.reloadHeader(); renderSettings(container, 'backup');
      };
    };
    panel.querySelectorAll('[data-rm-cur]').forEach(b => b.onclick = async () => {
      s.currencies.splice(Number(b.dataset.rmCur), 1);
      await DB.save('settings', s); window.ERP.reloadHeader(); renderSettings(container, 'backup');
    });
  }

  Utils.enableTableSort(panel);
}

function renderSimpleCrud(panel, { title, col, list, tab, container, columns, rowFn, fields }) {
  panel.innerHTML = `
    <div class="flex flex-wrap gap-2 justify-between items-center mb-3">
      <h3 class="font-bold text-sm">${title}</h3>
      <div class="flex gap-2">
        <button id="sc-add" class="btn-primary text-xs"><i class="fa-solid fa-plus"></i> Add</button>
        <button id="sc-exp" class="btn-secondary text-xs"><i class="fa-solid fa-file-excel text-emerald-600"></i> Export</button>
        <label class="btn-secondary text-xs cursor-pointer"><i class="fa-solid fa-file-import text-blue-600"></i> Import<input type="file" id="sc-imp" accept=".xlsx,.csv" class="hidden"></label>
      </div>
    </div>
    <div class="card overflow-x-auto">
      <table class="w-full text-xs text-left">
        <thead class="bg-slate-50 border-b text-slate-600"><tr>${columns.map(c => `<th class="p-3">${c}</th>`).join('')}<th class="p-3 text-right">Actions</th></tr></thead>
        <tbody class="divide-y">
          ${list.map(x => `<tr class="hover:bg-slate-50">${rowFn(x)}<td class="p-3 text-right space-x-2 whitespace-nowrap"><button data-sc-ed="${x.id}" class="text-blue-600 font-semibold">Edit</button><button data-sc-dl="${x.id}" class="text-rose-600">Delete</button></td></tr>`).join('')}
        </tbody>
      </table>
    </div>`;

  const openForm = (existing = null) => {
    Utils.openModal(existing ? `Edit ${title}` : `Add ${title}`, `
      <form id="sc-form" class="space-y-3">
        ${fields.map(f => `
          <div><label class="text-xs font-semibold">${f.label}</label>
            ${f.type === 'textarea'
              ? `<textarea id="scf-${f.id}" rows="3" class="input-field" ${f.req ? 'required' : ''}>${existing ? (existing[f.id] ?? '') : (f.def ?? '')}</textarea>`
              : `<input id="scf-${f.id}" type="${f.type || 'text'}" class="input-field" value="${existing ? (existing[f.id] ?? '') : (f.def ?? '')}" ${f.req ? 'required' : ''}>`}
          </div>`).join('')}
        <button type="submit" class="btn-primary w-full justify-center">Save</button>
      </form>`, 'md');
    document.getElementById('sc-form').onsubmit = async (e) => {
      e.preventDefault();
      const obj = { ...(existing || { active: true }) };
      fields.forEach(f => {
        const v = document.getElementById(`scf-${f.id}`).value;
        obj[f.id] = f.type === 'number' ? Number(v) : v.trim();
      });
      if (col === 'promotions' && obj.code) obj.code = obj.code.toUpperCase();
      await DB.save(col, obj);
      await Audit.log('SETUP_SAVED', 'settings', `Saved ${col}: ${obj.name || obj.code}`);
      Utils.closeModal(); renderSettings(container, tab);
    };
  };

  document.getElementById('sc-add').onclick = () => openForm();
  document.getElementById('sc-exp').onclick = () => ExcelTool.exportJSON(list, `${col}.xlsx`, col);
  document.getElementById('sc-imp').onchange = (e) => ExcelTool.importFile(e.target.files[0], async (rows) => {
    for (const r of rows) await DB.save(col, { active: true, ...r });
    renderSettings(container, tab);
  });
  panel.querySelectorAll('[data-sc-ed]').forEach(b => b.onclick = () => openForm(list.find(x => x.id === b.dataset.scEd)));
  panel.querySelectorAll('[data-sc-dl]').forEach(b => b.onclick = async () => { if (confirm('Delete this record?')) { await DB.remove(col, b.dataset.scDl); renderSettings(container, tab); } });
}
