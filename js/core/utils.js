export const Utils = {
  activeCurrency: { code: 'MMK', symbol: 'Ks', rate: 1 },

  formatMoney(amountInBase) {
    const val = (Number(amountInBase) || 0) / (this.activeCurrency.rate || 1);
    const formatted = val.toLocaleString('en-US', {
      minimumFractionDigits: this.activeCurrency.code === 'MMK' ? 0 : 2,
      maximumFractionDigits: this.activeCurrency.code === 'MMK' ? 0 : 2
    });
    return this.activeCurrency.code === 'MMK'
      ? `${formatted} ${this.activeCurrency.symbol}`
      : `${this.activeCurrency.symbol}${formatted}`;
  },

  today() { return new Date().toISOString().split('T')[0]; },

  addDays(dateStr, days) {
    const d = new Date(dateStr || this.today());
    d.setDate(d.getDate() + (Number(days) || 0));
    return d.toISOString().split('T')[0];
  },

  genDocNo(prefix) {
    const d = new Date();
    const stamp = `${d.getFullYear().toString().slice(-2)}${String(d.getMonth()+1).padStart(2,'0')}${String(d.getDate()).padStart(2,'0')}`;
    return `${prefix}-${stamp}-${Math.floor(1000 + Math.random() * 9000)}`;
  },

  nl2br(str = '') {
    return String(str || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/\n/g, '<br/>');
  },

  // Universal Table Column Sorting for EVERY List in the App (#12)
  enableTableSort(root = document) {
    root.querySelectorAll('table').forEach(table => {
      if (table.dataset.sortReady === '1') return;
      const thead = table.querySelector('thead');
      const tbody = table.querySelector('tbody');
      if (!thead || !tbody) return;
      table.dataset.sortReady = '1';

      thead.querySelectorAll('th').forEach((th, colIdx) => {
        const txt = th.textContent.trim().toLowerCase();
        if (!txt || txt === 'actions' || txt === 'action' || txt === 'print') return;
        th.classList.add('sortable-th');
        if (!th.querySelector('.sort-ind')) {
          th.insertAdjacentHTML('beforeend', `<span class="sort-ind"><i class="fa-solid fa-sort"></i></span>`);
        }

        th.onclick = () => {
          const isAsc = !th.classList.contains('sort-asc');
          thead.querySelectorAll('th').forEach(h => {
            h.classList.remove('sort-asc', 'sort-desc');
            const ic = h.querySelector('.sort-ind i');
            if (ic) ic.className = 'fa-solid fa-sort';
          });
          th.classList.add(isAsc ? 'sort-asc' : 'sort-desc');
          const icon = th.querySelector('.sort-ind i');
          if (icon) icon.className = isAsc ? 'fa-solid fa-sort-up' : 'fa-solid fa-sort-down';

          const rows = [...tbody.querySelectorAll('tr')].filter(r => r.children.length > 1);
          const parseVal = (cell) => {
            const raw = (cell?.dataset.sort || cell?.textContent || '').trim();
            const num = raw.replace(/[^0-9.\-]/g, '');
            if (num !== '' && !isNaN(Number(num)) && /^[\s$฿+\-(]*[\d,]+(\.\d+)?[\s%Ks)]*$/i.test(raw)) {
              return Number(num);
            }
            return raw.toLowerCase();
          };

          rows.sort((a, b) => {
            const va = parseVal(a.children[colIdx]);
            const vb = parseVal(b.children[colIdx]);
            if (typeof va === 'number' && typeof vb === 'number') return isAsc ? va - vb : vb - va;
            return isAsc ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
          });
          rows.forEach(r => tbody.appendChild(r));
        };
      });
    });
  },

  // Discount Calculator Helper (% or Fixed Amount) (#7)
  calcDiscount(baseAmount, value, type = 'amt') {
    const base = Math.max(0, Number(baseAmount) || 0);
    const val = Math.max(0, Number(value) || 0);
    if (type === 'pct') return Math.min(base, base * (Math.min(100, val) / 100));
    return Math.min(base, val);
  },

  compressImage(file, maxWidth = 420, quality = 0.78) {
    return new Promise((resolve, reject) => {
      if (!file) return resolve('');
      const reader = new FileReader();
      reader.onload = (e) => {
        const img = new Image();
        img.onload = () => {
          const scale = Math.min(1, maxWidth / img.width);
          const canvas = document.createElement('canvas');
          canvas.width = Math.round(img.width * scale);
          canvas.height = Math.round(img.height * scale);
          canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
          resolve(canvas.toDataURL(file.type === 'image/png' ? 'image/png' : 'image/jpeg', quality));
        };
        img.onerror = reject;
        img.src = e.target.result;
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  },

  applyBrandIdentity(settings) {
    if (!settings) return;
    const brand = { companyName: settings.companyName || 'SmartBiz ERP', logoUrl: settings.logoUrl || '' };
    localStorage.setItem('erp_brand_cache', JSON.stringify(brand));

    ['auth-company-name', 'sidebar-company-name', 'mobile-drawer-title'].forEach(id => {
      const el = document.getElementById(id);
      if (el) el.textContent = brand.companyName;
    });

    const authLogo = document.getElementById('auth-logo-wrap');
    const sideLogo = document.getElementById('sidebar-logo-wrap');
    const mobLogo = document.getElementById('mobile-header-logo');

    if (brand.logoUrl) {
      if (authLogo) authLogo.innerHTML = `<img src="${brand.logoUrl}" alt="Logo" class="brand-logo-login mx-auto" />`;
      if (sideLogo) {
        sideLogo.className = 'w-10 h-10 rounded-xl bg-white flex items-center justify-center shrink-0 overflow-hidden p-0.5 shadow';
        sideLogo.innerHTML = `<img src="${brand.logoUrl}" alt="Logo" class="brand-logo-sidebar" />`;
      }
      if (mobLogo) {
        mobLogo.classList.remove('hidden'); mobLogo.classList.add('flex');
        mobLogo.innerHTML = `<img src="${brand.logoUrl}" alt="Logo" class="w-full h-full object-contain" />`;
      }
    }
  },

  loadCachedBrand() {
    try {
      const cached = JSON.parse(localStorage.getItem('erp_brand_cache') || 'null');
      if (cached) this.applyBrandIdentity(cached);
    } catch (_) {}
  },

  // Modernized Professional Document Print Engine (#16)
  printDocument({ title, docNo, date, dueDate, statusBadge = '', partyTitle, partyName, partyMeta = '', bodyHTML, totalsHTML = '', settings = {}, forceA4 = false }) {
    const pc = settings.printConfig || {};
    const layout = forceA4 ? 'a4_modern' : (pc.layout || 'a4_modern');
    const accent = pc.accentColor || '#1e40af';
    const fontSize = pc.fontSize || 12;
    const logoH = pc.logoHeight || 56;
    const area = document.getElementById('print-area');

    if (layout === 'thermal') {
      area.innerHTML = `
        <div class="print-thermal">
          <div style="text-align:center;margin-bottom:8px;">
            ${pc.showLogo !== false && settings.logoUrl ? `<img src="${settings.logoUrl}" style="max-height:42px;margin:0 auto 4px;object-fit:contain;">` : ''}
            <div style="font-weight:800;font-size:14px;">${settings.companyName || 'SmartBiz ERP'}</div>
            <div>${this.nl2br(settings.address)}</div>
            <div>Tel: ${settings.phone || ''}</div>
          </div>
          <div style="border-top:1px dashed #000;border-bottom:1px dashed #000;padding:4px 0;margin-bottom:6px;">
            <div><strong>${title}:</strong> ${docNo}</div>
            <div><strong>Date:</strong> ${date}</div>
            <div><strong>${partyTitle}:</strong> ${partyName}</div>
          </div>
          ${bodyHTML}
          <div style="margin-top:8px;text-align:right;">${totalsHTML}</div>
          <p style="text-align:center;margin-top:10px;font-size:10px;">${pc.footerNote || ''}</p>
        </div>`;
    } else {
      area.innerHTML = `
        <div class="print-a4" style="font-size:${fontSize}px;">
          <!-- Top Accent Bar -->
          <div style="height:6px;background:${accent};border-radius:3px;margin-bottom:14px;"></div>

          <div style="display:flex;justify-content:space-between;align-items:flex-start;margin-bottom:16px;gap:16px;">
            <div style="display:flex;gap:14px;align-items:center;">
              ${pc.showLogo !== false && settings.logoUrl ? `<img src="${settings.logoUrl}" class="print-logo" style="max-height:${logoH}px;">` : ''}
              <div>
                <h1 style="font-size:21px;font-weight:800;color:#0f172a;margin:0;letter-spacing:-0.02em;">${settings.companyName || 'SmartBiz ERP'}</h1>
                <p style="font-size:11px;color:#475569;margin:3px 0;line-height:1.4;">${this.nl2br(settings.address)}</p>
                <p style="font-size:11px;color:#475569;margin:0;">Tel: ${settings.phone || '-'} ${settings.email ? '• ' + settings.email : ''}</p>
                ${pc.showTaxId && settings.taxId ? `<p style="font-size:10.5px;color:#334155;margin:2px 0;"><strong>Tax ID:</strong> ${settings.taxId}</p>` : ''}
              </div>
            </div>
            <div style="text-align:right;min-width:190px;">
              <div style="font-size:20px;font-weight:800;color:${accent};text-transform:uppercase;letter-spacing:0.04em;">${title}</div>
              <div style="font-size:13px;font-weight:700;color:#0f172a;margin-top:2px;">#${docNo}</div>
              ${statusBadge ? `<div style="display:inline-block;margin-top:4px;padding:2px 8px;border-radius:99px;background:#e2e8f0;font-size:10px;font-weight:700;">${statusBadge}</div>` : ''}
            </div>
          </div>

          <!-- Two-Column Metadata Box -->
          <div style="display:grid;grid-template-columns:1.5fr 1fr;gap:12px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:12px 14px;margin-bottom:14px;">
            <div>
              <div style="font-size:10px;font-weight:700;text-transform:uppercase;color:#64748b;letter-spacing:0.05em;">${partyTitle}</div>
              <div style="font-size:14px;font-weight:800;color:#0f172a;margin-top:2px;">${partyName}</div>
              ${partyMeta ? `<div style="font-size:11px;color:#475569;margin-top:3px;line-height:1.45;">${partyMeta}</div>` : ''}
            </div>
            <div style="text-align:right;font-size:11.5px;display:flex;flex-direction:column;justify-content:center;gap:3px;">
              <div><span style="color:#64748b;">Issue Date:</span> <strong>${date}</strong></div>
              ${dueDate ? `<div><span style="color:#64748b;">Due / Valid Date:</span> <strong>${dueDate}</strong></div>` : ''}
              <div><span style="color:#64748b;">Currency:</span> <strong>${this.activeCurrency.code}</strong></div>
            </div>
          </div>

          ${bodyHTML}

          <!-- Notes, Bank Info & Totals -->
          <div style="display:flex;justify-content:space-between;align-items:flex-start;margin-top:16px;gap:20px;page-break-inside:avoid;">
            <div style="flex:1;font-size:10.5px;color:#475569;line-height:1.5;">
              ${pc.showBankInfo && settings.bankInfo ? `<div style="margin-bottom:8px;padding:8px 10px;background:#f8fafc;border-left:3px solid ${accent};"><strong>Payment / Bank Details:</strong><br/>${this.nl2br(settings.bankInfo)}</div>` : ''}
              ${pc.termsText ? `<div><strong>Terms &amp; Conditions:</strong><br/>${this.nl2br(pc.termsText)}</div>` : ''}
            </div>
            ${totalsHTML ? `<div style="min-width:250px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:10px 14px;text-align:right;font-size:12px;line-height:1.65;">${totalsHTML}</div>` : ''}
          </div>

          ${pc.showSignatures !== false ? `
            <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:28px;margin-top:38px;text-align:center;font-size:11px;page-break-inside:avoid;">
              <div><div style="border-top:1px solid #334155;padding-top:6px;font-weight:600;">Prepared By</div><div style="color:#64748b;font-size:10px;">${window.ERP?.currentEmployee?.name || ''}</div></div>
              <div><div style="border-top:1px solid #334155;padding-top:6px;font-weight:600;">Authorized Signature</div><div style="color:#64748b;font-size:10px;">Date: ____ / ____ / ______</div></div>
              <div><div style="border-top:1px solid #334155;padding-top:6px;font-weight:600;">Customer / Receiver Sign</div><div style="color:#64748b;font-size:10px;">Name &amp; Stamp</div></div>
            </div>` : ''}

          <div style="text-align:center;margin-top:18px;padding-top:8px;border-top:1px solid #e2e8f0;font-size:10px;color:#64748b;">
            ${pc.footerNote || ''}
          </div>
        </div>`;
    }
    setTimeout(() => window.print(), 160);
  },

  // DHL-Style Scannable Barcode Waybill Printer (#18)
  printDHLWaybill(d, settings = {}) {
    if (!d) return;
    const area = document.getElementById('print-area');
    const code = d.trackingNo || d.deliveryNo;
    const totalPieces = (d.items || []).reduce((s, i) => s + Number(i.qty || 0), 0) || Number(d.pieces || 1);

    area.innerHTML = `
      <div class="dhl-waybill">
        <div class="dhl-header">
          <div style="display:flex;align-items:center;gap:10px;">
            ${settings.logoUrl ? `<img src="${settings.logoUrl}" style="max-height:38px;background:#fff;padding:2px 5px;border-radius:4px;">` : ''}
            <div>
              <div style="font-size:18px;font-weight:900;letter-spacing:0.04em;color:#d40511;">EXPRESS WAYBILL</div>
              <div style="font-size:10px;font-weight:700;">${settings.companyName || 'SmartBiz Logistics'}</div>
            </div>
          </div>
          <div style="text-align:right;">
            <div style="font-size:13px;font-weight:900;">${d.method || 'EXPRESS'}</div>
            <div style="font-size:10px;font-weight:700;">DATE: ${d.date} | STATUS: ${(d.status || '').toUpperCase()}</div>
          </div>
        </div>

        <!-- Scannable CODE128 Barcode Band -->
        <div class="dhl-barcode-band">
          <div style="font-size:10px;font-weight:700;letter-spacing:0.1em;color:#475569;margin-bottom:2px;">WAYBILL / TRACKING NUMBER (SCAN TO VERIFY)</div>
          <svg id="dhl-bc-svg"></svg>
          <div style="font-size:11px;font-weight:800;margin-top:2px;">DO: ${d.deliveryNo} ${d.refDocNo ? ' | REF INV: ' + d.refDocNo : ''}</div>
        </div>

        <!-- Shipper & Consignee Split -->
        <div class="dhl-grid-2">
          <div class="dhl-cell">
            <div style="font-size:9.5px;font-weight:800;background:#0f172a;color:#fff;display:inline-block;padding:1px 6px;margin-bottom:4px;">1. FROM (SHIPPER)</div>
            <div style="font-weight:800;font-size:12.5px;">${settings.companyName || 'SmartBiz ERP'}</div>
            <div style="margin-top:2px;">${this.nl2br(settings.address)}</div>
            <div style="margin-top:3px;font-weight:600;">Tel: ${settings.phone || '-'}</div>
          </div>
          <div class="dhl-cell">
            <div style="font-size:9.5px;font-weight:800;background:#d40511;color:#fff;display:inline-block;padding:1px 6px;margin-bottom:4px;">2. TO (CONSIGNEE / RECEIVER)</div>
            <div style="font-weight:800;font-size:13px;">${d.customerName}</div>
            <div style="margin-top:2px;">${this.nl2br(d.address || 'Showroom Pickup')}</div>
            <div style="margin-top:3px;font-weight:700;">Tel: ${d.customerPhone || '-'}</div>
          </div>
        </div>

        <!-- Shipment Specs Grid -->
        <div style="display:grid;grid-template-columns:1fr 1fr 1fr 1fr;border-bottom:1.5px solid #0f172a;text-align:center;">
          <div class="dhl-cell"><div style="font-size:9px;color:#64748b;font-weight:700;">PIECES</div><div style="font-size:14px;font-weight:800;">${totalPieces}</div></div>
          <div class="dhl-cell"><div style="font-size:9px;color:#64748b;font-weight:700;">WEIGHT</div><div style="font-size:14px;font-weight:800;">${d.weightKg || '-'} kg</div></div>
          <div class="dhl-cell"><div style="font-size:9px;color:#64748b;font-weight:700;">DRIVER / COURIER</div><div style="font-size:11px;font-weight:700;">${d.driverName || 'Assigned'}</div></div>
          <div class="dhl-cell"><div style="font-size:9px;color:#64748b;font-weight:700;">COD / FEE</div><div style="font-size:13px;font-weight:800;color:#d40511;">${this.formatMoney(d.codAmount || d.deliveryFee || 0)}</div></div>
        </div>

        <!-- Manifest Items -->
        <table class="dhl-table">
          <thead><tr><th>#</th><th>Item Description</th><th>Pickup Location</th><th style="text-align:right;">Qty</th></tr></thead>
          <tbody>
            ${(d.items || []).length ? d.items.map((i, idx) => `<tr><td>${idx + 1}</td><td><strong>${i.name}</strong></td><td>${i.warehouseName || '-'}</td><td style="text-align:right;font-weight:700;">${i.qty}</td></tr>`).join('') : '<tr><td colspan="4">Shipment contents per reference invoice</td></tr>'}
          </tbody>
        </table>

        <!-- Proof of Delivery (E-Signature + Receiver) -->
        <div class="dhl-grid-2" style="border-bottom:none;">
          <div class="dhl-cell">
            <div style="font-size:9.5px;font-weight:800;color:#475569;">DISPATCH NOTES / INSTRUCTIONS</div>
            <div style="margin-top:4px;min-height:48px;">${this.nl2br(d.notes || 'Handle with care. Verify pieces upon receipt.')}</div>
          </div>
          <div class="dhl-cell">
            <div style="font-size:9.5px;font-weight:800;color:#475569;">PROOF OF DELIVERY (CUSTOMER E-SIGNATURE)</div>
            <div style="min-height:54px;display:flex;align-items:center;justify-content:center;margin:4px 0;">
              ${d.signatureData ? `<img src="${d.signatureData}" style="max-height:54px;max-width:200px;object-fit:contain;">` : '<span style="color:#94a3b8;font-style:italic;">Sign here upon delivery</span>'}
            </div>
            <div style="border-top:1px solid #334155;padding-top:3px;display:flex;justify-content:space-between;font-size:10px;">
              <span>Receiver: <strong>${d.receiverName || '________________'}</strong></span>
              <span>Time: ${d.deliveredAt || '____/____'}</span>
            </div>
          </div>
        </div>
      </div>
    `;

    if (window.JsBarcode) {
      try {
        JsBarcode('#dhl-bc-svg', code, { format: 'CODE128', width: 2, height: 56, fontSize: 13, margin: 2 });
      } catch (_) {}
    }
    setTimeout(() => window.print(), 180);
  },

  toast(message, type = 'success') {
    const container = document.getElementById('toast-container');
    const colors = { success: 'bg-emerald-600 text-white', error: 'bg-rose-600 text-white', info: 'bg-blue-600 text-white', warning: 'bg-amber-500 text-white' };
    const el = document.createElement('div');
    el.className = `${colors[type] || colors.info} px-4 py-2.5 rounded-xl shadow-lg text-xs md:text-sm font-semibold transition-opacity`;
    el.textContent = message;
    container.appendChild(el);
    setTimeout(() => { el.style.opacity = '0'; setTimeout(() => el.remove(), 300); }, 3200);
  },

  openModal(title, htmlContent, size = 'lg') {
    const box = document.getElementById('app-modal-box');
    const widths = { md: 'max-w-xl', lg: 'max-w-4xl', xl: 'max-w-6xl' };
    box.className = `bg-white rounded-2xl shadow-2xl w-full ${widths[size] || widths.lg} max-h-[93vh] flex flex-col overflow-hidden border border-slate-200 transition-all`;
    document.getElementById('modal-title').textContent = title;
    document.getElementById('modal-body').innerHTML = htmlContent;
    const modal = document.getElementById('app-modal');
    modal.classList.remove('hidden');
    modal.classList.add('flex');
  },

  closeModal() {
    const modal = document.getElementById('app-modal');
    modal.classList.add('hidden');
    modal.classList.remove('flex');
  }
};