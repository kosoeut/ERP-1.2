import { Utils } from './utils.js';

export const BarcodeTool = {
  generateCode(prefix = '885') {
    const rand = Math.floor(100000000 + Math.random() * 900000000);
    return `${prefix}${rand}`;
  },

  printLabels(product, qty = 1, companyName = 'SmartBiz ERP', showPrice = true) {
    if (!window.JsBarcode) {
      return Utils.toast('JsBarcode library not loaded', 'error');
    }
    const code = product.barcode || product.sku;
    const count = Math.max(1, Math.min(100, Number(qty) || 1));
    const area = document.getElementById('print-area');

    let cardsHTML = '';
    for (let i = 0; i < count; i++) {
      cardsHTML += `
        <div class="label-card">
          <div style="font-size:9px; font-weight:700; text-transform:uppercase;">${companyName}</div>
          <div style="font-size:11px; font-weight:600; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${product.name}</div>
          <svg class="bc-svg" jsbarcode-value="${code}" jsbarcode-format="CODE128" jsbarcode-width="1.4" jsbarcode-height="36" jsbarcode-fontsize="10" jsbarcode-margin="2"></svg>
          <div style="display:flex; justify-content:space-between; font-size:10px; margin-top:2px;">
            <span>SKU: ${product.sku}</span>
            ${showPrice ? `<strong>${Utils.formatMoney(product.price)}</strong>` : ''}
          </div>
        </div>
      `;
    }

    area.innerHTML = `<div class="print-labels">${cardsHTML}</div>`;
    try {
      JsBarcode('.bc-svg').init();
      setTimeout(() => window.print(), 150);
    } catch (err) {
      Utils.toast('Invalid characters in barcode value', 'error');
    }
  }
};