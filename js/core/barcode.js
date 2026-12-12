import { Utils } from './utils.js';

export const BarcodeTool = {
  generateCode(prefix = '885') {
    const rand = Math.floor(100000000 + Math.random() * 900000000);
    return `${prefix}${rand}`;
  },

  defaultConfig(bc = {}) {
    return {
      labelWidthMm: Number(bc.labelWidthMm) || 50,
      labelHeightMm: Number(bc.labelHeightMm) || 30,
      columns: Math.max(1, Number(bc.columns) || 3),
      gapXMm: Number(bc.gapXMm ?? 4),
      gapYMm: Number(bc.gapYMm ?? 4),
      pageMarginMm: Number(bc.pageMarginMm ?? 5),
      barcodeHeightPx: Number(bc.barcodeHeightPx) || 32,
      fontSizePx: Number(bc.fontSizePx) || 10,
      showCompany: bc.showCompany !== false,
      showPrice: bc.showPrice !== false,
      showSku: bc.showSku !== false
    };
  },

  printLabels(product, qty = 1, companyName = 'SmartBiz ERP', cfgOverrides = {}) {
    if (!window.JsBarcode) return Utils.toast('JsBarcode library not loaded', 'error');
    const cfg = this.defaultConfig(cfgOverrides);
    const code = product.barcode || product.sku;
    const count = Math.max(1, Math.min(200, Number(qty) || 1));
    const area = document.getElementById('print-area');

    let cardsHTML = '';
    for (let i = 0; i < count; i++) {
      cardsHTML += `
        <div class="label-card" style="width:${cfg.labelWidthMm}mm;height:${cfg.labelHeightMm}mm;box-sizing:border-box;padding:2mm;border:0.5px dashed #cbd5e1;display:flex;flex-direction:column;justify-content:center;align-items:center;overflow:hidden;page-break-inside:avoid;break-inside:avoid;">
          ${cfg.showCompany ? `<div style="font-size:${Math.max(7, cfg.fontSizePx - 2)}px;font-weight:700;text-transform:uppercase;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:100%;">${companyName}</div>` : ''}
          <div style="font-size:${cfg.fontSizePx}px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:100%;">${product.name}</div>
          <svg class="bc-svg" style="max-width:96%;height:${cfg.barcodeHeightPx}px;margin:1px auto;display:block;" jsbarcode-value="${code}" jsbarcode-format="CODE128" jsbarcode-width="1.3" jsbarcode-height="${cfg.barcodeHeightPx}" jsbarcode-fontsize="${Math.max(8, cfg.fontSizePx - 1)}" jsbarcode-margin="1"></svg>
          <div style="display:flex;justify-content:space-between;width:100%;font-size:${Math.max(8, cfg.fontSizePx - 1)}px;margin-top:1px;">
            ${cfg.showSku ? `<span>${product.sku}</span>` : '<span></span>'}
            ${cfg.showPrice ? `<strong>${Utils.formatMoney(product.price)}</strong>` : ''}
          </div>
        </div>`;
    }

    area.innerHTML = `
      <div style="display:grid;grid-template-columns:repeat(${cfg.columns}, ${cfg.labelWidthMm}mm);column-gap:${cfg.gapXMm}mm;row-gap:${cfg.gapYMm}mm;padding:${cfg.pageMarginMm}mm;justify-content:start;">
        ${cardsHTML}
      </div>`;

    try {
      JsBarcode('.bc-svg').init();
      setTimeout(() => window.print(), 160);
    } catch (_) {
      Utils.toast('Invalid characters in barcode value', 'error');
    }
  }
};
