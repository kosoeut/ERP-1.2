// 11. DETAILED PRINT, LAYOUT & BARCODE STICKER SIZE/GAP SETUP (#5)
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

        <!-- Barcode Sticker Size & Gap Setup (#5) -->
        <form id="f-bc-cfg" class="card p-5 space-y-3.5 h-fit">
          <div class="border-b pb-2">
            <h3 class="font-bold text-sm"><i class="fa-solid fa-barcode text-blue-600 mr-1"></i> Barcode Sticker Size &amp; Gap Setup</h3>
            <p class="text-[11px] text-slate-400">Configure exact dimensions (mm) for Thermal Roll (1-2 cols) or A4 Label Sheets (3-4 cols)</p>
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
