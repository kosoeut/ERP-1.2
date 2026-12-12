import { DB } from './db.js';
import { Utils } from './utils.js';

export const FIFO = {
  // Ensure existing product stock has baseline FIFO layers if empty
  async ensureBootstrapped() {
    const [layers, products, warehouses] = await Promise.all([
      DB.getAll('fifoLayers'), DB.getAll('products'), DB.getAll('warehouses')
    ]);
    if (layers.length > 0) return layers;

    const created = [];
    for (const p of products) {
      for (const w of warehouses) {
        const qty = Number(p.stock?.[w.id] || 0);
        if (qty > 0) {
          const layer = await DB.save('fifoLayers', {
            productId: p.id, warehouseId: w.id,
            date: '2026-01-01', createdAt: Date.now() - 100000,
            refNo: 'OPENING', source: 'OPENING',
            origQty: qty, remQty: qty, unitCost: Number(p.cost || 0)
          });
          created.push(layer);
        }
      }
    }
    return created;
  },

  // Add a new FIFO inbound cost layer (Purchase, BOM Production, Opening, Return, Transfer-In)
  async addLayer({ productId, warehouseId, qty, unitCost, date, refNo = '', source = 'PURCHASE' }) {
    const q = Number(qty || 0);
    if (q <= 0 || !productId || !warehouseId) return null;
    return DB.save('fifoLayers', {
      productId, warehouseId,
      date: date || Utils.today(),
      createdAt: Date.now(),
      refNo, source,
      origQty: q, remQty: q,
      unitCost: Number(unitCost || 0)
    });
  },

  // Consume stock oldest-first (FIFO) and return exact COGS + layer breakdown for reversal
  async consume({ productId, warehouseId, qty, fallbackCost = 0 }) {
    await this.ensureBootstrapped();
    const layers = await DB.getAll('fifoLayers');
    const matching = layers
      .filter(l => l.productId === productId && l.warehouseId === warehouseId && Number(l.remQty) > 0)
      .sort((a, b) => (a.date || '').localeCompare(b.date || '') || (Number(a.createdAt || 0) - Number(b.createdAt || 0)));

    let remaining = Number(qty || 0);
    let totalCost = 0;
    const breakdown = [];

    for (const layer of matching) {
      if (remaining <= 0) break;
      const take = Math.min(Number(layer.remQty), remaining);
      layer.remQty = Number(layer.remQty) - take;
      await DB.save('fifoLayers', layer);
      totalCost += take * Number(layer.unitCost || 0);
      breakdown.push({ layerId: layer.id, qty: take, unitCost: Number(layer.unitCost || 0) });
      remaining -= take;
    }

    // Fallback if stock went negative or no layers existed
    if (remaining > 0) {
      totalCost += remaining * Number(fallbackCost || 0);
      breakdown.push({ layerId: null, qty: remaining, unitCost: Number(fallbackCost || 0) });
    }

    const avgUnitCost = qty > 0 ? totalCost / qty : Number(fallbackCost || 0);
    return { totalCost, avgUnitCost, breakdown };
  },

  // Reverse exact FIFO consumption (on Sale Edit/Delete or Transfer Delete)
  async reverseConsumption(breakdown = []) {
    if (!breakdown || !breakdown.length) return;
    const layers = await DB.getAll('fifoLayers');
    for (const b of breakdown) {
      if (!b.layerId) continue;
      const layer = layers.find(l => l.id === b.layerId);
      if (layer) {
        layer.remQty = Number(layer.remQty || 0) + Number(b.qty || 0);
        await DB.save('fifoLayers', layer);
      }
    }
  },

  // Remove inbound layers associated with a deleted PO / Production / Adjustment
  async removeByRef(refNo) {
    if (!refNo) return;
    const layers = await DB.getAll('fifoLayers');
    for (const l of layers.filter(x => x.refNo === refNo)) {
      await DB.remove('fifoLayers', l.id);
    }
  },

  // Transfer FIFO layers from Source WH to Target WH preserving original cost dates
  async transfer({ productId, fromId, toId, qty, refNo, fallbackCost = 0 }) {
    const consumed = await this.consume({ productId, warehouseId: fromId, qty, fallbackCost });
    for (const b of consumed.breakdown) {
      await this.addLayer({
        productId, warehouseId: toId, qty: b.qty, unitCost: b.unitCost,
        date: Utils.today(), refNo, source: 'TRANSFER'
      });
    }
    return consumed;
  },

  // Calculate exact FIFO valuation per product & warehouse
  async getValuationReport() {
    await this.ensureBootstrapped();
    const [layers, products, warehouses] = await Promise.all([
      DB.getAll('fifoLayers'), DB.getAll('products'), DB.getAll('warehouses')
    ]);
    const activeLayers = layers.filter(l => Number(l.remQty) > 0);
    let grandFifoValue = 0;

    const byProduct = products.map(p => {
      const pLayers = activeLayers.filter(l => l.productId === p.id);
      const fifoQty = pLayers.reduce((s, l) => s + Number(l.remQty), 0);
      const fifoVal = pLayers.reduce((s, l) => s + (Number(l.remQty) * Number(l.unitCost)), 0);
      const stockQty = warehouses.reduce((s, w) => s + Number(p.stock?.[w.id] || 0), 0);
      const val = pLayers.length ? fifoVal : stockQty * Number(p.cost || 0);
      const qty = pLayers.length ? fifoQty : stockQty;
      grandFifoValue += val;
      return {
        productId: p.id, sku: p.sku, name: p.name, category: p.category || '',
        qty, fifoAvgCost: qty > 0 ? val / qty : Number(p.cost || 0),
        fifoValue: val, retailValue: qty * Number(p.price || 0),
        layerCount: pLayers.length, layers: pLayers
      };
    });

    const byWarehouse = warehouses.map(w => {
      const wLayers = activeLayers.filter(l => l.warehouseId === w.id);
      const units = wLayers.reduce((s, l) => s + Number(l.remQty), 0);
      const fifoVal = wLayers.reduce((s, l) => s + (Number(l.remQty) * Number(l.unitCost)), 0);
      return { id: w.id, name: w.name, units, fifoValue: fifoVal };
    });

    return { grandFifoValue, byProduct, byWarehouse, activeLayers };
  }
};