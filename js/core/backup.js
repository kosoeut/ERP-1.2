// js/core/backup.js
import { DB } from './db.js';
import { Utils } from './utils.js';
import { Audit } from './audit.js';

const COLLECTIONS = [
  'settings', 'warehouses', 'productCategories', 'expenseCategories',
  'paymentMethods', 'taxTiers', 'paymentTerms', 'customerTiers',
  'products', 'customers', 'suppliers', 'promotions', 'employees',
  'fifoLayers', 'consignments', 'sales', 'purchases', 'quotations',
  'deliveries', 'returns', 'productions', 'transfers', 'adjustments',
  'payments', 'expenses', 'auditLogs'
];

export const BackupTool = {
  async exportAllJSON() {
    const snapshot = { exportedAt: new Date().toISOString(), version: '1.2', data: {} };
    for (const col of COLLECTIONS) snapshot.data[col] = await DB.getAll(col);
    const blob = new Blob([JSON.stringify(snapshot, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `SmartBiz_ERP_v1.2_Backup_${Utils.today()}.json`;
    a.click();
    URL.revokeObjectURL(url);
    await Audit.log('BACKUP_EXPORT', 'settings', 'Exported full v1.2 JSON backup');
    Utils.toast('Full backup downloaded!');
  },

  importAllJSON(file, onComplete) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const parsed = JSON.parse(e.target.result);
        if (!parsed.data) return Utils.toast('Invalid backup file', 'error');
        for (const col of Object.keys(parsed.data)) {
          for (const item of (parsed.data[col] || [])) await DB.save(col, item);
        }
        await Audit.log('BACKUP_RESTORE', 'settings', 'Restored v1.2 database backup');
        Utils.toast('Database restored!');
        if (onComplete) onComplete();
      } catch (_) { Utils.toast('Failed to parse JSON', 'error'); }
    };
    reader.readAsText(file);
  }
};