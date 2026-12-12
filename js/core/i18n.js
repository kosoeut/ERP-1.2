// js/core/i18n.js
const translations = {
  en: {
    cat_overview: "Overview & BI", cat_sales: "Sales & Delivery", cat_purchase: "Purchasing",
    cat_inventory: "Inventory & BOM", cat_consignment: "Consignment", cat_accounts: "Accounts & Finance",
    cat_settings: "Settings & Admin",
    dashboard: "Interactive BI Dashboard", reports: "Report Center (16+)",
    sales: "Sales Orders", quotations: "Quotations", deliveries: "Delivery & Waybill",
    sales_returns: "Sales Returns", customers: "Customers",
    purchases: "Purchase Orders", purchase_returns: "Purchase Returns", suppliers: "Suppliers",
    products: "Products Setup", inventory: "FIFO & Stock List", transfers: "Stock Transfer",
    adjustments: "Stock Adjustment", bom: "BOM Recipes & List",
    consignment_in: "Consignment In (Vendor)", consignment_out: "Consignment Out (Dealer)",
    accounts: "A/R, A/P & Payments", expenses: "Operating Expenses",
    set_company: "Company & Logo", set_users: "Users, Login & Rights", set_categories: "3-Layer Categories",
    set_exp_cats: "Expense Categories", set_payments: "Payment Methods", set_tax: "Tax Tiers",
    set_terms: "Payment Terms", set_tiers: "Price Tiers", set_promotions: "Promotions",
    set_warehouses: "Locations / Warehouses", set_print: "Print & Layout",
    set_activity: "Activity Log", set_backup: "Backup & Currencies",
    save: "Save", cancel: "Cancel", edit: "Edit", delete: "Delete", print: "Print",
    export_excel: "Export Excel", import_excel: "Import Excel"
  },
  my: {
    cat_overview: "BI နှင့် အစီရင်ခံစာ", cat_sales: "အရောင်းနှင့် ပို့ဆောင်ရေး", cat_purchase: "အဝယ်စီမံခန့်ခွဲမှု",
    cat_inventory: "ကုန်လက်ကျန်နှင့် BOM", cat_consignment: "Consignment စနစ်", cat_accounts: "ငွေစာရင်းနှင့် ဘဏ္ဍာရေး",
    cat_settings: "စနစ်ဆက်တင်များ",
    dashboard: "BI Dashboard", reports: "အစီရင်ခံစာစင်တာ (၁၆+)",
    sales: "အရောင်းအော်ဒါ (SO)", quotations: "ဈေးနှုန်းကမ်းလှမ်းလွှာ", deliveries: "ပို့ဆောင်ရေးနှင့် Waybill",
    sales_returns: "အရောင်းပြန်သွင်း", customers: "ဖောက်သည်များ",
    purchases: "အဝယ်အော်ဒါ (PO)", purchase_returns: "အဝယ်ပြန်ပို့", suppliers: "ကုန်ပေးသွင်းသူများ",
    products: "ကုန်ပစ္စည်း Setup", inventory: "FIFO နှင့် လက်ကျန်စာရင်း", transfers: "ဂိုဒေါင်ပြောင်းရွှေ့",
    adjustments: "လက်ကျန်ညှိနှိုင်း", bom: "BOM စာရင်း",
    consignment_in: "Consignment အဝယ် (Vendor)", consignment_out: "Consignment အရောင်း (Dealer)",
    accounts: "ငွေစာရင်း (A/R & A/P)", expenses: "အသုံးစရိတ်များ",
    set_company: "ကုမ္ပဏီနှင့် Logo", set_users: "ဝန်ထမ်း၊ Login နှင့် Rights", set_categories: "ကုန်အုပ်စု (၃ ဆင့်)",
    set_exp_cats: "အသုံးစရိတ် အုပ်စုများ", set_payments: "ငွေပေးချေနည်းလမ်း", set_tax: "အခွန်နှုန်းထား (Tax)",
    set_terms: "ငွေချေစည်းကမ်း", set_tiers: "ဈေးနှုန်းအဆင့် (Tiers)", set_promotions: "ပရိုမိုးရှင်းများ",
    set_warehouses: "ဂိုဒေါင်/ဆိုင်ခွဲများ", set_print: "ပရင့်ပုံစံ ဆက်တင်",
    set_activity: "လုပ်ဆောင်ချက်မှတ်တမ်း", set_backup: "Backup နှင့် ငွေကြေး",
    save: "သိမ်းမည်", cancel: "ပယ်ဖျက်မည်", edit: "ပြင်မည်", delete: "ဖျက်မည်", print: "ပရင့်ထုတ်မည်",
    export_excel: "Excel ထုတ်မည်", import_excel: "Excel သွင်းမည်"
  }
};

export const i18n = {
  lang: localStorage.getItem('erp_lang') || 'my',
  t(key) { return translations[this.lang]?.[key] || translations.en[key] || key; },
  toggle() {
    this.lang = this.lang === 'en' ? 'my' : 'en';
    localStorage.setItem('erp_lang', this.lang);
    return this.lang;
  }
};