import * as XLSX from "xlsx";
import { fmtDate, fmtMoney } from "./constants.js";

export function exportOrders(orders, filename = "porachki") {
  const rows = orders.map(o => ({
    "№ Поръчка":       o.id,
    "Клиент":          o.client_name,
    "Телефон":         o.phone,
    "Имейл":           o.email || "",
    "Устройство":      `${o.device_type || ""} ${o.brand || ""} ${o.model || ""}`.trim(),
    "Сериен №":        o.serial_number || "",
    "Проблем":         o.problem || "",
    "Статус":          o.status,
    "Техник":          o.technician || "",
    "Цена (лв.)":      Number(o.price || 0),
    "Аванс (лв.)":     Number(o.deposit || 0),
    "За доплащане":    Number(o.price || 0) - Number(o.deposit || 0),
    "Дата приемане":   fmtDate(o.date_in),
    "Дата издаване":   o.date_out ? fmtDate(o.date_out) : "",
    "Имейл изпратен":  o.email_sent ? "Да" : "Не",
    "Описание":        o.description || "",
    "Бележки":         o.notes || "",
  }));

  const ws = XLSX.utils.json_to_sheet(rows);
  // Column widths
  ws["!cols"] = [
    {wch:14},{wch:20},{wch:14},{wch:24},{wch:24},{wch:14},{wch:20},{wch:14},
    {wch:18},{wch:10},{wch:10},{wch:12},{wch:14},{wch:14},{wch:14},{wch:30},{wch:20}
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Поръчки");
  XLSX.writeFile(wb, `${filename}_${new Date().toISOString().slice(0,10)}.xlsx`);
}

export function exportInventory(inventory) {
  const rows = inventory.map(i => ({
    "ID":                i.id,
    "Наименование":      i.name,
    "Категория":         i.category || "",
    "SKU":               i.sku || "",
    "Наличност (бр.)":   Number(i.quantity || 0),
    "Мин. наличност":    Number(i.min_qty || 0),
    "Статус":            i.quantity <= i.min_qty ? "⚠️ НИСКО" : "✅ ОК",
    "Продажна цена":     Number(i.price || 0),
    "Себестойност":      Number(i.cost || 0),
    "Стойност склад":    Number(i.quantity || 0) * Number(i.price || 0),
    "Доставчик":         i.supplier || "",
    "Локация":           i.location || "",
    "Статус плащане":    i.payment_status || "",
    "Начин плащане":     i.payment_method || "",
    "Бележки":           i.notes || "",
    "Бел. доставчик":    i.supplier_note || "",
    "Марка телефон":     i.phone_brand || "",
    "Модел телефон":     i.phone_model || "",
    "Цвят":              i.phone_color || "",
    "Памет":             i.phone_storage || "",
    "IMEI":              i.phone_imei || (() => { const m = (i.notes || "").match(/IMEI:\s*([^\s,;]+)/i); return (m && m[1] !== "—") ? m[1] : ""; })(),
  }));

  const ws = XLSX.utils.json_to_sheet(rows);
  ws["!cols"] = [
    {wch:36},{wch:28},{wch:14},{wch:12},{wch:14},{wch:14},{wch:10},
    {wch:14},{wch:14},{wch:14},{wch:18},{wch:12},{wch:16},{wch:16},
    {wch:20},{wch:20},{wch:16},{wch:16},{wch:12},{wch:20},
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Склад");
  XLSX.writeFile(wb, `sklad_${new Date().toISOString().slice(0,10)}.xlsx`);
}

export function exportTechReport(technicians, orders) {
  const rows = technicians.map(t => {
    const to = orders.filter(o => o.technician === t.name);
    const issued = to.filter(o => o.status === "Издаден");
    return {
      "Техник":          t.name,
      "Телефон":         t.phone || "",
      "Общо поръчки":    to.length,
      "Издадени":        issued.length,
      "Активни":         to.filter(o => !["Издаден","Отказан"].includes(o.status)).length,
      "Отказани":        to.filter(o => o.status === "Отказан").length,
      "Оборот (лв.)":    issued.reduce((s,o) => s + Number(o.price||0), 0),
      "Среден ремонт":   issued.length ? (issued.reduce((s,o)=>s+Number(o.price||0),0)/issued.length).toFixed(2) : 0,
    };
  });

  const ws = XLSX.utils.json_to_sheet(rows);
  ws["!cols"] = [{wch:22},{wch:14},{wch:14},{wch:10},{wch:10},{wch:10},{wch:14},{wch:14}];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Техници");
  XLSX.writeFile(wb, `tehnici_${new Date().toISOString().slice(0,10)}.xlsx`);
}

export function exportFullReport(orders, inventory, technicians) {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Orders
  const orderRows = orders.map(o => ({
    "№":           o.id,
    "Клиент":      o.client_name,
    "Телефон":     o.phone,
    "Устройство":  `${o.device_type||""} ${o.brand||""} ${o.model||""}`.trim(),
    "Проблем":     o.problem,
    "Техник":      o.technician||"",
    "Статус":      o.status,
    "Цена":        Number(o.price||0),
    "Дата":        fmtDate(o.date_in),
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(orderRows), "Поръчки");

  // Sheet 2: Inventory
  const invRows = inventory.map(i => ({
    "Наименование": i.name,
    "Категория":    i.category||"",
    "Наличност":    Number(i.quantity||0),
    "Мин.":         Number(i.min_qty||0),
    "Цена":         Number(i.price||0),
    "Стойност":     Number(i.quantity||0) * Number(i.price||0),
    "Доставчик":    i.supplier||"",
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(invRows), "Склад");

  // Sheet 3: Tech report
  const techRows = technicians.map(t => {
    const to = orders.filter(o => o.technician === t.name);
    return {
      "Техник":    t.name,
      "Поръчки":   to.length,
      "Издадени":  to.filter(o=>o.status==="Издаден").length,
      "Оборот":    to.filter(o=>o.status==="Издаден").reduce((s,o)=>s+Number(o.price||0),0),
    };
  });
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(techRows), "Техници");

  XLSX.writeFile(wb, `RepairPro_пълен_отчет_${new Date().toISOString().slice(0,10)}.xlsx`);
}

// ── IMPORT от Excel ───────────────────────────────────────────────────────────

// Карта за разпознаване на колони — поддържа различни имена
const COL_MAP_ORDERS = {
  // ID
  "id": "id", "№": "id", "номер": "id", "поръчка": "id", "№ поръчка": "id",
  // Клиент
  "клиент": "client_name", "ime": "client_name", "име": "client_name", "name": "client_name", "client": "client_name",
  // Телефон
  "телефон": "phone", "тел": "phone", "phone": "phone", "gsm": "phone", "мобилен": "phone",
  // Имейл
  "имейл": "email", "email": "email", "е-мейл": "email", "mail": "email",
  // Устройство
  "тип устройство": "device_type", "устройство": "device_type", "тип": "device_type", "device": "device_type",
  // Марка
  "марка": "brand", "brand": "brand", "производител": "brand",
  // Модел
  "модел": "model", "model": "model",
  // Сериен номер
  "сериен №": "serial_number", "сериен": "serial_number", "imei": "serial_number", "s/n": "serial_number",
  // Проблем
  "проблем": "problem", "problem": "problem", "неизправност": "problem", "дефект": "problem",
  // Описание
  "описание": "description", "description": "description", "забележка": "description",
  // Статус
  "статус": "status", "status": "status", "състояние": "status",
  // Техник
  "техник": "technician", "technician": "technician", "служител": "technician",
  // Цена
  "цена": "price", "price": "price", "сума": "price", "цена (лв.)": "price", "стойност": "price",
  // Аванс
  "аванс": "deposit", "deposit": "deposit", "капаро": "deposit",
  // Дати
  "дата приемане": "date_in", "дата": "date_in", "date_in": "date_in", "прието на": "date_in", "дата на приемане": "date_in",
  "дата издаване": "date_out", "date_out": "date_out", "издадено на": "date_out",
  // Бележки
  "бележки": "notes", "notes": "notes", "коментар": "notes",
};

const COL_MAP_INVENTORY = {
  "наименование": "name", "артикул": "name", "name": "name", "naziv": "name", "продукт": "name",
  "категория": "category", "category": "category", "вид": "category",
  "sku": "sku", "код": "sku", "code": "sku",
  "наличност": "quantity", "quantity": "quantity", "бр": "quantity", "бройки": "quantity", "qty": "quantity",
  "наличност (бр)": "quantity", "наличност (бр.)": "quantity",
  "мин. наличност": "min_qty", "минимум": "min_qty", "min": "min_qty", "min_qty": "min_qty", "мин.": "min_qty",
  "цена": "price", "price": "price", "продажна цена": "price",
  "продажна цена (€)": "price", "продажна цена (лв.)": "price",
  "себестойност": "cost", "cost": "cost", "покупна цена": "cost", "себестойност (€)": "cost",
  "доставчик": "supplier", "supplier": "supplier",
  "локация": "location", "location": "location", "място": "location",
  "бележки": "notes", "notes": "notes",
  "бел. доставчик": "supplier_note", "supplier_note": "supplier_note", "бележка доставчик": "supplier_note",
  "статус плащане": "payment_status", "payment_status": "payment_status",
  "начин плащане": "payment_method", "payment_method": "payment_method",
  "марка телефон": "phone_brand", "phone_brand": "phone_brand",
  "модел телефон": "phone_model", "phone_model": "phone_model",
  "цвят": "phone_color", "phone_color": "phone_color", "color": "phone_color",
  "памет": "phone_storage", "phone_storage": "phone_storage", "storage": "phone_storage", "gb": "phone_storage",
  "imei": "phone_imei", "phone_imei": "phone_imei",
};

function normalizeKey(key) {
  return String(key || "").toLowerCase().trim();
}

function parseExcelDate(val) {
  if (!val) return null;
  // Excel serial number
  if (typeof val === "number") {
    const date = new Date((val - 25569) * 86400 * 1000);
    return date.toISOString().split("T")[0];
  }
  // String date — опитай да я парснеш
  const s = String(val).trim();
  if (!s) return null;
  // BG format: 15.06.2024
  const bgMatch = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
  if (bgMatch) return `${bgMatch[3]}-${bgMatch[2].padStart(2,"0")}-${bgMatch[1].padStart(2,"0")}`;
  // ISO: 2024-06-15
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0,10);
  // Try JS Date
  const d = new Date(s);
  if (!isNaN(d)) return d.toISOString().split("T")[0];
  return null;
}

export function parseExcelFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const sheets = wb.SheetNames.map(name => ({
          name,
          rows: XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: "" }),
        }));
        resolve(sheets);
      } catch(err) { reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

export function mapRowsToOrders(rows) {
  return rows.map((row, idx) => {
    const mapped = { parts: [], photos: [] };
    for (const [col, val] of Object.entries(row)) {
      const field = COL_MAP_ORDERS[normalizeKey(col)];
      if (!field) continue;
      if (field === "date_in" || field === "date_out") {
        mapped[field] = parseExcelDate(val) || null;
      } else if (field === "price" || field === "deposit") {
        mapped[field] = parseFloat(String(val).replace(/[^\d.,]/g,"").replace(",",".")) || 0;
      } else {
        mapped[field] = String(val || "").trim();
      }
    }
    // Задай ID ако няма
    if (!mapped.id) mapped.id = "IMP-" + Date.now().toString(36).toUpperCase() + idx;
    // Задай дата ако няма
    if (!mapped.date_in) mapped.date_in = new Date().toISOString().split("T")[0];
    // Задай статус ако няма
    if (!mapped.status) mapped.status = "Приет";
    return mapped;
  }).filter(r => r.client_name || r.phone); // Пропусни празни редове
}

export function mapRowsToInventory(rows) {
  return rows.map((row, idx) => {
    const mapped = {};
    for (const [col, val] of Object.entries(row)) {
      const field = COL_MAP_INVENTORY[normalizeKey(col)];
      if (!field) continue;
      if (["quantity","min_qty","price","cost"].includes(field)) {
        mapped[field] = parseFloat(String(val).replace(/[^\d.,]/g,"").replace(",",".")) || 0;
      } else {
        mapped[field] = String(val || "").trim();
      }
    }
    if (!mapped.name) return null;
    if (!mapped.quantity) mapped.quantity = 0;
    if (!mapped.min_qty) mapped.min_qty = 0;
    if (!mapped.price) mapped.price = 0;
    return mapped;
  }).filter(Boolean);
}

export function exportDailyReport(date, receivedToday, issuedToday, revenue, partsCost, profit) {
  const wb = XLSX.utils.book_new();
  const summary = [
    { "Показател": "Дата",                  "Стойност": date },
    { "Показател": "Приети устройства",      "Стойност": receivedToday.length },
    { "Показател": "Издадени устройства",    "Стойност": issuedToday.length },
    { "Показател": "Приходи (€)",           "Стойност": revenue },
    { "Показател": "Разходи части (€)",     "Стойност": partsCost },
    { "Показател": "Нетна печалба (€)",     "Стойност": profit },
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summary), "Резюме");
  if (issuedToday.length) {
    const rows = issuedToday.map(o => ({
      "№": o.id, "Клиент": o.client_name,
      "Устройство": `${o.device_type||""} ${o.brand||""} ${o.model||""}`.trim(),
      "Техник": o.technician || "", "Цена €": Number(o.price || 0),
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Издадени");
  }
  if (receivedToday.length) {
    const rows = receivedToday.map(o => ({
      "№": o.id, "Клиент": o.client_name, "Телефон": o.phone,
      "Устройство": `${o.device_type||""} ${o.brand||""} ${o.model||""}`.trim(),
      "Проблем": o.problem || "", "Техник": o.technician || "",
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Приети");
  }
  XLSX.writeFile(wb, `Дневен_отчет_${date}.xlsx`);
}
// ── ЕКСПОРТ / ИМПОРТ НА РАЗГЛОБЯВАНЕ ─────────────────────────────────────────
export function exportDismantle(records) {
  // Подготвяме записите така, че да се запишат в Excel без загуба
  const flat = (records || []).map(r => ({
    "Дата":            r.date || "",
    "Марка":           r.brand || "",
    "Модел":           r.model || "",
    "IMEI":            r.imei || "",
    "Цвят":            r.color || "",
    "Памет":           r.storage || "",
    "Цена (€)":       Number(r.purchase_price || 0),
    "Статус":          r.status || "",
    "Части (JSON)":    JSON.stringify(r.parts_status || {}),
    "Доп. части":      (r.custom_parts || []).join("|"),
    "Бележки":         r.notes || "",
    "Снимки (base64)": (r.photos || []).map(p => p.data || p).join(";;"),
  }));

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(flat);
  // Малко ширина за по-добър изглед
  ws["!cols"] = [
    {wch:12}, {wch:16}, {wch:16}, {wch:18}, {wch:12}, {wch:10},
    {wch:10}, {wch:18}, {wch:40}, {wch:20}, {wch:20}, {wch:40}
  ];
  XLSX.utils.book_append_sheet(wb, ws, "Разглобяване");
  XLSX.writeFile(wb, `Разглобяване_${new Date().toISOString().slice(0,10)}.xlsx`);
}

export async function parseDismantleExcel(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
        if (rows.length < 2) return resolve([]);

        const headers = rows[0].map(h => String(h || "").trim());
        const records = rows.slice(1).map(row => {
          const obj = {};
          headers.forEach((h, i) => {
            obj[h] = row[i] !== undefined ? row[i] : "";
          });

          // Възстановяване на обекти/масиви
          let parts_status = {};
          try {
            parts_status = JSON.parse(obj["Части (JSON)"] || "{}");
          } catch (e) {}

          const custom_parts = (obj["Доп. части"] || "")
            .split("|")
            .map(s => s.trim())
            .filter(Boolean);

          const photos = (obj["Снимки (base64)"] || "")
            .split(";;")
            .filter(Boolean)
            .map(data => ({ name: "photo", data }));

          return {
            date:            obj["Дата"] || new Date().toISOString().split("T")[0],
            brand:           obj["Марка"] || "",
            model:           obj["Модел"] || "",
            imei:            obj["IMEI"] || "",
            color:           obj["Цвят"] || "",
            storage:         obj["Памет"] || "",
            purchase_price:  Number(obj["Цена (€)"] || 0),
            status:          obj["Статус"] || "Чака разглобяване",
            parts_status,
            custom_parts,
            notes:           obj["Бележки"] || "",
            photos,
          };
        });

        resolve(records);
      } catch (err) { reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

// ── ПЪЛЕН BACKUP / RESTORE ────────────────────────────────────────────────────

export function exportFullBackup({
  orders = [], inventory = [], technicians = [], expenses = [],
  cashReg = [], accSales = [], buybacks = [], partsSales = [],
  phoneSales = [], stockOrders = [], supplierDebts = [], trash = [],
  monthlyExpenses = [], dismantleRecs = [], chatMessages = [],
} = {}) {
  const wb = XLSX.utils.book_new();

  const addSheet = (name, rows) => {
    if (!rows || rows.length === 0) return;
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), name);
  };

  // Сервиз
  addSheet("Сервиз", orders.map(o => ({
    id: o.id, client_name: o.client_name, phone: o.phone, email: o.email || "",
    device_type: o.device_type || "", brand: o.brand || "", model: o.model || "",
    serial_number: o.serial_number || "", problem: o.problem || "",
    description: o.description || "", status: o.status, technician: o.technician || "",
    price: Number(o.price || 0), deposit: Number(o.deposit || 0),
    date_in: o.date_in || "", date_out: o.date_out || "",
    email_sent: o.email_sent ? "TRUE" : "FALSE", notes: o.notes || "",
    parts: JSON.stringify(o.parts || []), photos: JSON.stringify(o.photos || []),
  })));

  // Склад
  addSheet("Склад", inventory.map(i => ({
    id: i.id, name: i.name, category: i.category || "", sku: i.sku || "",
    quantity: Number(i.quantity || 0), min_qty: Number(i.min_qty || 0),
    price: Number(i.price || 0), cost: Number(i.cost || 0),
    supplier: i.supplier || "", location: i.location || "",
    payment_status: i.payment_status || "", payment_method: i.payment_method || "",
    notes: i.notes || "", supplier_note: i.supplier_note || "",
    phone_brand: i.phone_brand || "", phone_model: i.phone_model || "",
    phone_color: i.phone_color || "", phone_storage: i.phone_storage || "",
    phone_imei: i.phone_imei || (() => { const m = (i.notes || "").match(/IMEI:\s*([^\s,;]+)/i); return (m && m[1] !== "—") ? m[1] : ""; })(),
    created_at: i.created_at || "",
  })));

  // Разходи
  addSheet("Разходи", (expenses || []).map(e => ({
    id: e.id, date: e.date || "", amount: Number(e.amount || 0),
    category: e.category || "", description: e.description || "",
    payment_method: e.payment_method || "", notes: e.notes || "",
    created_at: e.created_at || "",
  })));

  // Каса
  addSheet("Каса", (cashReg || []).map(c => ({
    id: c.id, date: c.date || "", type: c.type || "",
    amount: Number(c.amount || 0), description: c.description || "",
    category: c.category || "", reference_id: c.reference_id || "",
    created_at: c.created_at || "",
  })));

  // Аксесоари
  addSheet("Аксесоари", (accSales || []).map(a => ({
    id: a.id, date: a.date || "", client_name: a.client_name || "",
    items: JSON.stringify(a.items || []), total: Number(a.total || 0),
    payment_method: a.payment_method || "", notes: a.notes || "",
    created_at: a.created_at || "",
  })));

  // Изкупуване
  addSheet("Изкупуване", (buybacks || []).map(b => ({
    id: b.id, date: b.date || "", client_name: b.client_name || "",
    phone: b.phone || "", brand: b.brand || "", model: b.model || "",
    imei: b.imei || "", color: b.color || "", storage: b.storage || "",
    condition: b.condition || "", price: Number(b.price || 0),
    payment_method: b.payment_method || "", notes: b.notes || "",
    added_to_inventory: b.added_to_inventory ? "TRUE" : "FALSE",
    created_at: b.created_at || "",
  })));

  // Продажба части
  addSheet("Продажба части", (partsSales || []).map(p => ({
    id: p.id, date: p.date || "", client_name: p.client_name || "",
    phone: p.phone || "", items: JSON.stringify(p.items || []),
    total: Number(p.total || 0), payment_method: p.payment_method || "",
    notes: p.notes || "", created_at: p.created_at || "",
  })));

  // Продажба телефони
  addSheet("Продажба телефони", (phoneSales || []).map(p => ({
    id: p.id, date: p.date || "", client_name: p.client_name || "",
    phone: p.phone || "", brand: p.brand || "", model: p.model || "",
    imei: p.imei || "", color: p.color || "", storage: p.storage || "",
    price: Number(p.price || 0), payment_method: p.payment_method || "",
    notes: p.notes || "", inventory_id: p.inventory_id || "",
    created_at: p.created_at || "",
  })));

  // Поръчки части
  addSheet("Поръчки части", (stockOrders || []).map(o => ({
    id: o.id, date: o.date || "", supplier: o.supplier || "",
    items: JSON.stringify(o.items || []), total: Number(o.total || 0),
    status: o.status || "", payment_method: o.payment_method || "",
    notes: o.notes || "", created_at: o.created_at || "",
  })));

  // Задължения
  addSheet("Задължения", (supplierDebts || []).map(d => ({
    id: d.id, supplier: d.supplier || "", amount: Number(d.amount || 0),
    paid: Number(d.paid || 0), date: d.date || "", due_date: d.due_date || "",
    description: d.description || "", status: d.status || "",
    created_at: d.created_at || "",
  })));

  // Техници
  addSheet("Техници", (technicians || []).map(t => ({
    id: t.id, name: t.name, phone: t.phone || "", email: t.email || "",
    specialization: t.specialization || "", active: t.active ? "TRUE" : "FALSE",
    created_at: t.created_at || "",
  })));

  // Кошче
  addSheet("Кошче", (trash || []).map(t => ({
    id: t.id, record_type: t.record_type || "",
    record_data: JSON.stringify(t.record_data || {}),
    deleted_at: t.deleted_at || "", created_at: t.created_at || "",
  })));

  // Месечни разходи
  addSheet("Месечни разходи", (monthlyExpenses || []).map(e => ({
    id: e.id, month: e.month || "", category: e.category || "",
    amount: Number(e.amount || 0), description: e.description || "",
    created_at: e.created_at || "",
  })));

  // За разглобяване
  addSheet("За разглобяване", (dismantleRecs || []).map(r => ({
    id: r.id, date: r.date || "", brand: r.brand || "", model: r.model || "",
    imei: r.imei || "", color: r.color || "", storage: r.storage || "",
    purchase_price: Number(r.purchase_price || 0), status: r.status || "",
    parts_status: JSON.stringify(r.parts_status || {}),
    custom_parts: (r.custom_parts || []).join("|"),
    notes: r.notes || "", created_at: r.created_at || "",
  })));

  // Чат
  addSheet("Чат", (chatMessages || []).map(m => ({
    id: m.id, user_name: m.user_name || "", message: m.message || "",
    created_at: m.created_at || "",
  })));

  XLSX.writeFile(wb, `SnRepairPro_FullBackup_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

export async function parseFullBackup(file) {
  const toNum = v => parseFloat(String(v || "0").replace(/[^\d.,]/g, "").replace(",", ".")) || 0;
  const toBool = v => v === true || v === "TRUE" || v === 1;
  const toStr = v => v === null || v === undefined ? "" : String(v).trim();
  const toDate = v => {
    if (!v) return null;
    if (typeof v === "number") return new Date((v - 25569) * 86400 * 1000).toISOString().split("T")[0];
    const s = String(v).trim();
    const bg = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
    if (bg) return `${bg[3]}-${bg[2].padStart(2,"0")}-${bg[1].padStart(2,"0")}`;
    if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
    const d = new Date(s); return isNaN(d) ? null : d.toISOString().split("T")[0];
  };
  const tryJSON = (v, fallback) => { try { return JSON.parse(v || "{}"); } catch { return fallback; } };

  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
        const sheet = name => {
          const ws = wb.Sheets[name];
          return ws ? XLSX.utils.sheet_to_json(ws, { defval: "" }) : [];
        };

        resolve({
          orders: sheet("Сервиз").map(r => ({
            ...r,
            price: toNum(r.price), deposit: toNum(r.deposit),
            email_sent: toBool(r.email_sent),
            date_in: toDate(r.date_in), date_out: toDate(r.date_out) || null,
            parts: tryJSON(r.parts, []), photos: tryJSON(r.photos, []),
            email: toStr(r.email), notes: toStr(r.notes),
          })),
          inventory: sheet("Склад").map(r => ({
            ...r,
            quantity: toNum(r.quantity), min_qty: toNum(r.min_qty),
            price: toNum(r.price), cost: toNum(r.cost),
          })),
          expenses: sheet("Разходи").map(r => ({
            ...r, amount: toNum(r.amount), date: toDate(r.date),
          })),
          cashReg: sheet("Каса").map(r => ({
            ...r, amount: toNum(r.amount), date: toDate(r.date),
          })),
          accSales: sheet("Аксесоари").map(r => ({
            ...r, total: toNum(r.total), date: toDate(r.date),
            items: tryJSON(r.items, []),
          })),
          buybacks: sheet("Изкупуване").map(r => ({
            ...r, price: toNum(r.price), date: toDate(r.date),
            added_to_inventory: toBool(r.added_to_inventory),
          })),
          partsSales: sheet("Продажба части").map(r => ({
            ...r, total: toNum(r.total), date: toDate(r.date),
            items: tryJSON(r.items, []),
          })),
          phoneSales: sheet("Продажба телефони").map(r => ({
            ...r, price: toNum(r.price), date: toDate(r.date),
          })),
          stockOrders: sheet("Поръчки части").map(r => ({
            ...r, total: toNum(r.total), date: toDate(r.date),
            items: tryJSON(r.items, []),
          })),
          supplierDebts: sheet("Задължения").map(r => ({
            ...r, amount: toNum(r.amount), paid: toNum(r.paid),
            date: toDate(r.date), due_date: toDate(r.due_date) || null,
          })),
          technicians: sheet("Техници").map(r => ({
            ...r, active: toBool(r.active),
          })),
          trash: sheet("Кошче").map(r => ({
            ...r, record_data: tryJSON(r.record_data, {}),
            deleted_at: toDate(r.deleted_at),
          })),
          monthlyExpenses: sheet("Месечни разходи").map(r => ({
            ...r, amount: toNum(r.amount),
          })),
          dismantleRecs: sheet("За разглобяване").map(r => ({
            ...r, purchase_price: toNum(r.purchase_price),
            date: toDate(r.date),
            parts_status: tryJSON(r.parts_status, {}),
            custom_parts: toStr(r.custom_parts).split("|").filter(Boolean),
          })),
          chatMessages: sheet("Чат").map(r => ({ ...r })),
        });
      } catch (err) { reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}
