import { useState, useEffect, useMemo, useRef } from "react";
import * as XLSX from "xlsx";
import { upsertInventory, deleteInventory } from "./lib/supabase.js";
import { fmtMoney } from "./lib/constants.js";

// ═══════════════════════════════ ИНВЕНТАРИЗАЦИЯ ═══════════════════════════════
// Сесията се пази в браузъра (localStorage) и се възстановява при презареждане.
// За всеки преброен артикул пазим: преброено (c), водена наличност в момента на
// броенето (b) и бележка (n). При прилагане разликата (c - b) се добавя към
// ТЕКУЩАТА наличност, така че продажби, направени по време на броенето, не се губят.

const LS_KEY = "rp_invcount_session_v1";
const PAGE = 150;

const C = {
  bg: "#0f172a", card: "#1e293b", line: "#334155", text: "#e2e8f0",
  mute: "#64748b", soft: "#94a3b8", accent: "#38bdf8",
  ok: "#10b981", warn: "#f59e0b", bad: "#ef4444",
};

const num = v => {
  const n = parseFloat(String(v ?? "").replace(",", ".").trim());
  return isNaN(n) ? null : n;
};
const imeiOf = i => i.phone_imei || (() => {
  const m = (i.notes || "").match(/IMEI:\s*([^\s,;]+)/i);
  return m && m[1] !== "—" ? m[1] : "";
})();
const stamp = () => new Date().toISOString().slice(0, 16).replace("T", "_").replace(":", "-");
const nowBG = () => new Date().toLocaleString("bg-BG");

function loadSession() {
  try { return JSON.parse(localStorage.getItem(LS_KEY) || "null"); } catch { return null; }
}
function saveSession(s) {
  try {
    if (s) localStorage.setItem(LS_KEY, JSON.stringify(s));
    else localStorage.removeItem(LS_KEY);
  } catch (e) { console.warn("Не мога да запиша инвентаризацията в браузъра:", e); }
}

// Поле за количество със собствено текстово състояние (за да не се губи фокусът при писане)
function CountInput({ value, onChange, onEnter, inputRef }) {
  const [s, setS] = useState(value == null ? "" : String(value));
  useEffect(() => {
    if ((value ?? null) !== num(s)) setS(value == null ? "" : String(value));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [value]);
  return (
    <input
      ref={inputRef}
      inputMode="decimal"
      value={s}
      placeholder="—"
      onChange={e => { setS(e.target.value); onChange(e.target.value); }}
      onKeyDown={e => { if (e.key === "Enter") { e.preventDefault(); onEnter && onEnter(); } }}
      style={{
        width: 78, textAlign: "center", fontWeight: 800, fontSize: 15,
        background: C.bg, color: C.text, border: `1px solid ${value != null ? C.accent : C.line}`,
        borderRadius: 7, padding: "6px 4px",
      }}
    />
  );
}

export default function InventoryCount({ inventory, setInventory, notify, addLog }) {
  const [session, setSession] = useState(loadSession);
  const [name, setName] = useState(`Инвентаризация ${new Date().toLocaleDateString("bg-BG")}`);
  const [blind, setBlind] = useState(true);
  const [search, setSearch] = useState("");
  const [cat, setCat] = useState("Всички");
  const [loc, setLoc] = useState("Всички");
  const [status, setStatus] = useState("all"); // all | todo | done | diff
  const [limit, setLimit] = useState(PAGE);
  const [applyOpen, setApplyOpen] = useState(false);
  const [deleteZeros, setDeleteZeros] = useState(false);
  const [applying, setApplying] = useState(null); // { done, total }
  const inputRefs = useRef({});
  const searchRef = useRef();
  const importRef = useRef();
  const invRef = useRef(inventory);
  invRef.current = inventory;

  useEffect(() => { saveSession(session); }, [session]);
  useEffect(() => { setLimit(PAGE); }, [search, cat, loc, status]);

  const counts = session?.counts || {};
  const finished = !!session?.finishedAt;

  // ── Помощни ───────────────────────────────────────────────────────────────
  const update = fn => setSession(s => (s ? fn(s) : s));

  const setCounted = (item, raw) => {
    const c = num(raw);
    update(s => {
      const counts = { ...s.counts };
      const prev = counts[item.id] || {};
      if (c == null) {
        if (prev.n) counts[item.id] = { ...prev, c: null };
        else delete counts[item.id];
      } else {
        counts[item.id] = { ...prev, c, b: Number(item.quantity || 0), at: new Date().toISOString() };
      }
      return { ...s, counts };
    });
  };
  const setNote = (item, n) => {
    update(s => {
      const counts = { ...s.counts };
      const prev = counts[item.id] || { c: null };
      if (!n && prev.c == null) delete counts[item.id];
      else counts[item.id] = { ...prev, n };
      return { ...s, counts };
    });
  };

  const isDone = id => counts[id] && counts[id].c != null;
  const diffOf = id => (isDone(id) ? counts[id].c - counts[id].b : 0);

  // ── Статистика ────────────────────────────────────────────────────────────
  const stats = useMemo(() => {
    let done = 0, withDiff = 0, shortQty = 0, shortVal = 0, surQty = 0, surVal = 0;
    for (const i of inventory) {
      const e = counts[i.id];
      if (!e || e.c == null) continue;
      done++;
      const d = e.c - e.b;
      if (d === 0) continue;
      withDiff++;
      const cost = Number(i.cost || 0) || Number(i.price || 0);
      if (d < 0) { shortQty += -d; shortVal += -d * cost; }
      else { surQty += d; surVal += d * cost; }
    }
    return { total: inventory.length, done, todo: inventory.length - done, withDiff, shortQty, shortVal, surQty, surVal };
  }, [inventory, counts]);

  const cats = useMemo(() => ["Всички", ...new Set(inventory.map(i => i.category).filter(Boolean))].sort((a, b) => (a === "Всички" ? -1 : b === "Всички" ? 1 : a.localeCompare(b, "bg"))), [inventory]);
  const locs = useMemo(() => ["Всички", "(без локация)", ...new Set(inventory.map(i => i.location).filter(Boolean))].sort((a, b) => (a === "Всички" ? -1 : b === "Всички" ? 1 : a.localeCompare(b, "bg"))), [inventory]);

  const filtered = useMemo(() => {
    const tokens = search.toLowerCase().split(/\s+/).filter(Boolean);
    const list = inventory.filter(i => {
      if (cat !== "Всички" && i.category !== cat) return false;
      if (loc !== "Всички") {
        if (loc === "(без локация)") { if (i.location) return false; }
        else if (i.location !== loc) return false;
      }
      if (status === "todo" && isDone(i.id)) return false;
      if (status === "done" && !isDone(i.id)) return false;
      if (status === "diff" && !(isDone(i.id) && diffOf(i.id) !== 0)) return false;
      if (!tokens.length) return true;
      const hay = [i.name, i.sku, imeiOf(i), i.location, i.category, i.supplier, i.phone_brand, i.phone_model, i.notes]
        .filter(Boolean).join(" ").toLowerCase();
      return tokens.every(t => hay.includes(t));
    });
    return list.sort((a, b) =>
      (a.location || "~").localeCompare(b.location || "~", "bg") ||
      (a.category || "").localeCompare(b.category || "", "bg") ||
      (a.name || "").localeCompare(b.name || "", "bg"));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [inventory, counts, search, cat, loc, status]);

  const visible = filtered.slice(0, limit);

  const focusSearch = () => {
    const el = searchRef.current;
    if (el) { el.focus(); el.select(); }
  };
  const focusNext = id => {
    const idx = visible.findIndex(i => i.id === id);
    const next = visible[idx + 1];
    // при търсене на един артикул (напр. със скенер) Enter връща курсора в търсачката
    if (search.trim() && (filtered.length === 1 || !next)) { focusSearch(); return; }
    if (next && inputRefs.current[next.id]) {
      inputRefs.current[next.id].focus();
      inputRefs.current[next.id].select();
    }
  };

  // Enter в търсенето: ако е останал един ред → фокус върху неговото количество (удобно със скенер)
  const onSearchEnter = () => {
    if (filtered.length === 1 && inputRefs.current[filtered[0].id]) {
      inputRefs.current[filtered[0].id].focus();
      inputRefs.current[filtered[0].id].select();
    }
  };

  // ── Действия ──────────────────────────────────────────────────────────────
  const start = () => {
    if (inventory.length === 0) { notify && notify("Складът е празен", "warn"); return; }
    setSession({
      id: "INV-" + Date.now().toString(36).toUpperCase(),
      name: name.trim() || "Инвентаризация",
      startedAt: new Date().toISOString(),
      counts: {}, applied: {},
    });
    setBlind(true);
  };

  const cancelSession = () => {
    if (!confirm("Сигурен ли си, че искаш да откажеш инвентаризацията?\nВъведените количества ще бъдат изтрити (складът не се променя).")) return;
    setSession(null);
  };

  const markVisibleAsMatching = () => {
    const todo = visible.filter(i => !isDone(i.id));
    if (todo.length === 0) { notify && notify("Няма непреброени артикули във филтъра", "info"); return; }
    if (!confirm(`Да се отбележат ${todo.length} артикула като "съвпада с водената наличност"?\nИзползвай това само ако си преброил физически всички тях.`)) return;
    update(s => {
      const counts = { ...s.counts };
      for (const i of todo) {
        counts[i.id] = { ...(counts[i.id] || {}), c: Number(i.quantity || 0), b: Number(i.quantity || 0), at: new Date().toISOString() };
      }
      return { ...s, counts };
    });
  };

  // ── Excel: лист за броене ─────────────────────────────────────────────────
  const exportCountSheet = () => {
    const rows = [...inventory]
      .sort((a, b) =>
        (a.location || "~").localeCompare(b.location || "~", "bg") ||
        (a.category || "").localeCompare(b.category || "", "bg") ||
        (a.name || "").localeCompare(b.name || "", "bg"))
      .map(i => ({
        "ID": i.id,
        "Локация": i.location || "",
        "Категория": i.category || "",
        "Наименование": i.name || "",
        "SKU": i.sku || "",
        "IMEI": imeiOf(i),
        "Преброено": counts[i.id]?.c ?? "",
        "Забележка": counts[i.id]?.n || "",
      }));
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [{ wch: 36 }, { wch: 14 }, { wch: 14 }, { wch: 40 }, { wch: 14 }, { wch: 18 }, { wch: 12 }, { wch: 30 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Лист за броене");
    XLSX.writeFile(wb, `inventarizatsia_list_${stamp()}.xlsx`);
  };

  // ── Excel: импорт на преброеното ──────────────────────────────────────────
  const importCounted = async e => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: "array" });
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
      const byId = new Map(inventory.map(i => [String(i.id), i]));
      let ok = 0, missing = 0;
      const upd = {};
      for (const r of rows) {
        const c = num(r["Преброено"]);
        const note = String(r["Забележка"] || "").trim();
        const item = byId.get(String(r["ID"] || "").trim());
        if (c == null && !note) continue;
        if (!item) { missing++; continue; }
        upd[item.id] = { c, note, item };
        ok++;
      }
      update(s => {
        const counts = { ...s.counts };
        for (const [id, { c, note, item }] of Object.entries(upd)) {
          const prev = counts[id] || {};
          counts[id] = {
            ...prev,
            ...(c != null ? { c, b: Number(item.quantity || 0), at: new Date().toISOString() } : { c: prev.c ?? null }),
            ...(note ? { n: note } : {}),
          };
        }
        return { ...s, counts };
      });
      notify && notify(`✅ Импортирани ${ok} реда${missing ? `, ${missing} не са намерени в склада` : ""}`, missing ? "warn" : "success");
    } catch (err) {
      alert("Грешка при четене на файла: " + err.message);
    }
    e.target.value = "";
  };

  // ── Excel: отчет ──────────────────────────────────────────────────────────
  const exportReport = (sess = session) => {
    const cs = sess.counts || {};
    const byId = new Map(inventory.map(i => [i.id, i]));
    const rowOf = (i, e) => {
      const cost = Number(i.cost || 0);
      const price = Number(i.price || 0);
      const d = e.c - e.b;
      return {
        "ID": i.id, "Локация": i.location || "", "Категория": i.category || "",
        "Наименование": i.name || "", "SKU": i.sku || "", "IMEI": imeiOf(i),
        "Водена при броене": e.b, "Преброено": e.c, "Разлика": d,
        "Себестойност": cost, "Продажна цена": price,
        "Стойност разлика (себестойност)": +(d * cost).toFixed(2),
        "Стойност разлика (продажна)": +(d * price).toFixed(2),
        "Забележка": e.n || "",
      };
    };
    const counted = [], diff = [];
    for (const [id, e] of Object.entries(cs)) {
      const i = byId.get(id);
      if (!i || e.c == null) continue;
      const r = rowOf(i, e);
      counted.push(r);
      if (r["Разлика"] !== 0) diff.push(r);
    }
    diff.sort((a, b) => a["Стойност разлика (себестойност)"] - b["Стойност разлика (себестойност)"]);
    const todo = inventory.filter(i => !(cs[i.id] && cs[i.id].c != null)).map(i => ({
      "ID": i.id, "Локация": i.location || "", "Категория": i.category || "",
      "Наименование": i.name || "", "SKU": i.sku || "", "IMEI": imeiOf(i),
      "Водена наличност": Number(i.quantity || 0), "Забележка": cs[i.id]?.n || "",
    }));
    const short = diff.filter(r => r["Разлика"] < 0), sur = diff.filter(r => r["Разлика"] > 0);
    const sum = arr => arr.reduce((s, r) => s + r["Стойност разлика (себестойност)"], 0);
    const summary = [
      { "Показател": "Инвентаризация", "Стойност": sess.name },
      { "Показател": "Започната", "Стойност": new Date(sess.startedAt).toLocaleString("bg-BG") },
      { "Показател": "Отчет генериран", "Стойност": nowBG() },
      { "Показател": "Общо артикули в склада", "Стойност": inventory.length },
      { "Показател": "Преброени артикули", "Стойност": counted.length },
      { "Показател": "Непреброени артикули", "Стойност": todo.length },
      { "Показател": "Артикули с разлика", "Стойност": diff.length },
      { "Показател": "Недостиг (бройки)", "Стойност": short.reduce((s, r) => s - r["Разлика"], 0) },
      { "Показател": "Недостиг (стойност по себестойност)", "Стойност": +sum(short).toFixed(2) },
      { "Показател": "Излишък (бройки)", "Стойност": sur.reduce((s, r) => s + r["Разлика"], 0) },
      { "Показател": "Излишък (стойност по себестойност)", "Стойност": +sum(sur).toFixed(2) },
      { "Показател": "Нетна разлика (стойност по себестойност)", "Стойност": +sum(diff).toFixed(2) },
    ];
    const wb = XLSX.utils.book_new();
    const add = (rows, nm, cols) => {
      const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ "—": "няма записи" }]);
      if (cols) ws["!cols"] = cols.map(w => ({ wch: w }));
      XLSX.utils.book_append_sheet(wb, ws, nm);
    };
    add(summary, "Резюме", [44, 28]);
    add(diff, "Разлики", [36, 14, 14, 36, 12, 18, 16, 12, 10, 12, 14, 22, 22, 30]);
    add(counted, "Всички преброени", [36, 14, 14, 36, 12, 18, 16, 12, 10, 12, 14, 22, 22, 30]);
    add(todo, "Непреброени", [36, 14, 14, 36, 12, 18, 16, 30]);
    XLSX.writeFile(wb, `inventarizatsia_otchet_${stamp()}.xlsx`);
  };

  // ── Прилагане на корекциите ───────────────────────────────────────────────
  const diffItems = useMemo(() => {
    const out = [];
    for (const i of inventory) {
      const e = counts[i.id];
      if (!e || e.c == null) continue;
      const d = e.c - e.b;
      if (d !== 0) out.push({ item: i, e, d });
    }
    return out;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [inventory, counts]);

  const zeroItems = useMemo(
    () => inventory.filter(i => counts[i.id] && counts[i.id].c === 0),
    [inventory, counts]
  );

  const applyAll = async () => {
    const applied = { ...(session.applied || {}) };
    const jobs = [];
    for (const { item, e, d } of diffItems) if (!applied[item.id]) jobs.push({ id: item.id, d, c: e.c });
    if (deleteZeros) {
      for (const i of zeroItems) if (!applied[i.id] && !jobs.find(j => j.id === i.id)) jobs.push({ id: i.id, d: 0, c: 0 });
    }
    setApplying({ done: 0, total: jobs.length });
    let ok = 0, fail = 0, removed = 0;
    for (const job of jobs) {
      try {
        const cur = invRef.current.find(x => x.id === job.id);
        if (!cur) { applied[job.id] = "missing"; continue; }
        const newQty = Math.max(0, Number(cur.quantity || 0) + job.d);
        if (deleteZeros && job.c === 0 && newQty === 0) {
          await deleteInventory(cur.id);
          setInventory(p => p.filter(i => i.id !== cur.id));
          removed++;
        } else if (job.d !== 0) {
          const saved = await upsertInventory({ ...cur, quantity: newQty });
          setInventory(p => p.map(i => (i.id === saved.id ? saved : i)));
        }
        applied[job.id] = true;
        ok++;
      } catch (err) {
        console.error("Инвентаризация — грешка за", job.id, err);
        fail++;
      }
      setApplying({ done: ok + fail, total: jobs.length });
      // записваме напредъка, за да може да се продължи при прекъсване
      setSession(s => ({ ...s, applied: { ...applied } }));
    }
    setApplying(null);
    if (fail > 0) {
      notify && notify(`⚠️ Приложени ${ok}, грешки ${fail}. Натисни "Приложи" отново за останалите.`, "warn", 7000);
      return;
    }
    const finalSession = { ...session, applied, finishedAt: new Date().toISOString() };
    setSession(finalSession);
    setApplyOpen(false);
    try {
      addLog && await addLog("inventory_count", `Инвентаризация "${session.name}": ${ok} корекции${removed ? `, изтрити ${removed}` : ""}, нетна разлика ${fmtMoney(stats.surVal - stats.shortVal)}`, session.id);
    } catch { /* журналът не е критичен */ }
    exportReport(finalSession);
    notify && notify(`✅ Инвентаризацията е приложена (${ok} корекции). Отчетът е изтеглен.`, "success", 6000);
  };

  // ═══════════════════════════ РЕНДЕР ═══════════════════════════════════════
  const pct = stats.total ? Math.round((stats.done / stats.total) * 100) : 0;

  const Btn2 = ({ onClick, children, color = C.accent, solid, disabled, title }) => (
    <button onClick={onClick} disabled={disabled} title={title} style={{
      background: solid ? color : color + "22", color: solid ? "#fff" : color, border: "none",
      borderRadius: 8, padding: "8px 14px", fontSize: 13, fontWeight: 700,
      cursor: disabled ? "not-allowed" : "pointer", opacity: disabled ? 0.6 : 1,
      display: "flex", alignItems: "center", gap: 6, whiteSpace: "nowrap",
    }}>{children}</button>
  );
  const inp = { background: C.bg, color: C.text, border: `1px solid ${C.line}`, borderRadius: 8, padding: "8px 10px", fontSize: 13 };

  // ── Няма сесия ────────────────────────────────────────────────────────────
  if (!session) {
    return (
      <div className="animate-fade">
        <h1 style={{ margin: "0 0 6px", fontSize: 20, fontWeight: 800 }}>📋 Инвентаризация</h1>
        <p style={{ color: C.soft, fontSize: 13, margin: "0 0 18px" }}>Преброяване на целия склад и коригиране на наличностите по разликите.</p>
        <div style={{ background: C.card, borderRadius: 12, padding: 22, maxWidth: 640 }}>
          <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 10 }}>Как работи</div>
          <ol style={{ margin: "0 0 18px 18px", padding: 0, color: C.soft, fontSize: 13, lineHeight: 1.8 }}>
            <li>Първо изтегли пълен backup от Настройки.</li>
            <li>Започни инвентаризация. Водената наличност е скрита, за да не се копира.</li>
            <li>Въвеждай преброеното по рафтове (или изтегли лист за броене в Excel и го качи обратно).</li>
            <li>Прегледай разликите, преброй пак спорните и приложи корекциите.</li>
          </ol>
          <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center" }}>
            <input value={name} onChange={e => setName(e.target.value)} style={{ ...inp, flex: 1, minWidth: 220 }} />
            <Btn2 solid onClick={start}>▶ Започни инвентаризация</Btn2>
          </div>
          <div style={{ color: C.mute, fontSize: 11, marginTop: 12 }}>
            Складът в момента: {inventory.length} артикула. Сесията се пази в този браузър и не се губи при презареждане.
          </div>
        </div>
      </div>
    );
  }

  // ── Приключена ────────────────────────────────────────────────────────────
  if (finished) {
    return (
      <div className="animate-fade">
        <h1 style={{ margin: "0 0 6px", fontSize: 20, fontWeight: 800 }}>📋 Инвентаризация — приключена</h1>
        <div style={{ background: C.card, borderRadius: 12, padding: 22, maxWidth: 640 }}>
          <div style={{ fontSize: 15, fontWeight: 800, marginBottom: 4 }}>{session.name}</div>
          <div style={{ color: C.soft, fontSize: 12, marginBottom: 14 }}>Приключена на {new Date(session.finishedAt).toLocaleString("bg-BG")}</div>
          <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
            <Btn2 color={C.ok} solid onClick={() => exportReport(session)}>📊 Свали отчета отново</Btn2>
            <Btn2 onClick={() => { if (confirm("Да започна нова инвентаризация? Тази ще бъде изчистена от браузъра.")) setSession(null); }}>➕ Нова инвентаризация</Btn2>
          </div>
        </div>
      </div>
    );
  }

  // ── Активна ───────────────────────────────────────────────────────────────
  const th = { textAlign: "left", fontSize: 10, color: C.mute, textTransform: "uppercase", letterSpacing: .5, padding: "8px 10px", position: "sticky", top: 0, background: C.card, zIndex: 1, whiteSpace: "nowrap" };
  const td = { padding: "7px 10px", borderTop: `1px solid ${C.line}`, fontSize: 13, verticalAlign: "middle" };

  return (
    <div className="animate-fade">
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 10, flexWrap: "wrap", marginBottom: 12 }}>
        <div>
          <h1 style={{ margin: 0, fontSize: 20, fontWeight: 800 }}>📋 {session.name}</h1>
          <div style={{ color: C.mute, fontSize: 11, marginTop: 2 }}>Започната {new Date(session.startedAt).toLocaleString("bg-BG")} · автоматично запазване в браузъра</div>
        </div>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
          <Btn2 color={C.soft} onClick={() => setBlind(b => !b)}>{blind ? "👁 Покажи водените" : "🙈 Скрий водените"}</Btn2>
          <Btn2 color={C.ok} onClick={exportCountSheet}>📤 Лист за броене</Btn2>
          <Btn2 color={C.warn} onClick={() => importRef.current.click()}>📥 Качи преброено</Btn2>
          <input ref={importRef} type="file" accept=".xlsx,.xls" onChange={importCounted} style={{ display: "none" }} />
        </div>
      </div>

      {/* Прогрес */}
      <div style={{ background: C.card, borderRadius: 12, padding: 16, marginBottom: 12 }}>
        <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 6, flexWrap: "wrap", gap: 6 }}>
          <span><b>{stats.done}</b> от <b>{stats.total}</b> преброени ({pct}%)</span>
          {!blind && (
            <span style={{ color: C.soft }}>
              С разлика: <b style={{ color: stats.withDiff ? C.warn : C.ok }}>{stats.withDiff}</b>
              {" · "}недостиг <b style={{ color: C.bad }}>{stats.shortQty} бр. / {fmtMoney(stats.shortVal)}</b>
              {" · "}излишък <b style={{ color: C.ok }}>{stats.surQty} бр. / {fmtMoney(stats.surVal)}</b>
            </span>
          )}
        </div>
        <div style={{ height: 8, background: C.bg, borderRadius: 4, overflow: "hidden" }}>
          <div style={{ width: pct + "%", height: "100%", background: C.accent, transition: "width .2s" }} />
        </div>
      </div>

      {/* Филтри */}
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 10, alignItems: "center" }}>
        <div style={{ position: "relative", flex: 1, minWidth: 260 }}>
          <input
            ref={searchRef}
            autoFocus
            placeholder="🔍 Търси: име, SKU, IMEI, локация… (може няколко думи)"
            value={search} onChange={e => setSearch(e.target.value)}
            onKeyDown={e => {
              if (e.key === "Enter") onSearchEnter();
              if (e.key === "Escape") setSearch("");
            }}
            style={{ ...inp, width: "100%", paddingRight: 34 }}
          />
          {search && (
            <button
              onClick={() => { setSearch(""); searchRef.current && searchRef.current.focus(); }}
              title="Изчисти (Esc)"
              style={{ position: "absolute", right: 6, top: "50%", transform: "translateY(-50%)", background: "transparent", border: "none", color: C.soft, fontSize: 18, cursor: "pointer", lineHeight: 1 }}
            >×</button>
          )}
        </div>
        <select value={cat} onChange={e => setCat(e.target.value)} style={inp}>{cats.map(c => <option key={c}>{c}</option>)}</select>
        <select value={loc} onChange={e => setLoc(e.target.value)} style={inp}>{locs.map(l => <option key={l}>{l}</option>)}</select>
        <select value={status} onChange={e => setStatus(e.target.value)} style={inp}>
          <option value="all">Всички</option>
          <option value="todo">Непреброени</option>
          <option value="done">Преброени</option>
          {!blind && <option value="diff">С разлика</option>}
        </select>
        <Btn2 color={C.soft} onClick={markVisibleAsMatching} title="Отбелязва показаните непреброени като съвпадащи">✓ Всички показани съвпадат</Btn2>
      </div>

      {/* Таблица */}
      <div style={{ background: C.card, borderRadius: 12, overflow: "auto", maxHeight: "58vh" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 760 }}>
          <thead>
            <tr>
              <th style={th}>Наименование</th>
              <th style={th}>Локация</th>
              <th style={th}>SKU / IMEI</th>
              {!blind && <th style={{ ...th, textAlign: "center" }}>Водена</th>}
              <th style={{ ...th, textAlign: "center" }}>Преброено</th>
              {!blind && <th style={{ ...th, textAlign: "center" }}>Разлика</th>}
              <th style={th}>Бележка</th>
            </tr>
          </thead>
          <tbody>
            {visible.map(i => {
              const e = counts[i.id];
              const done = e && e.c != null;
              const d = done ? e.c - e.b : 0;
              const code = [i.sku, imeiOf(i)].filter(Boolean).join(" · ");
              return (
                <tr key={i.id} style={{ background: done ? (blind || d === 0 ? C.ok + "10" : C.warn + "14") : "transparent" }}>
                  <td style={td}>
                    <div style={{ fontWeight: 600 }}>{i.name}</div>
                    <div style={{ fontSize: 10, color: C.mute }}>{i.category || ""}</div>
                  </td>
                  <td style={{ ...td, color: C.soft }}>{i.location || "—"}</td>
                  <td style={{ ...td, color: C.soft, fontSize: 11, fontFamily: "monospace" }}>{code || "—"}</td>
                  {!blind && <td style={{ ...td, textAlign: "center", color: C.soft }}>{Number(i.quantity || 0)}</td>}
                  <td style={{ ...td, textAlign: "center" }}>
                    <div style={{ display: "flex", gap: 4, justifyContent: "center", alignItems: "center" }}>
                      <CountInput
                        value={done ? e.c : null}
                        onChange={raw => setCounted(i, raw)}
                        onEnter={() => focusNext(i.id)}
                        inputRef={el => { if (el) inputRefs.current[i.id] = el; else delete inputRefs.current[i.id]; }}
                      />
                      {!blind && !done && (
                        <button title="Съвпада с водената" onClick={() => setCounted(i, Number(i.quantity || 0))}
                          style={{ background: C.ok + "22", color: C.ok, border: "none", borderRadius: 6, padding: "6px 8px", cursor: "pointer", fontWeight: 800 }}>✓</button>
                      )}
                    </div>
                  </td>
                  {!blind && (
                    <td style={{ ...td, textAlign: "center", fontWeight: 800, color: !done ? C.mute : d === 0 ? C.ok : d < 0 ? C.bad : C.warn }}>
                      {done ? (d > 0 ? "+" + d : d) : "—"}
                    </td>
                  )}
                  <td style={td}>
                    <input
                      defaultValue={e?.n || ""} placeholder="бележка"
                      onBlur={ev => { if ((e?.n || "") !== ev.target.value) setNote(i, ev.target.value); }}
                      style={{ ...inp, width: "100%", minWidth: 120, padding: "5px 8px", fontSize: 12 }}
                    />
                  </td>
                </tr>
              );
            })}
            {visible.length === 0 && (
              <tr><td colSpan={7} style={{ ...td, textAlign: "center", color: C.mute, padding: 24 }}>Няма артикули за този филтър</td></tr>
            )}
          </tbody>
        </table>
      </div>
      {filtered.length > visible.length && (
        <div style={{ textAlign: "center", marginTop: 10 }}>
          <Btn2 color={C.soft} onClick={() => setLimit(l => l + PAGE)}>Покажи още ({filtered.length - visible.length})</Btn2>
        </div>
      )}
      <div style={{ color: C.mute, fontSize: 11, marginTop: 8 }}>
        {search.trim() ? <>Намерени <b style={{ color: C.text }}>{filtered.length}</b> артикула за „{search.trim()}“. </> : null}
        Показани {visible.length} от {filtered.length} (общо {stats.total}).
      </div>

      {/* Долна лента */}
      <div style={{ display: "flex", justifyContent: "space-between", gap: 10, flexWrap: "wrap", marginTop: 16 }}>
        <Btn2 color={C.bad} onClick={cancelSession}>✖ Откажи инвентаризацията</Btn2>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          <Btn2 color={C.ok} onClick={() => exportReport(session)} disabled={stats.done === 0}>📊 Отчет (Excel)</Btn2>
          <Btn2 solid color={C.accent} onClick={() => { setBlind(false); setApplyOpen(true); }} disabled={stats.done === 0}>✅ Прегледай и приложи корекции</Btn2>
        </div>
      </div>

      {/* Модал: прилагане */}
      {applyOpen && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.65)", zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: C.card, borderRadius: 14, width: "100%", maxWidth: 720, maxHeight: "90vh", display: "flex", flexDirection: "column" }}>
            <div style={{ padding: "16px 20px", borderBottom: `1px solid ${C.line}`, fontWeight: 800, fontSize: 16 }}>✅ Прилагане на корекциите</div>
            <div style={{ padding: 20, overflow: "auto", fontSize: 13 }}>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(150px,1fr))", gap: 10, marginBottom: 14 }}>
                {[
                  ["Преброени", stats.done, C.accent],
                  ["Непреброени (не се пипат)", stats.todo, stats.todo ? C.warn : C.ok],
                  ["С разлика", stats.withDiff, stats.withDiff ? C.warn : C.ok],
                  ["Недостиг", `${stats.shortQty} бр. / ${fmtMoney(stats.shortVal)}`, C.bad],
                  ["Излишък", `${stats.surQty} бр. / ${fmtMoney(stats.surVal)}`, C.ok],
                  ["Нетно", fmtMoney(stats.surVal - stats.shortVal), (stats.surVal - stats.shortVal) < 0 ? C.bad : C.ok],
                ].map(([l, v, c]) => (
                  <div key={l} style={{ background: C.bg, borderRadius: 8, padding: "10px 12px" }}>
                    <div style={{ fontSize: 10, color: C.mute, textTransform: "uppercase" }}>{l}</div>
                    <div style={{ fontSize: 15, fontWeight: 800, color: c }}>{v}</div>
                  </div>
                ))}
              </div>

              {stats.todo > 0 && (
                <div style={{ background: C.warn + "18", border: `1px solid ${C.warn}55`, color: C.warn, borderRadius: 8, padding: "8px 12px", marginBottom: 12, fontSize: 12 }}>
                  ⚠️ {stats.todo} артикула не са преброени. Те остават с водената наличност. Ако е останал непреброен рафт, върни се и го преброй.
                </div>
              )}

              <div style={{ color: C.soft, fontSize: 12, marginBottom: 6 }}>
                Корекцията се добавя към <b>текущата</b> наличност, така че продажби по време на броенето не се губят.
              </div>

              <div style={{ maxHeight: 220, overflow: "auto", background: C.bg, borderRadius: 8, marginBottom: 12 }}>
                <table style={{ width: "100%", borderCollapse: "collapse" }}>
                  <tbody>
                    {diffItems.slice(0, 100).map(({ item, e, d }) => (
                      <tr key={item.id}>
                        <td style={{ ...td, fontSize: 12 }}>{item.name}</td>
                        <td style={{ ...td, fontSize: 12, color: C.soft, textAlign: "center" }}>{e.b} → {e.c}</td>
                        <td style={{ ...td, fontSize: 12, fontWeight: 800, textAlign: "right", color: d < 0 ? C.bad : C.warn }}>{d > 0 ? "+" + d : d}</td>
                      </tr>
                    ))}
                    {diffItems.length === 0 && <tr><td style={{ ...td, textAlign: "center", color: C.ok }}>Няма разлики — складът съвпада ✔</td></tr>}
                    {diffItems.length > 100 && <tr><td colSpan={3} style={{ ...td, color: C.mute, fontSize: 11 }}>… и още {diffItems.length - 100} (в Excel отчета)</td></tr>}
                  </tbody>
                </table>
              </div>

              <label style={{ display: "flex", gap: 8, alignItems: "center", cursor: "pointer", fontSize: 12, color: C.soft }}>
                <input type="checkbox" checked={deleteZeros} onChange={e => setDeleteZeros(e.target.checked)} />
                Изтрий от склада артикулите, преброени с 0 ({zeroItems.length})
              </label>
              <div style={{ fontSize: 11, color: C.mute, marginTop: 4, marginLeft: 22 }}>Ако не е отметнато, те остават в склада с наличност 0.</div>

              {applying && (
                <div style={{ marginTop: 14 }}>
                  <div style={{ fontSize: 12, marginBottom: 4 }}>Прилагане… {applying.done} / {applying.total}</div>
                  <div style={{ height: 8, background: C.bg, borderRadius: 4, overflow: "hidden" }}>
                    <div style={{ width: (applying.total ? (applying.done / applying.total) * 100 : 0) + "%", height: "100%", background: C.ok }} />
                  </div>
                </div>
              )}
            </div>
            <div style={{ padding: "14px 20px", borderTop: `1px solid ${C.line}`, display: "flex", justifyContent: "flex-end", gap: 10 }}>
              <Btn2 color={C.soft} onClick={() => setApplyOpen(false)} disabled={!!applying}>Назад</Btn2>
              <Btn2 solid color={C.ok} onClick={() => { if (confirm("Складът ще бъде променен. Продължаваш ли?\n(Препоръчително е да имаш пресен backup.)")) applyAll(); }} disabled={!!applying || (diffItems.length === 0 && !(deleteZeros && zeroItems.length))}>
                {applying ? "⏳ Прилагане…" : `✅ Приложи (${diffItems.length} корекции)`}
              </Btn2>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

