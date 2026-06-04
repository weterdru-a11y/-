import { useState, useEffect } from "react";
import * as XLSX from "xlsx";

const FIELDS = {
  name:      { label: "Назва закладу",      type: "text",   placeholder: "Напр. ТЦ Оазис" },
  type:      { label: "Тип локації",         type: "select", options: ["ТЦ","БЦ/Офіс","Медцентр","СТО","Фітнес","Готель","Завод/Склад","Автовокзал","Ринок","Інше"] },
  address:   { label: "Адреса",              type: "text",   placeholder: "вул. Подільська, 8" },
  contact:   { label: "Ім'я контакту",       type: "text",   placeholder: "Олена, адміністратор" },
  phone:     { label: "Телефон / TG",        type: "text",   placeholder: "+38 050..." },
  traffic:   { label: "Трафік (оцінка/день)",type: "select", options: ["<100","100–200","200–400","400–600","600+"] },
  competitor:{ label: "Конкурент є?",        type: "select", options: ["Немає","Є — слабкий","Є — сильний"] },
  space:     { label: "Місце 1.5+ м²",       type: "select", options: ["Є","Немає","Уточнити"] },
  power:     { label: "Розетка 220В",        type: "select", options: ["Є","Немає","Уточнити"] },
  interest:  { label: "Інтерес керівника",   type: "select", options: ["🔥 Гарячий","🌤 Теплий","❄️ Холодний","❌ Відмова"] },
  format:    { label: "Формат оренди",       type: "select", options: ["Фікс. оренда","% зі стакану","Уточнюється","Тендер (держ.)"] },
  next:      { label: "Наступний крок",      type: "text",   placeholder: "Передзвонити в п'ятницю" },
  followup:  { label: "Дата follow-up",      type: "date" },
  status:    { label: "Статус",              type: "select", options: ["🟡 В роботі","🟢 Договір","🔴 Холодний","⚫ Відмова"] },
  notes:     { label: "Нотатки",             type: "textarea", placeholder: "Будь-які деталі..." },
};

const STORAGE_KEY = "easykava_visits";
const STATUS_COLORS = {
  "🟡 В роботі": "#f59e0b",
  "🟢 Договір":  "#10b981",
  "🔴 Холодний": "#ef4444",
  "⚫ Відмова":  "#6b7280",
};
const INTEREST_COLORS = {
  "🔥 Гарячий": "#ef4444",
  "🌤 Теплий":  "#f59e0b",
  "❄️ Холодний":"#60a5fa",
  "❌ Відмова": "#6b7280",
};

function empty() {
  return Object.fromEntries(Object.keys(FIELDS).map(k => [k, ""]));
}

export default function App() {
  const [visits, setVisits] = useState([]);
  const [view, setView] = useState("list"); // list | form | detail
  const [editing, setEditing] = useState(null); // index or null
  const [form, setForm] = useState(empty());
  const [filterStatus, setFilterStatus] = useState("all");
  const [saved, setSaved] = useState(false);

  // Load from storage
  useEffect(() => {
    try {
      const raw = window.storage?.get
        ? null // will use async below
        : localStorage.getItem(STORAGE_KEY);
      if (raw) setVisits(JSON.parse(raw));
    } catch {}
    loadFromStorage();
  }, []);

  async function loadFromStorage() {
    try {
      const result = await window.storage.get(STORAGE_KEY);
      if (result?.value) setVisits(JSON.parse(result.value));
    } catch {}
  }

  async function saveToStorage(data) {
    try {
      await window.storage.set(STORAGE_KEY, JSON.stringify(data));
    } catch {}
  }

  function openNew() {
    setForm({ ...empty(), date: new Date().toISOString().split("T")[0] });
    setEditing(null);
    setView("form");
  }

  function openEdit(i) {
    setForm({ ...visits[i] });
    setEditing(i);
    setView("form");
  }

  function openDetail(i) {
    setEditing(i);
    setView("detail");
  }

  async function saveForm() {
    const now = new Date().toISOString().split("T")[0];
    const entry = { ...form, date: form.date || now };
    let updated;
    if (editing !== null) {
      updated = visits.map((v, i) => i === editing ? entry : v);
    } else {
      updated = [entry, ...visits];
    }
    setVisits(updated);
    await saveToStorage(updated);
    setSaved(true);
    setTimeout(() => setSaved(false), 1500);
    setView("list");
  }

  async function deleteVisit(i) {
    const updated = visits.filter((_, idx) => idx !== i);
    setVisits(updated);
    await saveToStorage(updated);
    setView("list");
  }

  function exportExcel() {
    const headers = ["Дата", ...Object.values(FIELDS).map(f => f.label)];
    const rows = visits.map(v => [
      v.date || "",
      ...Object.keys(FIELDS).map(k => v[k] || "")
    ]);
    const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    // Column widths
    ws["!cols"] = headers.map((h, i) => ({ wch: i === 0 ? 12 : Math.min(30, Math.max(12, h.length + 4)) }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Польовий трекер");
    XLSX.writeFile(wb, `EasyKava_Локації_${new Date().toISOString().split("T")[0]}.xlsx`);
  }

  const filtered = filterStatus === "all"
    ? visits
    : visits.filter(v => v.status === filterStatus);

  const stats = {
    total: visits.length,
    hot: visits.filter(v => v.interest === "🔥 Гарячий").length,
    deal: visits.filter(v => v.status === "🟢 Договір").length,
    working: visits.filter(v => v.status === "🟡 В роботі").length,
  };

  // ─── STYLES ───────────────────────────────────────────────────────────────
  const s = {
    app: {
      fontFamily: "'DM Sans', 'Segoe UI', sans-serif",
      background: "#F2EDE6",
      minHeight: "100vh",
      maxWidth: 480,
      margin: "0 auto",
      position: "relative",
      paddingBottom: 80,
    },
    header: {
      background: "#1E2A1A",
      padding: "16px 20px 14px",
      display: "flex",
      alignItems: "center",
      justifyContent: "space-between",
      position: "sticky",
      top: 0,
      zIndex: 10,
    },
    logoText: {
      color: "#fff",
      fontSize: 18,
      fontWeight: 700,
      letterSpacing: "-0.3px",
    },
    logoSub: {
      color: "#7A9A5A",
      fontSize: 11,
      marginTop: 1,
    },
    exportBtn: {
      background: "#7A9A5A",
      color: "#fff",
      border: "none",
      borderRadius: 8,
      padding: "7px 13px",
      fontSize: 12,
      fontWeight: 600,
      cursor: "pointer",
      display: "flex",
      alignItems: "center",
      gap: 5,
    },
    statsRow: {
      display: "grid",
      gridTemplateColumns: "1fr 1fr 1fr 1fr",
      gap: 8,
      padding: "14px 16px 0",
    },
    statBox: {
      background: "#fff",
      borderRadius: 10,
      padding: "10px 8px",
      textAlign: "center",
      boxShadow: "0 1px 3px rgba(0,0,0,0.07)",
    },
    statNum: { fontSize: 20, fontWeight: 800, color: "#1E2A1A", lineHeight: 1 },
    statLbl: { fontSize: 9, color: "#888", marginTop: 3, fontWeight: 500 },
    filterRow: {
      display: "flex",
      gap: 6,
      padding: "12px 16px 8px",
      overflowX: "auto",
    },
    chip: (active) => ({
      background: active ? "#1E2A1A" : "#fff",
      color: active ? "#fff" : "#555",
      border: "1.5px solid " + (active ? "#1E2A1A" : "#ddd"),
      borderRadius: 20,
      padding: "5px 12px",
      fontSize: 11,
      fontWeight: 600,
      cursor: "pointer",
      whiteSpace: "nowrap",
      flexShrink: 0,
    }),
    visitCard: {
      background: "#fff",
      borderRadius: 14,
      margin: "0 16px 10px",
      padding: "14px 16px",
      boxShadow: "0 1px 4px rgba(0,0,0,0.07)",
      cursor: "pointer",
      transition: "transform 0.1s",
    },
    cardTop: {
      display: "flex",
      justifyContent: "space-between",
      alignItems: "flex-start",
      marginBottom: 6,
    },
    cardName: { fontSize: 15, fontWeight: 700, color: "#1E2A1A" },
    cardType: { fontSize: 11, color: "#888", marginTop: 2 },
    statusBadge: (status) => ({
      background: (STATUS_COLORS[status] || "#ddd") + "22",
      color: STATUS_COLORS[status] || "#888",
      borderRadius: 6,
      padding: "3px 8px",
      fontSize: 10,
      fontWeight: 700,
      whiteSpace: "nowrap",
    }),
    cardMeta: {
      display: "flex",
      gap: 10,
      flexWrap: "wrap",
      marginTop: 6,
    },
    metaItem: {
      fontSize: 11,
      color: "#666",
      display: "flex",
      alignItems: "center",
      gap: 3,
    },
    interestDot: (interest) => ({
      width: 7,
      height: 7,
      borderRadius: "50%",
      background: INTEREST_COLORS[interest] || "#ddd",
      display: "inline-block",
    }),
    fab: {
      position: "fixed",
      bottom: 24,
      right: 24,
      width: 56,
      height: 56,
      borderRadius: "50%",
      background: "#1E2A1A",
      color: "#fff",
      border: "none",
      fontSize: 26,
      cursor: "pointer",
      boxShadow: "0 4px 16px rgba(0,0,0,0.25)",
      display: "flex",
      alignItems: "center",
      justifyContent: "center",
      zIndex: 20,
    },
    empty: {
      textAlign: "center",
      padding: "60px 24px",
      color: "#aaa",
    },
    emptyIcon: { fontSize: 48, marginBottom: 12 },
    emptyText: { fontSize: 15, color: "#888", lineHeight: 1.5 },

    // FORM
    formWrap: {
      background: "#F2EDE6",
      minHeight: "100vh",
      paddingBottom: 100,
    },
    formHeader: {
      background: "#1E2A1A",
      padding: "14px 20px",
      display: "flex",
      alignItems: "center",
      gap: 12,
      position: "sticky",
      top: 0,
      zIndex: 10,
    },
    backBtn: {
      background: "transparent",
      border: "none",
      color: "#7A9A5A",
      fontSize: 22,
      cursor: "pointer",
      padding: 0,
      lineHeight: 1,
    },
    formTitle: { color: "#fff", fontSize: 16, fontWeight: 700 },
    section: {
      background: "#fff",
      borderRadius: 14,
      margin: "12px 16px 0",
      overflow: "hidden",
      boxShadow: "0 1px 4px rgba(0,0,0,0.06)",
    },
    sectionTitle: {
      background: "#1E2A1A",
      color: "#7A9A5A",
      fontSize: 10,
      fontWeight: 800,
      letterSpacing: 1,
      padding: "7px 16px",
    },
    fieldRow: {
      padding: "10px 16px",
      borderBottom: "1px solid #F2EDE6",
    },
    fieldLabel: {
      fontSize: 11,
      color: "#888",
      fontWeight: 600,
      marginBottom: 4,
      display: "block",
    },
    input: {
      width: "100%",
      border: "none",
      outline: "none",
      fontSize: 14,
      color: "#1E2A1A",
      background: "transparent",
      fontFamily: "inherit",
      padding: 0,
      boxSizing: "border-box",
    },
    select: {
      width: "100%",
      border: "none",
      outline: "none",
      fontSize: 14,
      color: "#1E2A1A",
      background: "transparent",
      fontFamily: "inherit",
      padding: 0,
      WebkitAppearance: "none",
      cursor: "pointer",
    },
    textarea: {
      width: "100%",
      border: "none",
      outline: "none",
      fontSize: 14,
      color: "#1E2A1A",
      background: "transparent",
      fontFamily: "inherit",
      padding: 0,
      resize: "none",
      minHeight: 60,
      boxSizing: "border-box",
    },
    saveBtn: {
      position: "fixed",
      bottom: 20,
      left: 16,
      right: 16,
      background: "#1E2A1A",
      color: "#fff",
      border: "none",
      borderRadius: 14,
      padding: "16px",
      fontSize: 15,
      fontWeight: 700,
      cursor: "pointer",
      zIndex: 20,
      transition: "background 0.2s",
    },
    saveBtnSaved: {
      background: "#10b981",
    },

    // DETAIL
    detailHeader: {
      background: "#1E2A1A",
      padding: "14px 20px",
      display: "flex",
      alignItems: "center",
      gap: 12,
    },
    detailName: { color: "#fff", fontSize: 17, fontWeight: 800, flex: 1 },
    editBtn: {
      background: "#7A9A5A",
      color: "#fff",
      border: "none",
      borderRadius: 8,
      padding: "7px 13px",
      fontSize: 12,
      fontWeight: 600,
      cursor: "pointer",
    },
    detailSection: {
      background: "#fff",
      borderRadius: 14,
      margin: "12px 16px 0",
      overflow: "hidden",
      boxShadow: "0 1px 4px rgba(0,0,0,0.06)",
    },
    detailRow: {
      display: "flex",
      justifyContent: "space-between",
      padding: "10px 16px",
      borderBottom: "1px solid #F2EDE6",
      alignItems: "center",
    },
    detailLbl: { fontSize: 12, color: "#888", fontWeight: 500 },
    detailVal: { fontSize: 13, color: "#1E2A1A", fontWeight: 600, textAlign: "right", maxWidth: "55%" },
    deleteBtn: {
      margin: "16px 16px 0",
      width: "calc(100% - 32px)",
      background: "#fff",
      color: "#ef4444",
      border: "1.5px solid #ef4444",
      borderRadius: 12,
      padding: "13px",
      fontSize: 13,
      fontWeight: 700,
      cursor: "pointer",
    },
  };

  const SECTIONS = [
    {
      title: "📍 ЛОКАЦІЯ",
      fields: ["name","type","address"],
    },
    {
      title: "👤 КОНТАКТ",
      fields: ["contact","phone"],
    },
    {
      title: "✅ ЧЕК-ЛІСТ",
      fields: ["traffic","competitor","space","power"],
    },
    {
      title: "🤝 ПЕРЕГОВОРИ",
      fields: ["interest","format","next","followup"],
    },
    {
      title: "📊 СТАТУС",
      fields: ["status","notes"],
    },
  ];

  // ─── LIST VIEW ────────────────────────────────────────────────────────────
  if (view === "list") return (
    <div style={s.app}>
      <div style={s.header}>
        <div>
          <div style={s.logoText}>☕ EasyKava</div>
          <div style={s.logoSub}>Польовий трекер локацій</div>
        </div>
        <button style={s.exportBtn} onClick={exportExcel}>
          📥 Excel
        </button>
      </div>

      {/* Stats */}
      <div style={s.statsRow}>
        {[
          { n: stats.total,   l: "Всього" },
          { n: stats.hot,     l: "🔥 Гарячих" },
          { n: stats.working, l: "🟡 В роботі" },
          { n: stats.deal,    l: "🟢 Договір" },
        ].map((s2, i) => (
          <div key={i} style={s.statBox}>
            <div style={s.statNum}>{s2.n}</div>
            <div style={s.statLbl}>{s2.l}</div>
          </div>
        ))}
      </div>

      {/* Filters */}
      <div style={s.filterRow}>
        {["all","🟡 В роботі","🟢 Договір","🔴 Холодний","⚫ Відмова"].map(f => (
          <button
            key={f}
            style={s.chip(filterStatus === f)}
            onClick={() => setFilterStatus(f)}
          >
            {f === "all" ? "Всі" : f}
          </button>
        ))}
      </div>

      {/* Cards */}
      <div style={{ paddingTop: 8 }}>
        {filtered.length === 0 ? (
          <div style={s.empty}>
            <div style={s.emptyIcon}>📍</div>
            <div style={s.emptyText}>
              {visits.length === 0
                ? "Ще немає записів.\nНатисни + щоб додати першу локацію."
                : "Немає локацій з таким статусом."}
            </div>
          </div>
        ) : filtered.map((v, i) => {
          const realIdx = visits.indexOf(v);
          return (
            <div key={i} style={s.visitCard} onClick={() => openDetail(realIdx)}>
              <div style={s.cardTop}>
                <div>
                  <div style={s.cardName}>{v.name || "Без назви"}</div>
                  <div style={s.cardType}>{v.type || "—"} · {v.date || ""}</div>
                </div>
                {v.status && <div style={s.statusBadge(v.status)}>{v.status}</div>}
              </div>
              <div style={s.cardMeta}>
                {v.contact && <div style={s.metaItem}>👤 {v.contact}</div>}
                {v.traffic && <div style={s.metaItem}>🚶 {v.traffic}/день</div>}
                {v.interest && (
                  <div style={s.metaItem}>
                    <span style={s.interestDot(v.interest)}/>
                    {v.interest}
                  </div>
                )}
                {v.format && <div style={s.metaItem}>💰 {v.format}</div>}
              </div>
              {v.next && (
                <div style={{ fontSize: 11, color: "#7A9A5A", marginTop: 6, fontWeight: 600 }}>
                  → {v.next}
                </div>
              )}
            </div>
          );
        })}
      </div>

      <button style={s.fab} onClick={openNew}>+</button>
    </div>
  );

  // ─── FORM VIEW ────────────────────────────────────────────────────────────
  if (view === "form") return (
    <div style={s.formWrap}>
      <div style={s.formHeader}>
        <button style={s.backBtn} onClick={() => setView("list")}>←</button>
        <div style={s.formTitle}>
          {editing !== null ? "Редагувати" : "Нова локація"}
        </div>
      </div>

      {/* Date */}
      <div style={s.section}>
        <div style={s.sectionTitle}>📅 ДАТА ВІЗИТУ</div>
        <div style={s.fieldRow}>
          <input
            type="date"
            style={s.input}
            value={form.date || ""}
            onChange={e => setForm(f => ({ ...f, date: e.target.value }))}
          />
        </div>
      </div>

      {SECTIONS.map(sec => (
        <div key={sec.title} style={s.section}>
          <div style={s.sectionTitle}>{sec.title}</div>
          {sec.fields.map((key, fi) => {
            const f = FIELDS[key];
            return (
              <div key={key} style={{ ...s.fieldRow, borderBottom: fi === sec.fields.length - 1 ? "none" : "1px solid #F2EDE6" }}>
                <label style={s.fieldLabel}>{f.label}</label>
                {f.type === "select" ? (
                  <select
                    style={s.select}
                    value={form[key] || ""}
                    onChange={e => setForm(fv => ({ ...fv, [key]: e.target.value }))}
                  >
                    <option value="">— оберіть —</option>
                    {f.options.map(o => <option key={o} value={o}>{o}</option>)}
                  </select>
                ) : f.type === "textarea" ? (
                  <textarea
                    style={s.textarea}
                    value={form[key] || ""}
                    placeholder={f.placeholder}
                    onChange={e => setForm(fv => ({ ...fv, [key]: e.target.value }))}
                  />
                ) : (
                  <input
                    type={f.type}
                    style={s.input}
                    value={form[key] || ""}
                    placeholder={f.placeholder}
                    onChange={e => setForm(fv => ({ ...fv, [key]: e.target.value }))}
                  />
                )}
              </div>
            );
          })}
        </div>
      ))}

      <button
        style={{ ...s.saveBtn, ...(saved ? s.saveBtnSaved : {}) }}
        onClick={saveForm}
      >
        {saved ? "✓ Збережено!" : "Зберегти запис"}
      </button>
    </div>
  );

  // ─── DETAIL VIEW ──────────────────────────────────────────────────────────
  if (view === "detail") {
    const v = visits[editing];
    if (!v) { setView("list"); return null; }
    return (
      <div style={s.formWrap}>
        <div style={s.detailHeader}>
          <button style={s.backBtn} onClick={() => setView("list")}>←</button>
          <div style={s.detailName}>{v.name || "Без назви"}</div>
          <button style={s.editBtn} onClick={() => openEdit(editing)}>✏️ Редагувати</button>
        </div>

        {/* Status badge big */}
        {v.status && (
          <div style={{ padding: "12px 16px 0" }}>
            <div style={{
              display: "inline-block",
              background: (STATUS_COLORS[v.status] || "#ddd") + "22",
              color: STATUS_COLORS[v.status] || "#888",
              borderRadius: 10,
              padding: "6px 14px",
              fontSize: 13,
              fontWeight: 700,
            }}>{v.status}</div>
          </div>
        )}

        {SECTIONS.map(sec => (
          <div key={sec.title} style={s.detailSection}>
            <div style={s.sectionTitle}>{sec.title}</div>
            {sec.fields.filter(k => v[k]).map((k, fi, arr) => (
              <div key={k} style={{ ...s.detailRow, borderBottom: fi === arr.length - 1 ? "none" : "1px solid #F2EDE6" }}>
                <div style={s.detailLbl}>{FIELDS[k].label}</div>
                <div style={s.detailVal}>{v[k]}</div>
              </div>
            ))}
          </div>
        ))}

        {v.next && (
          <div style={{ margin: "12px 16px 0", background: "#f0fdf4", borderRadius: 12, padding: "12px 16px" }}>
            <div style={{ fontSize: 10, color: "#7A9A5A", fontWeight: 800, marginBottom: 4 }}>НАСТУПНИЙ КРОК</div>
            <div style={{ fontSize: 14, color: "#1E2A1A", fontWeight: 600 }}>→ {v.next}</div>
            {v.followup && <div style={{ fontSize: 11, color: "#888", marginTop: 4 }}>📅 {v.followup}</div>}
          </div>
        )}

        <button style={s.deleteBtn} onClick={() => deleteVisit(editing)}>
          🗑 Видалити запис
        </button>

        <div style={{ height: 40 }} />
      </div>
    );
  }

  return null;
}
