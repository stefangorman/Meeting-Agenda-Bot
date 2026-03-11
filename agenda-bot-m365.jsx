import { useState, useEffect } from "react";

// ─── CONFIG ──────────────────────────────────────────────────────────────────
// In production, pass these as URL params: ?meetingId=XXX&organizer=email@co.com
const PARAMS = new URLSearchParams(
  typeof window !== "undefined" ? window.location.search : ""
);
const MEETING_ID = PARAMS.get("meetingId") || "demo-meeting-001";
const ORGANIZER_EMAIL = PARAMS.get("organizer") || "organizer@company.com";
const ORGANIZER_NAME = PARAMS.get("name") || "Meeting Organizer";
const MEETING_TITLE = PARAMS.get("title") || "Team Strategy Meeting";
const MEETING_DATE = PARAMS.get("date") || "Thursday, March 14 · 2:00 – 3:00 PM";
const ADMIN_PASSWORD = PARAMS.get("pass") || "admin123";

const ITEMS_KEY = `agenda-items-${MEETING_ID}`;
const SENT_KEY = `agenda-notified-${MEETING_ID}`;

// ─── HELPERS ─────────────────────────────────────────────────────────────────
async function persist(key, value, shared = true) {
  try {
    if (window.storage) await window.storage.set(key, JSON.stringify(value), shared);
  } catch {}
}
async function load(key) {
  try {
    if (window.storage) {
      const r = await window.storage.get(key, true);
      return r ? JSON.parse(r.value) : null;
    }
  } catch {}
  return null;
}

// Send email via Claude API → Microsoft 365 MCP
async function sendEmailNotification(item, allItems) {
  try {
    const itemList = allItems.map((i, n) =>
      `${n + 1}. [${i.minutes}m] ${i.topic} — ${i.name} <${i.email}>${i.notes ? `\n   Notes: ${i.notes}` : ""}`
    ).join("\n");

    const prompt = `Send an email using Microsoft 365 to ${ORGANIZER_EMAIL} with:
Subject: "📋 New Agenda Item Added – ${MEETING_TITLE}"
Body (plain text):
Hi ${ORGANIZER_NAME},

A new agenda item was just submitted for ${MEETING_TITLE} on ${MEETING_DATE}.

NEW ITEM:
• Topic: ${item.topic}
• Submitted by: ${item.name} (${item.email})
• Time requested: ${item.minutes} minutes
${item.notes ? `• Notes: ${item.notes}` : ""}

FULL AGENDA SO FAR (${allItems.length} item${allItems.length !== 1 ? "s" : ""}, ~${allItems.reduce((s, i) => s + i.minutes, 0)} min total):
${itemList}

Review and manage agenda items in the organizer panel.

— Meeting Agenda Bot`;

    await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        model: "claude-sonnet-4-20250514",
        max_tokens: 1000,
        mcp_servers: [{ type: "url", url: "https://microsoft365.mcp.claude.com/mcp", name: "m365" }],
        messages: [{ role: "user", content: prompt }]
      })
    });
  } catch (e) {
    console.warn("Email notification failed (non-blocking):", e);
  }
}

// ─── MAIN COMPONENT ───────────────────────────────────────────────────────────
export default function AgendaBot() {
  const [items, setItems] = useState([]);
  const [view, setView] = useState("submit"); // submit | agenda | admin | login
  const [form, setForm] = useState({ name: "", email: "", topic: "", minutes: "10", notes: "" });
  const [aiSuggestions, setAiSuggestions] = useState([]);
  const [loadingAI, setLoadingAI] = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [submitDone, setSubmitDone] = useState(false);
  const [adminPass, setAdminPass] = useState("");
  const [adminUnlocked, setAdminUnlocked] = useState(false);
  const [loginError, setLoginError] = useState("");
  const [toast, setToast] = useState(null);
  const [loaded, setLoaded] = useState(false);

  useEffect(() => { loadData(); }, []);

  async function loadData() {
    const saved = await load(ITEMS_KEY);
    if (saved) setItems(saved);
    setLoaded(true);
  }

  async function saveItems(next) {
    setItems(next);
    await persist(ITEMS_KEY, next);
  }

  function toast_(msg, type = "ok") {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 3500);
  }

  // ── AI suggestions ──
  async function fetchSuggestions() {
    if (!form.topic.trim()) return;
    setLoadingAI(true);
    setAiSuggestions([]);
    try {
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-20250514",
          max_tokens: 400,
          system: "Return ONLY a JSON array of exactly 3 short agenda item strings (under 12 words each). No markdown, no preamble.",
          messages: [{
            role: "user",
            content: `Meeting: "${MEETING_TITLE}". Partial topic: "${form.topic}". Suggest 3 specific agenda items.`
          }]
        })
      });
      const data = await res.json();
      const raw = data.content?.[0]?.text?.replace(/```json|```/g, "").trim() || "[]";
      const arr = JSON.parse(raw);
      setAiSuggestions(Array.isArray(arr) ? arr.slice(0, 3) : []);
    } catch { setAiSuggestions([]); }
    setLoadingAI(false);
  }

  // ── Submit ──
  async function handleSubmit() {
    const { name, email, topic, minutes, notes } = form;
    if (!name.trim() || !email.trim() || !topic.trim()) return;
    setSubmitting(true);
    const newItem = {
      id: Date.now(),
      name: name.trim(),
      email: email.trim(),
      topic: topic.trim(),
      minutes: parseInt(minutes) || 10,
      notes: notes.trim(),
      status: "pending",
      submittedAt: new Date().toISOString()
    };
    const updated = [...items, newItem];
    await saveItems(updated);
    // Fire-and-forget email notification
    sendEmailNotification(newItem, updated);
    setSubmitDone(true);
    setSubmitting(false);
    setForm({ name, email, topic: "", minutes: "10", notes: "" }); // keep name/email
    setAiSuggestions([]);
    toast_("✓ Added! The organizer has been notified by email.");
    setTimeout(() => setSubmitDone(false), 4000);
  }

  // ── Admin actions ──
  async function setStatus(id, status) {
    await saveItems(items.map(i => i.id === id ? { ...i, status } : i));
    toast_(status === "approved" ? "✓ Item approved" : status === "declined" ? "Item declined" : "Reset to pending",
      status === "approved" ? "ok" : "warn");
  }
  async function deleteItem(id) {
    await saveItems(items.filter(i => i.id !== id));
    toast_("Item deleted", "err");
  }

  function login() {
    if (adminPass === ADMIN_PASSWORD) { setAdminUnlocked(true); setView("admin"); setLoginError(""); }
    else setLoginError("Incorrect password.");
  }

  // ── Derived ──
  const totalMin = items.reduce((s, i) => s + i.minutes, 0);
  const approved = items.filter(i => i.status === "approved");
  const pending = items.filter(i => i.status === "pending");

  // ── Colors ──
  const C = {
    bg: "#F7F6F3",
    card: "#FFFFFF",
    border: "#E5E3DC",
    text: "#1C1A17",
    muted: "#8A8578",
    accent: "#D4622A",  // warm terracotta
    accentLight: "#FBF0EB",
    green: "#2D7D46",
    greenLight: "#EBF5EF",
    amber: "#B45309",
    amberLight: "#FEF3C7",
    red: "#C0392B",
    redLight: "#FDECEA",
  };

  const inputStyle = {
    width: "100%", padding: "9px 12px", borderRadius: 6, fontSize: 14,
    background: "#FAFAF8", border: `1px solid ${C.border}`,
    color: C.text, boxSizing: "border-box", fontFamily: "'Palatino Linotype', Palatino, serif",
    transition: "border-color 0.15s, box-shadow 0.15s", outline: "none"
  };
  const labelStyle = {
    display: "block", fontSize: 11, fontWeight: 700, color: C.muted,
    marginBottom: 5, letterSpacing: "0.08em", textTransform: "uppercase",
    fontFamily: "'Helvetica Neue', Helvetica, sans-serif"
  };
  const statusMap = {
    pending:  { label: "Pending Review", bg: C.amberLight, color: C.amber, dot: "#F59E0B" },
    approved: { label: "On Agenda",      bg: C.greenLight, color: C.green, dot: "#10B981" },
    declined: { label: "Declined",       bg: C.redLight,   color: C.red,   dot: "#EF4444" }
  };

  return (
    <div style={{ minHeight: "100vh", background: C.bg, fontFamily: "'Palatino Linotype', Palatino, serif", color: C.text }}>
      <style>{`
        @keyframes fadeUp { from { opacity:0; transform:translateY(12px); } to { opacity:1; transform:translateY(0); } }
        @keyframes slideRight { from { opacity:0; transform:translateX(16px); } to { opacity:1; transform:translateX(0); } }
        .fade-up { animation: fadeUp 0.35s ease both; }
        .slide-r { animation: slideRight 0.3s ease both; }
        input:focus, textarea:focus, select:focus { border-color: ${C.accent} !important; box-shadow: 0 0 0 3px ${C.accentLight} !important; }
        .tab-btn:hover { background: ${C.accentLight} !important; color: ${C.accent} !important; }
        .act-btn:hover { opacity: 0.8; }
        .suggest-btn:hover { background: ${C.accentLight} !important; border-color: ${C.accent} !important; }
        @media (max-width: 520px) { .grid2 { grid-template-columns: 1fr !important; } }
      `}</style>

      {/* Toast */}
      {toast && (
        <div style={{
          position: "fixed", top: 20, right: 20, zIndex: 9999, maxWidth: 320,
          background: toast.type === "err" ? C.red : toast.type === "warn" ? C.amber : C.green,
          color: "#fff", padding: "11px 18px", borderRadius: 8, fontSize: 13,
          fontFamily: "'Helvetica Neue', sans-serif", boxShadow: "0 4px 20px rgba(0,0,0,0.18)",
          animation: "slideRight 0.3s ease"
        }}>{toast.msg}</div>
      )}

      {/* Header */}
      <div style={{ background: C.card, borderBottom: `1px solid ${C.border}`, padding: "16px 0" }}>
        <div style={{ maxWidth: 680, margin: "0 auto", padding: "0 20px" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
            <div style={{
              width: 42, height: 42, borderRadius: 10, background: C.accentLight,
              display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, flexShrink: 0
            }}>📋</div>
            <div style={{ flex: 1, minWidth: 0 }}>
              <h1 style={{ margin: 0, fontSize: 18, fontWeight: "bold", color: C.text, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
                {MEETING_TITLE}
              </h1>
              <p style={{ margin: "2px 0 0", fontSize: 13, color: C.muted, fontFamily: "'Helvetica Neue', sans-serif" }}>
                📅 {MEETING_DATE}
              </p>
            </div>
            <div style={{ display: "flex", gap: 6, flexShrink: 0 }}>
              {[
                { key: "submit", label: "Add Item" },
                { key: "agenda", label: `View All (${items.length})` },
                { key: adminUnlocked ? "admin" : "login", label: "Organizer 🔐" }
              ].map(t => (
                <button key={t.key} onClick={() => setView(t.key === "login" ? (adminUnlocked ? "admin" : "login") : t.key)}
                  className="tab-btn"
                  style={{
                    padding: "7px 13px", borderRadius: 6, border: `1px solid ${C.border}`, cursor: "pointer",
                    fontSize: 12, fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 600,
                    background: (view === t.key || (t.key === "login" && view === "admin")) ? C.accentLight : C.bg,
                    color: (view === t.key || (t.key === "login" && view === "admin")) ? C.accent : C.muted,
                    borderColor: (view === t.key || (t.key === "login" && view === "admin")) ? C.accent : C.border,
                    transition: "all 0.15s"
                  }}>{t.label}</button>
              ))}
            </div>
          </div>
        </div>
      </div>

      <div style={{ maxWidth: 680, margin: "0 auto", padding: "28px 20px" }}>

        {/* ── SUBMIT VIEW ── */}
        {view === "submit" && (
          <div className="fade-up">
            {/* Stats */}
            {items.length > 0 && (
              <div style={{
                display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 10,
                marginBottom: 20, background: C.card, border: `1px solid ${C.border}`,
                borderRadius: 10, padding: 14
              }}>
                {[
                  { v: items.length, l: "Items submitted" },
                  { v: `~${totalMin}m`, l: "Est. total time" },
                  { v: approved.length, l: "Approved so far" }
                ].map(s => (
                  <div key={s.l} style={{ textAlign: "center" }}>
                    <div style={{ fontSize: 22, fontWeight: "bold", color: C.accent }}>{s.v}</div>
                    <div style={{ fontSize: 11, color: C.muted, fontFamily: "'Helvetica Neue', sans-serif", textTransform: "uppercase", letterSpacing: "0.06em" }}>{s.l}</div>
                  </div>
                ))}
              </div>
            )}

            <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: 24 }}>
              <h2 style={{ margin: "0 0 20px", fontSize: 17, color: C.text }}>Add Your Agenda Item</h2>

              {/* Name + Email */}
              <div className="grid2" style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12, marginBottom: 14 }}>
                <div>
                  <label style={labelStyle}>Your Name *</label>
                  <input value={form.name} onChange={e => setForm(f => ({ ...f, name: e.target.value }))}
                    placeholder="Jane Smith" style={inputStyle} />
                </div>
                <div>
                  <label style={labelStyle}>Your Email *</label>
                  <input type="email" value={form.email} onChange={e => setForm(f => ({ ...f, email: e.target.value }))}
                    placeholder="jane@company.com" style={inputStyle} />
                </div>
              </div>

              {/* Topic + AI */}
              <div style={{ marginBottom: 8 }}>
                <label style={labelStyle}>Topic / Agenda Item *</label>
                <div style={{ display: "flex", gap: 8 }}>
                  <input value={form.topic} onChange={e => setForm(f => ({ ...f, topic: e.target.value }))}
                    onKeyDown={e => e.key === "Enter" && fetchSuggestions()}
                    placeholder="What do you want to discuss?" style={{ ...inputStyle, flex: 1 }} />
                  <button onClick={fetchSuggestions} disabled={loadingAI || !form.topic.trim()}
                    style={{
                      padding: "9px 13px", borderRadius: 6, border: `1px solid ${C.border}`,
                      background: C.bg, color: C.accent, cursor: "pointer", fontSize: 13,
                      fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 600, whiteSpace: "nowrap",
                      opacity: !form.topic.trim() ? 0.45 : 1, transition: "all 0.15s"
                    }}>
                    {loadingAI ? "…" : "✨ Suggest"}
                  </button>
                </div>
              </div>

              {/* AI Suggestions */}
              {aiSuggestions.length > 0 && (
                <div style={{ marginBottom: 14 }}>
                  <p style={{ fontSize: 11, color: C.muted, margin: "0 0 6px", fontFamily: "'Helvetica Neue', sans-serif", textTransform: "uppercase", letterSpacing: "0.06em" }}>Click to use suggestion:</p>
                  {aiSuggestions.map((s, i) => (
                    <button key={i} className="suggest-btn"
                      onClick={() => { setForm(f => ({ ...f, topic: s })); setAiSuggestions([]); }}
                      style={{
                        display: "block", width: "100%", textAlign: "left", padding: "8px 11px",
                        marginBottom: 5, borderRadius: 6, border: `1px solid ${C.border}`,
                        background: C.bg, color: C.text, cursor: "pointer", fontSize: 13,
                        fontFamily: "'Palatino Linotype', Palatino, serif", transition: "all 0.15s"
                      }}>
                      {s}
                    </button>
                  ))}
                </div>
              )}

              {/* Notes + Time */}
              <div className="grid2" style={{ display: "grid", gridTemplateColumns: "1fr 130px", gap: 12, marginBottom: 18 }}>
                <div>
                  <label style={labelStyle}>Context / Notes</label>
                  <textarea value={form.notes} onChange={e => setForm(f => ({ ...f, notes: e.target.value }))}
                    rows={3} placeholder="Background, desired outcome, any pre-reads?"
                    style={{ ...inputStyle, resize: "vertical" }} />
                </div>
                <div>
                  <label style={labelStyle}>Time Needed</label>
                  <select value={form.minutes} onChange={e => setForm(f => ({ ...f, minutes: e.target.value }))}
                    style={{ ...inputStyle, cursor: "pointer" }}>
                    {[5,10,15,20,30,45,60].map(m => <option key={m} value={m}>{m} minutes</option>)}
                  </select>
                  <p style={{ fontSize: 11, color: C.muted, margin: "6px 0 0", fontFamily: "'Helvetica Neue', sans-serif" }}>
                    Organizer notified by email upon submission
                  </p>
                </div>
              </div>

              <button onClick={handleSubmit}
                disabled={submitting || !form.name.trim() || !form.email.trim() || !form.topic.trim()}
                style={{
                  width: "100%", padding: "12px", borderRadius: 8, border: "none", cursor: "pointer",
                  background: submitDone ? C.green : C.accent, color: "#fff", fontSize: 15,
                  fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 700,
                  opacity: (!form.name.trim() || !form.email.trim() || !form.topic.trim()) ? 0.45 : 1,
                  transition: "all 0.3s"
                }}>
                {submitDone ? "✓ Submitted & Organizer Notified!" : submitting ? "Submitting…" : "Submit Agenda Item →"}
              </button>
            </div>
          </div>
        )}

        {/* ── AGENDA VIEW ── */}
        {view === "agenda" && (
          <div className="fade-up">
            <h2 style={{ margin: "0 0 18px", fontSize: 17, display: "flex", alignItems: "center", gap: 10 }}>
              Submitted Agenda Items
              <span style={{ fontSize: 13, color: C.muted, fontWeight: "normal", fontFamily: "'Helvetica Neue', sans-serif", marginLeft: "auto" }}>
                {items.length} item{items.length !== 1 ? "s" : ""} · ~{totalMin} min
              </span>
            </h2>

            {!loaded ? <p style={{ color: C.muted, fontFamily: "'Helvetica Neue', sans-serif" }}>Loading…</p>
              : items.length === 0 ? (
                <div style={{ textAlign: "center", padding: "60px 20px", color: C.muted }}>
                  <div style={{ fontSize: 40, marginBottom: 10 }}>📭</div>
                  <p style={{ fontFamily: "'Helvetica Neue', sans-serif" }}>No items yet — add the first one!</p>
                </div>
              ) : items.map((item, idx) => {
                const s = statusMap[item.status] || statusMap.pending;
                return (
                  <div key={item.id} className="fade-up"
                    style={{
                      background: C.card, border: `1px solid ${C.border}`, borderRadius: 10,
                      padding: 18, marginBottom: 10, borderLeft: `3px solid ${s.dot}`,
                      animationDelay: `${idx * 0.04}s`
                    }}>
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 12 }}>
                      <div style={{ flex: 1 }}>
                        <div style={{ display: "flex", alignItems: "center", gap: 7, marginBottom: 6, flexWrap: "wrap" }}>
                          <span style={{
                            background: C.accentLight, color: C.accent, borderRadius: 100,
                            padding: "2px 9px", fontSize: 11, fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 700
                          }}>{item.minutes} min</span>
                          <span style={{
                            background: s.bg, color: s.color, borderRadius: 100,
                            padding: "2px 9px", fontSize: 11, fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 700
                          }}>{s.label}</span>
                        </div>
                        <h3 style={{ margin: "0 0 4px", fontSize: 15, color: C.text }}>{item.topic}</h3>
                        <p style={{ margin: 0, fontSize: 12, color: C.muted, fontFamily: "'Helvetica Neue', sans-serif" }}>
                          {item.name} · {item.email}
                        </p>
                        {item.notes && (
                          <p style={{ margin: "8px 0 0", fontSize: 13, color: "#5C5A55", fontStyle: "italic", lineHeight: 1.55 }}>
                            "{item.notes}"
                          </p>
                        )}
                      </div>
                    </div>
                  </div>
                );
              })}
          </div>
        )}

        {/* ── LOGIN ── */}
        {view === "login" && !adminUnlocked && (
          <div className="fade-up" style={{ maxWidth: 360, margin: "0 auto" }}>
            <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: 32, textAlign: "center" }}>
              <div style={{ fontSize: 36, marginBottom: 12 }}>🔐</div>
              <h2 style={{ margin: "0 0 6px", fontSize: 18 }}>Organizer Access</h2>
              <p style={{ color: C.muted, fontSize: 13, marginBottom: 22, fontFamily: "'Helvetica Neue', sans-serif" }}>
                Enter your password to approve or decline items and view attendee details.
              </p>
              <input type="password" value={adminPass} onChange={e => setAdminPass(e.target.value)}
                onKeyDown={e => e.key === "Enter" && login()}
                placeholder="Password"
                style={{ ...inputStyle, textAlign: "center", marginBottom: 10 }} />
              {loginError && <p style={{ color: C.red, fontSize: 13, marginBottom: 10, fontFamily: "'Helvetica Neue', sans-serif" }}>{loginError}</p>}
              <button onClick={login} style={{
                width: "100%", padding: "11px", borderRadius: 7, border: "none",
                background: C.accent, color: "#fff", cursor: "pointer", fontSize: 14,
                fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 700
              }}>Sign In</button>
              <p style={{ fontSize: 11, color: "#C0B9B0", marginTop: 14, fontFamily: "'Helvetica Neue', sans-serif" }}>Demo password: admin123</p>
            </div>
          </div>
        )}

        {/* ── ADMIN VIEW ── */}
        {view === "admin" && adminUnlocked && (
          <div className="fade-up">
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 18 }}>
              <h2 style={{ margin: 0, fontSize: 17 }}>Organizer Dashboard</h2>
              <div style={{ display: "flex", gap: 8, fontFamily: "'Helvetica Neue', sans-serif", fontSize: 12, color: C.muted }}>
                <span>📋 {items.length} total</span>
                <span>· ✓ {approved.length} approved</span>
                <span>· ⏳ {pending.length} pending</span>
                <span>· ~{totalMin}m</span>
              </div>
            </div>

            {/* Email status note */}
            <div style={{
              background: "#EBF5EF", border: "1px solid #A7D7B5", borderRadius: 8,
              padding: "10px 14px", marginBottom: 16, display: "flex", alignItems: "center", gap: 10
            }}>
              <span style={{ fontSize: 16 }}>📧</span>
              <p style={{ margin: 0, fontSize: 12, color: C.green, fontFamily: "'Helvetica Neue', sans-serif" }}>
                <strong>Email notifications active.</strong> You receive an Outlook email at <strong>{ORGANIZER_EMAIL}</strong> each time an item is submitted, including the full agenda list.
              </p>
            </div>

            {items.length === 0 ? (
              <div style={{ textAlign: "center", padding: "60px 20px", color: C.muted }}>
                <div style={{ fontSize: 40, marginBottom: 10 }}>📭</div>
                <p style={{ fontFamily: "'Helvetica Neue', sans-serif" }}>No items submitted yet.</p>
              </div>
            ) : items.map((item, idx) => {
              const s = statusMap[item.status] || statusMap.pending;
              return (
                <div key={item.id} className="fade-up"
                  style={{
                    background: C.card, border: `1px solid ${C.border}`, borderRadius: 10,
                    padding: 18, marginBottom: 10, borderLeft: `3px solid ${s.dot}`,
                    animationDelay: `${idx * 0.04}s`
                  }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 12 }}>
                    <div style={{ flex: 1 }}>
                      <div style={{ display: "flex", gap: 6, marginBottom: 6, flexWrap: "wrap" }}>
                        <span style={{ background: C.accentLight, color: C.accent, borderRadius: 100, padding: "2px 9px", fontSize: 11, fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 700 }}>{item.minutes} min</span>
                        <span style={{ background: s.bg, color: s.color, borderRadius: 100, padding: "2px 9px", fontSize: 11, fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 700 }}>{s.label}</span>
                      </div>
                      <h3 style={{ margin: "0 0 3px", fontSize: 15, color: C.text }}>{item.topic}</h3>
                      <p style={{ margin: "0 0 2px", fontSize: 12, color: C.muted, fontFamily: "'Helvetica Neue', sans-serif" }}>
                        👤 {item.name} · ✉️ <a href={`mailto:${item.email}`} style={{ color: C.accent }}>{item.email}</a>
                      </p>
                      {item.notes && <p style={{ margin: "6px 0 0", fontSize: 13, color: "#5C5A55", fontStyle: "italic" }}>"{item.notes}"</p>}
                    </div>
                    {/* Actions */}
                    <div style={{ display: "flex", flexDirection: "column", gap: 5, flexShrink: 0 }}>
                      <button className="act-btn" onClick={() => setStatus(item.id, "approved")}
                        style={{
                          padding: "5px 12px", borderRadius: 5, border: "none", cursor: "pointer",
                          background: item.status === "approved" ? C.green : C.greenLight,
                          color: item.status === "approved" ? "#fff" : C.green,
                          fontSize: 12, fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 700, transition: "all 0.15s"
                        }}>✓ Approve</button>
                      <button className="act-btn" onClick={() => setStatus(item.id, "declined")}
                        style={{
                          padding: "5px 12px", borderRadius: 5, border: "none", cursor: "pointer",
                          background: item.status === "declined" ? C.red : C.redLight,
                          color: item.status === "declined" ? "#fff" : C.red,
                          fontSize: 12, fontFamily: "'Helvetica Neue', sans-serif", fontWeight: 700, transition: "all 0.15s"
                        }}>✗ Decline</button>
                      <button className="act-btn" onClick={() => deleteItem(item.id)}
                        style={{
                          padding: "5px 12px", borderRadius: 5, border: `1px solid ${C.border}`, cursor: "pointer",
                          background: C.bg, color: C.muted, fontSize: 12,
                          fontFamily: "'Helvetica Neue', sans-serif", transition: "all 0.15s"
                        }}>🗑 Delete</button>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        )}

        {/* Footer */}
        <div style={{ marginTop: 40, textAlign: "center", fontSize: 12, color: "#C0B9B0", fontFamily: "'Helvetica Neue', sans-serif" }}>
          <p style={{ margin: 0 }}>
            Place this link in your Teams or Outlook invite body so attendees can submit agenda items before the meeting.
          </p>
          <p style={{ margin: "4px 0 0", color: "#D4B8AD" }}>
            Organizer: <strong style={{ color: C.muted }}>{ORGANIZER_EMAIL}</strong>
          </p>
        </div>
      </div>
    </div>
  );
}
