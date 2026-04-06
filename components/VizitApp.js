'use client';
import { useState, useEffect, useRef, useCallback } from "react";

const FIREBASE_CONFIG = {
  apiKey: "AIzaSyDlTt2VV6xpTHRk1wKrCY0s7Dq_aGwj3wo",
  authDomain: "thoracic-surgery-vizit-ilhan.firebaseapp.com",
  projectId: "thoracic-surgery-vizit-ilhan",
  storageBucket: "thoracic-surgery-vizit-ilhan.firebasestorage.app",
  messagingSenderId: "917345535112",
  appId: "1:917345535112:web:541132d59c6eb916f28b3d"
};

const TASKS = [
  { id: "taburcu_devir", label: "Taburcu / Devir", icon: "🚪", color: "#2563eb" },
  { id: "dren_sonlandir", label: "Dren Sonlandır", icon: "✂️", color: "#dc2626" },
  { id: "dren_film_taburcu", label: "Dren Son + Film + Taburcu", icon: "📋", color: "#7c3aed" },
  { id: "konsultasyon", label: "Konsültasyon İste", icon: "📞", color: "#0891b2", hasInput: true, inputLabel: "Bölüm" },
  { id: "antibiyotik", label: "Antibiyotik Değiştir", icon: "💊", color: "#ea580c", hasInput: true, inputLabel: "Detay" },
  { id: "preop", label: "Pre-op Hazırla", icon: "🔧", color: "#4f46e5" },
  { id: "dren_gerilet", label: "Dren Gerilet", icon: "⬅️", color: "#0d9488" },
  { id: "dren_yika", label: "Dren Yıka", icon: "💧", color: "#2563eb" },
  { id: "otolog_plor", label: "Otolog Plöredez", icon: "🩸", color: "#be123c" },
  { id: "talk_plor", label: "Talk Plöredez", icon: "⚪", color: "#64748b" },
  { id: "diger", label: "Diğer", icon: "📝", color: "#71717a", hasInput: true, inputLabel: "Açıklama" },
];

function loadScript(src) {
  return new Promise((resolve, reject) => {
    if (document.querySelector(`script[src="${src}"]`)) { resolve(); return; }
    const s = document.createElement("script");
    s.src = src;
    s.onload = resolve;
    s.onerror = reject;
    document.head.appendChild(s);
  });
}

function useFirebase() {
  const [db, setDb] = useState(null);
  const [ready, setReady] = useState(false);
  const [error, setError] = useState(null);

  useEffect(() => {
    (async () => {
      try {
        if (!window.firebase) {
          await loadScript("https://www.gstatic.com/firebasejs/10.12.0/firebase-app-compat.js");
          await loadScript("https://www.gstatic.com/firebasejs/10.12.0/firebase-firestore-compat.js");
          await loadScript("https://www.gstatic.com/firebasejs/10.12.0/firebase-auth-compat.js");
        }
        if (!window.firebase.apps.length) window.firebase.initializeApp(FIREBASE_CONFIG);
        await window.firebase.auth().signInAnonymously();
        setDb(window.firebase.firestore());
        setReady(true);
      } catch (err) {
        setError(err.message);
        setReady(true);
      }
    })();
  }, []);
  return { db, ready, error };
}

function useClinicData(db, clinicCode) {
  const [patients, setPatients] = useState([]);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    if (!db || !clinicCode) { setLoading(false); return; }
    const unsub = db.collection("clinics").doc(clinicCode).collection("patients")
      .orderBy("bed")
      .onSnapshot(snap => {
        setPatients(snap.docs.map(d => ({ id: d.id, ...d.data() })));
        setLoading(false);
      }, () => setLoading(false));
    return () => unsub();
  }, [db, clinicCode]);

  const addPatient = useCallback(async (data) => {
    if (!db || !clinicCode) return;
    await db.collection("clinics").doc(clinicCode).collection("patients").add({ ...data, tasks: [], done: false, createdAt: new Date().toISOString() });
  }, [db, clinicCode]);

  const updatePatient = useCallback(async (id, data) => {
    if (!db || !clinicCode) return;
    await db.collection("clinics").doc(clinicCode).collection("patients").doc(id).update(data);
  }, [db, clinicCode]);

  const removePatient = useCallback(async (id) => {
    if (!db || !clinicCode) return;
    await db.collection("clinics").doc(clinicCode).collection("patients").doc(id).delete();
  }, [db, clinicCode]);

  const importPatients = useCallback(async (imported) => {
    if (!db || !clinicCode) return;
    const batch = db.batch();
    const colRef = db.collection("clinics").doc(clinicCode).collection("patients");
    for (const imp of imported) {
      const existing = patients.find(p => p.bed === imp.bed);
      if (existing) {
        batch.update(colRef.doc(existing.id), {
          name: imp.name, diagnosis: imp.diagnosis, surgery: imp.surgery,
          dren: imp.dren, lab: imp.lab, ab: imp.ab, pday: imp.pday,
          kons: imp.kons, whose: imp.whose, age: imp.age,
          notes: imp.notes || existing.notes || "",
        });
      } else {
        batch.set(colRef.doc(), { ...imp, tasks: [], done: false, createdAt: new Date().toISOString() });
      }
    }
    await batch.commit();
  }, [db, clinicCode, patients]);

  return { patients, loading, addPatient, updatePatient, removePatient, importPatients };
}

function parseExcel(buffer) {
  const XLSX = window.XLSX;
  if (!XLSX) throw new Error("XLSX yüklenemedi");
  const wb = XLSX.read(buffer, { type: "array", cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
  const patients = [];
  let section = "";
  const fmt = v => {
    if (v === "" || v === null || v === undefined) return "-";
    if (v instanceof Date) return v.toLocaleDateString("tr-TR");
    return String(v);
  };
  const labFmt = v => {
    if (v === "" || v === null || v === undefined) return "-";
    if (v instanceof Date) return "-";
    if (typeof v === "number") return v % 1 === 0 ? String(v) : v.toFixed(2).replace(/\.?0+$/, "");
    return String(v).trim() || "-";
  };
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length === 0) continue;
    const c0 = String(row[0] || "").trim();
    if (c0.includes("KORİDOR") || c0.includes("KLİNİĞİ")) { section = c0; continue; }
    if (c0 === "YATAK NO" || c0 === "") continue;
    if (["Hemşire","Sorumlu","Prof.","Klinik Eğitim"].some(x => c0.includes(x))) continue;
    const protNo = String(row[1] || "").trim();
    const name = String(row[4] || "").trim();
    if (!protNo && !name) continue;
    patients.push({
      bed: c0, name, age: row[3] ? String(row[3]) : "",
      diagnosis: String(row[5] || "").trim(), surgery: String(row[6] || "").trim(),
      pday: String(row[7] || "").trim(), dren: String(row[8] || "").trim(),
      kons: String(row[9] || "").trim(),
      lab: { hb: labFmt(row[10]), wbc: labFmt(row[11]), crp: labFmt(row[12]), proc: labFmt(row[13]) },
      ab: String(row[14] || "").trim(), notes: String(row[15] || "").trim(),
      whose: String(row[16] || "").trim(), section,
    });
  }
  return patients;
}

export default function VizitApp() {
  const { db, ready, error: fbError } = useFirebase();
  const [clinicCode, setClinicCode] = useState("");
  const [codeInput, setCodeInput] = useState("");
  const [userName, setUserName] = useState("");
  const [nameInput, setNameInput] = useState("");
  const [authed, setAuthed] = useState(false);
  const [mounted, setMounted] = useState(false);

  useEffect(() => {
    const code = localStorage.getItem("vizit-clinic-code") || "";
    const name = localStorage.getItem("vizit-user-name") || "";
    setClinicCode(code);
    setUserName(name);
    if (code && name) setAuthed(true);
    setMounted(true);
  }, []);

  const handleLogin = () => {
    if (!codeInput.trim() || !nameInput.trim()) return;
    const code = codeInput.trim().toLowerCase().replace(/\s+/g, "-");
    const name = nameInput.trim();
    localStorage.setItem("vizit-clinic-code", code);
    localStorage.setItem("vizit-user-name", name);
    setClinicCode(code); setUserName(name); setAuthed(true);
  };

  const handleLogout = () => {
    localStorage.removeItem("vizit-clinic-code");
    localStorage.removeItem("vizit-user-name");
    setClinicCode(""); setUserName(""); setAuthed(false); setCodeInput(""); setNameInput("");
  };

  if (!mounted) return null;

  if (!ready) return (
    <div style={S.loadWrap}>
      <style>{globalCSS}</style>
      <div style={{ fontSize: 40, marginBottom: 12 }}>🏥</div>
      <p style={{ color: "#94a3b8", fontFamily: F }}>Yükleniyor...</p>
    </div>
  );

  if (fbError) return (
    <div style={S.loadWrap}>
      <style>{globalCSS}</style>
      <div style={{ fontSize: 48, marginBottom: 16 }}>❌</div>
      <p style={{ color: "#fca5a5", fontFamily: F, textAlign: "center", padding: "0 24px" }}>Bağlantı hatası:<br/>{fbError}</p>
    </div>
  );

  if (!authed) return (
    <div style={S.loadWrap}>
      <style>{globalCSS}</style>
      <div style={{ width: "100%", maxWidth: 360, padding: "0 24px" }}>
        <div style={{ textAlign: "center", marginBottom: 32 }}>
          <div style={{ fontSize: 48, marginBottom: 8 }}>🏥</div>
          <h1 style={{ ...S.title, fontSize: 28, marginBottom: 4 }}>Vizit</h1>
          <p style={S.subtitle}>Göğüs Cerrahisi Kliniği</p>
        </div>
        <div style={S.ig}>
          <label style={S.il}>Klinik Kodu</label>
          <input style={S.inp} value={codeInput} onChange={e => setCodeInput(e.target.value)}
            placeholder="Örn: gogus-cerrahi" onKeyDown={e => e.key === "Enter" && handleLogin()} />
          <p style={{ fontSize: 11, color: "#64748b", marginTop: 4 }}>Aynı kodu giren herkes aynı listeyi görür</p>
        </div>
        <div style={S.ig}>
          <label style={S.il}>Senin Adın</label>
          <input style={S.inp} value={nameInput} onChange={e => setNameInput(e.target.value)}
            placeholder="Örn: Dr. İlhan" onKeyDown={e => e.key === "Enter" && handleLogin()} />
        </div>
        <button style={{ ...S.primBtn, opacity: codeInput.trim() && nameInput.trim() ? 1 : 0.4 }}
          onClick={handleLogin} disabled={!codeInput.trim() || !nameInput.trim()}>Giriş</button>
      </div>
    </div>
  );

  return <MainApp db={db} clinicCode={clinicCode} userName={userName} onLogout={handleLogout} />;
}

function MainApp({ db, clinicCode, userName, onLogout }) {
  const { patients, loading, addPatient, updatePatient, removePatient, importPatients } = useClinicData(db, clinicCode);
  const [view, setView] = useState("list");
  const [selId, setSelId] = useState(null);
  const [newBed, setNewBed] = useState("");
  const [newName, setNewName] = useState("");
  const [showConfirm, setShowConfirm] = useState(null);
  const [importing, setImporting] = useState(false);
  const [importMsg, setImportMsg] = useState("");
  const [xlsxReady, setXlsxReady] = useState(false);
  const [filter, setFilter] = useState("all");
  const [showMenu, setShowMenu] = useState(false);
  const [noteVal, setNoteVal] = useState("");
  const [editing, setEditing] = useState(false);
  const [editForm, setEditForm] = useState({});
  const [editingField, setEditingField] = useState(null);
  const fileRef = useRef(null);

  const selPat = patients.find(p => p.id === selId) || null;

  useEffect(() => {
    if (window.XLSX) { setXlsxReady(true); return; }
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.onload = () => setXlsxReady(true);
    document.head.appendChild(s);
  }, []);

  // Sync note value when patient changes
  useEffect(() => {
    if (selPat) setNoteVal(selPat.notes || "");
  }, [selId, selPat?.notes]);

  const handleImport = async (e) => {
    const file = e.target.files?.[0]; if (!file) return;
    setImporting(true); setImportMsg("");
    try {
      const buf = await file.arrayBuffer();
      const pts = parseExcel(buf);
      await importPatients(pts);
      setImportMsg(`${pts.length} hasta import edildi`);
      setTimeout(() => setImportMsg(""), 3000);
    } catch (err) { setImportMsg("Hata: " + err.message); }
    setImporting(false); e.target.value = "";
  };

  const handleAdd = async () => {
    if (!newBed.trim()) return;
    await addPatient({ bed: newBed.trim(), name: newName.trim(), diagnosis: "", surgery: "", dren: "", lab: {}, ab: "", notes: "", pday: "", kons: "", whose: "", age: "" });
    setNewBed(""); setNewName(""); setView("list");
  };

  const toggleTask = async (patientId, taskId) => {
    const p = patients.find(x => x.id === patientId); if (!p) return;
    const tasks = p.tasks || [];
    const exists = tasks.find(t => t.taskId === taskId);
    if (exists) {
      await updatePatient(patientId, { tasks: tasks.filter(t => t.taskId !== taskId) });
    } else {
      await updatePatient(patientId, { tasks: [...tasks, { taskId, detail: "", completed: false, by: userName }] });
    }
  };

  const completeTask = async (patientId, taskId) => {
    const p = patients.find(x => x.id === patientId); if (!p) return;
    await updatePatient(patientId, { tasks: (p.tasks || []).map(t => t.taskId === taskId ? { ...t, completed: !t.completed, completedBy: userName } : t) });
  };

  const setTaskDetail = async (patientId, taskId, detail) => {
    const p = patients.find(x => x.id === patientId); if (!p) return;
    await updatePatient(patientId, { tasks: (p.tasks || []).map(t => t.taskId === taskId ? { ...t, detail } : t) });
  };

  const filtered = patients.filter(p => filter === "pending" ? !p.done : filter === "done" ? p.done : true);
  const pendC = patients.filter(p => !p.done).length;
  const doneC = patients.filter(p => p.done).length;
  const totT = patients.reduce((s, p) => s + (p.tasks || []).length, 0);
  const compT = patients.reduce((s, p) => s + (p.tasks || []).filter(t => t.completed).length, 0);

  return (
    <div style={S.app}>
      <style>{globalCSS}</style>
      <input ref={fileRef} type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={handleImport} />

      {/* HEADER */}
      <div style={S.header}>
        <div style={S.headerRow}>
          <div style={{ cursor: "pointer" }} onClick={() => setShowMenu(!showMenu)}>
            <h1 style={S.title}>Vizit <span style={{ fontSize: 12, color: "#22c55e" }}>●</span></h1>
            <p style={S.subtitle}>{userName} • {clinicCode}</p>
          </div>
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <button style={S.importBtn} onClick={() => fileRef.current?.click()} disabled={!xlsxReady || importing}>
              {importing ? "⏳" : "📥"} <span style={{ fontSize: 11 }}>Excel</span>
            </button>
            <div style={S.dateBadge}>{new Date().toLocaleDateString("tr-TR", { day: "numeric", month: "short", weekday: "short" })}</div>
          </div>
        </div>

        {showMenu && (
          <div style={{ background: "#334155", borderRadius: 8, padding: 12, marginBottom: 8 }}>
            <p style={{ color: "#94a3b8", fontSize: 12, margin: "0 0 8px" }}>Klinik: <strong style={{ color: "#e2e8f0" }}>{clinicCode}</strong></p>
            <p style={{ color: "#94a3b8", fontSize: 12, margin: "0 0 8px" }}>Kullanıcı: <strong style={{ color: "#e2e8f0" }}>{userName}</strong></p>
            <p style={{ color: "#94a3b8", fontSize: 12, margin: "0 0 8px" }}><span style={{ color: "#22c55e" }}>●</span> Real-time sync aktif</p>
            <button style={{ ...S.secBtn, padding: "8px", fontSize: 12 }} onClick={onLogout}>Çıkış Yap</button>
          </div>
        )}

        {importMsg && <div style={{ ...S.importMsg, background: importMsg.startsWith("Hata") ? "#7f1d1d" : "#166534" }}>{importMsg}</div>}

        {patients.length > 0 && view === "list" && (<>
          <div style={S.statsBar}>
            <div style={S.statItem}><span style={S.statNum}>{patients.length}</span><span style={S.statLabel}>Toplam</span></div>
            <div style={{ ...S.statItem, borderLeft: "1px solid #334155", borderRight: "1px solid #334155" }}><span style={S.statNum}>{pendC}</span><span style={S.statLabel}>Bekleyen</span></div>
            <div style={{ ...S.statItem, borderRight: "1px solid #334155" }}><span style={{ ...S.statNum, color: "#22c55e" }}>{doneC}</span><span style={S.statLabel}>Tamam</span></div>
            <div style={S.statItem}><span style={S.statNum}>{compT}/{totT}</span><span style={S.statLabel}>İş</span></div>
          </div>
          <div style={S.filterBar}>
            {[["all","Tümü"],["pending","Bekleyen"],["done","Tamam"]].map(([k,l]) => (
              <button key={k} style={{ ...S.filterBtn, ...(filter === k ? S.filterActive : {}) }} onClick={() => setFilter(k)}>{l}</button>
            ))}
          </div>
        </>)}
      </div>

      {/* CONTENT */}
      <div style={S.content}>
        {loading ? (
          <div style={{ textAlign: "center", paddingTop: 60 }}><span style={{ fontSize: 40 }}>⏳</span><p style={{ color: "#94a3b8", fontFamily: F }}>Hastalar yükleniyor...</p></div>
        ) : view === "list" ? (
          filtered.length === 0 ? (
            <div style={S.empty}>
              <div style={{ fontSize: 48, marginBottom: 16 }}>🏥</div>
              <p style={{ color: "#94a3b8", fontSize: 14, fontFamily: F }}>{patients.length === 0 ? "Excel import et veya manuel ekle" : "Bu filtrede hasta yok"}</p>
              {patients.length === 0 && <button style={S.emptyBtn} onClick={() => fileRef.current?.click()}>📥 Excel Import</button>}
            </div>
          ) : (
            <div style={S.list}>{filtered.map(p => {
              const tasks = p.tasks || [];
              const tc = tasks.length, dc = tasks.filter(t => t.completed).length;
              return (
                <div key={p.id} style={{ ...S.card, ...(p.done ? S.cardDone : {}) }} onClick={() => { setSelId(p.id); setView("patient"); }}>
                  <div style={S.cardTop}>
                    <div style={{ ...S.bedBadge, background: p.done ? "#166534" : "#1e3a5f" }}>{p.bed}</div>
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={S.pName}>{p.name || "—"}{p.age ? <span style={S.age}> ({p.age})</span> : null}</div>
                      {p.diagnosis && <div style={S.diagLine}>{p.diagnosis}</div>}
                    </div>
                    <div style={S.cardRight}>
                      {tc > 0 && <div style={{ ...S.progRing, color: tc === dc && tc > 0 ? "#22c55e" : "#94a3b8" }}>{dc}/{tc}</div>}
                      <span style={{ fontSize: 16, color: "#475569" }}>›</span>
                    </div>
                  </div>
                  <div style={S.clinStrip}>
                    {p.pday && <span style={S.clinChip}>📅 {p.pday}</span>}
                    {p.dren && p.dren !== "-" && <span style={S.clinChip}>🫧 {p.dren}</span>}
                    {p.ab && p.ab !== "-" && <span style={{ ...S.clinChip, background: "#ea580c22", color: "#fb923c" }}>💊 {p.ab}</span>}
                    {p.whose && <span style={{ ...S.clinChip, background: "#7c3aed22", color: "#a78bfa" }}>👤 {p.whose}</span>}
                  </div>
                  {tc > 0 && <div style={S.taskPrev}>{tasks.slice(0,3).map(t => {
                    const d = TASKS.find(td => td.id === t.taskId);
                    return <span key={t.taskId} style={{ ...S.tChip, background: t.completed ? "#166534" : (d?.color||"#334")+"22", color: t.completed ? "#86efac" : d?.color, textDecoration: t.completed ? "line-through" : "none" }}>{d?.icon} {d?.label?.split(" ")[0]}</span>;
                  })}{tc > 3 && <span style={S.moreChip}>+{tc-3}</span>}</div>}
                </div>
              );
            })}</div>
          )
        ) : view === "add" ? (
          <div style={S.form}>
            <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 16 }}>
              <button style={S.backBtn} onClick={() => setView("list")}>←</button>
              <h2 style={{ ...S.formTitle, margin: 0 }}>Yeni Hasta</h2>
            </div>
            <div style={S.ig}><label style={S.il}>Yatak No *</label><input style={S.inp} value={newBed} onChange={e => setNewBed(e.target.value)} placeholder="Örn: 301-1" autoFocus /></div>
            <div style={S.ig}><label style={S.il}>Hasta Adı</label><input style={S.inp} value={newName} onChange={e => setNewName(e.target.value)} placeholder="İsteğe bağlı" /></div>
            <button style={{ ...S.primBtn, opacity: newBed.trim() ? 1 : 0.4 }} onClick={handleAdd} disabled={!newBed.trim()}>Ekle</button>
            <button style={S.secBtn} onClick={() => setView("list")}>İptal</button>
          </div>
        ) : view === "patient" && selPat ? (() => {
          const p = selPat;
          const tasks = p.tasks || [];

          const startEdit = () => {
            setEditForm({
              name: p.name || "", age: p.age || "", diagnosis: p.diagnosis || "",
              surgery: p.surgery || "", pday: p.pday || "", dren: p.dren || "",
              kons: p.kons || "", ab: p.ab || "", whose: p.whose || "", bed: p.bed || "",
              hb: p.lab?.hb || "-", wbc: p.lab?.wbc || "-", crp: p.lab?.crp || "-", proc: p.lab?.proc || "-",
            });
            setEditing(true);
            setEditingField(null);
          };

          const saveEdit = async () => {
            await updatePatient(p.id, {
              name: editForm.name, age: editForm.age, diagnosis: editForm.diagnosis,
              surgery: editForm.surgery, pday: editForm.pday, dren: editForm.dren,
              kons: editForm.kons, ab: editForm.ab, whose: editForm.whose, bed: editForm.bed,
              lab: { hb: editForm.hb, wbc: editForm.wbc, crp: editForm.crp, proc: editForm.proc },
            });
            setEditing(false);
            setEditingField(null);
          };

          const inlineEdit = async (field, value) => {
            const update = {};
            if (["hb","wbc","crp","proc"].includes(field)) {
              update.lab = { ...p.lab, [field]: value };
            } else {
              update[field] = value;
            }
            await updatePatient(p.id, update);
            setEditingField(null);
          };

          const InlineField = ({ label, field, value, color }) => {
            const isEditing = editingField === field;
            const [localVal, setLocalVal] = useState(value || "");
            return (
              <div style={S.clinRow}>
                <span style={S.clinLbl}>{label}</span>
                {isEditing ? (
                  <input style={{ ...S.inlineInput, color: color || "#e2e8f0" }} autoFocus value={localVal}
                    onChange={e => setLocalVal(e.target.value)}
                    onBlur={() => inlineEdit(field, localVal)}
                    onKeyDown={e => { if (e.key === "Enter") inlineEdit(field, localVal); if (e.key === "Escape") setEditingField(null); }} />
                ) : (
                  <span style={{ ...S.clinV, color: color || "#e2e8f0", cursor: "pointer", borderBottom: "1px dashed #334155" }}
                    onClick={() => { setEditingField(field); }}>
                    {value || <span style={{ color: "#475569", fontStyle: "italic" }}>—</span>}
                  </span>
                )}
              </div>
            );
          };

          const InlineLabField = ({ label, field, value }) => {
            const isEditing = editingField === `lab_${field}`;
            const [localVal, setLocalVal] = useState(value || "");
            return (
              <div style={S.labItem}>
                <span style={S.labKey}>{label}</span>
                {isEditing ? (
                  <input style={{ ...S.inlineInput, width: 56, textAlign: "center", fontSize: 14, fontWeight: 700, fontFamily: M }}
                    autoFocus value={localVal}
                    onChange={e => setLocalVal(e.target.value)}
                    onBlur={() => { inlineEdit(field, localVal); setEditingField(null); }}
                    onKeyDown={e => { if (e.key === "Enter") { inlineEdit(field, localVal); setEditingField(null); } if (e.key === "Escape") setEditingField(null); }} />
                ) : (
                  <span style={{ ...S.labVal, cursor: "pointer", borderBottom: "1px dashed #334155" }}
                    onClick={() => setEditingField(`lab_${field}`)}>
                    {value && value !== "-" ? value : "—"}
                  </span>
                )}
              </div>
            );
          };

          // Full edit mode
          if (editing) return (
            <div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <button style={S.backBtn} onClick={() => { setEditing(false); setEditingField(null); }}>←</button>
                  <h2 style={{ ...S.formTitle, margin: 0 }}>Hasta Düzenle</h2>
                </div>
              </div>
              {[
                ["Yatak No", "bed"], ["Hasta Adı", "name"], ["Yaş", "age"],
                ["Tanı", "diagnosis"], ["Ameliyat", "surgery"], ["P/Y Gün", "pday"],
                ["Dren", "dren"], ["Kaçak", "kons"], ["Antibiyotik", "ab"], ["Kimin", "whose"],
              ].map(([label, key]) => (
                <div key={key} style={S.ig}>
                  <label style={S.il}>{label}</label>
                  <input style={S.inp} value={editForm[key] || ""} onChange={e => setEditForm(f => ({ ...f, [key]: e.target.value }))} />
                </div>
              ))}
              <div style={{ display: "flex", gap: 8, marginBottom: 12 }}>
                {[["Hb","hb"],["WBC","wbc"],["CRP","crp"],["ProC","proc"]].map(([label, key]) => (
                  <div key={key} style={{ flex: 1 }}>
                    <label style={{ ...S.il, fontSize: 10 }}>{label}</label>
                    <input style={{ ...S.inp, padding: "8px 6px", fontSize: 13, textAlign: "center" }} value={editForm[key] || ""}
                      onChange={e => setEditForm(f => ({ ...f, [key]: e.target.value }))} />
                  </div>
                ))}
              </div>
              <button style={S.primBtn} onClick={saveEdit}>💾 Kaydet</button>
              <button style={S.secBtn} onClick={() => { setEditing(false); setEditingField(null); }}>İptal</button>
            </div>
          );

          return (
            <div>
              <div style={S.detailHead}>
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <button style={S.backBtn} onClick={() => setView("list")}>←</button>
                  <span style={S.detailBed}>{p.bed}</span>
                  <div>
                    <div style={S.detailName}>{p.name || "—"}{p.age ? <span style={S.age}> ({p.age})</span> : null}</div>
                    {p.whose && <div style={{ fontSize: 12, color: "#a78bfa" }}>👤 {p.whose}</div>}
                  </div>
                </div>
                <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                  {p.done && <span style={S.doneBadge}>✓</span>}
                  <button style={{ background: "#334155", border: "none", borderRadius: 6, padding: "6px 10px", color: "#94a3b8", cursor: "pointer", fontSize: 12, fontWeight: 600 }}
                    onClick={startEdit}>✏️ Düzenle</button>
                </div>
              </div>

              <div style={S.clinCard}>
                <InlineField label="Tanı" field="diagnosis" value={p.diagnosis} />
                <InlineField label="Ameliyat" field="surgery" value={p.surgery} />
                <InlineField label="P/Y Gün" field="pday" value={p.pday} />
                <InlineField label="Dren" field="dren" value={p.dren} />
                <InlineField label="Kaçak" field="kons" value={p.kons} />
                <InlineField label="AB" field="ab" value={p.ab} color="#fb923c" />
                <InlineField label="Kimin" field="whose" value={p.whose} color="#a78bfa" />
              </div>

              <div style={S.labCard}>
                <div style={S.labGrid}>
                  <InlineLabField label="Hb" field="hb" value={p.lab?.hb} />
                  <InlineLabField label="WBC" field="wbc" value={p.lab?.wbc} />
                  <InlineLabField label="CRP" field="crp" value={p.lab?.crp} />
                  <InlineLabField label="ProC" field="proc" value={p.lab?.proc} />
                </div>
              </div>

              <h3 style={S.secTitle}>Yapılacak İşler</h3>
              <div style={S.taskGrid}>
                {TASKS.map(task => {
                  const asgn = tasks.find(t => t.taskId === task.id);
                  return (
                    <div key={task.id}>
                      <button style={{ ...S.taskBtn, background: asgn ? task.color : "#1e293b", borderColor: asgn ? task.color : "#334155", boxShadow: asgn ? `0 0 12px ${task.color}33` : "none" }}
                        onClick={() => toggleTask(p.id, task.id)}>
                        <span style={{ fontSize: 18 }}>{task.icon}</span>
                        <span style={S.taskLbl}>{task.label}</span>
                        {asgn && <span style={S.taskChk} onClick={e => { e.stopPropagation(); completeTask(p.id, task.id); }}>{asgn.completed ? "✅" : "⬜"}</span>}
                        {asgn?.by && <span style={{ fontSize: 9, color: "rgba(255,255,255,0.6)" }}>{asgn.by}</span>}
                      </button>
                      {task.hasInput && asgn && <input style={S.taskDetInp} placeholder={task.inputLabel} value={asgn.detail || ""}
                        onChange={e => setTaskDetail(p.id, task.id, e.target.value)} />}
                    </div>
                  );
                })}
              </div>

              <div style={S.ig}>
                <label style={S.il}>Vizit Notu</label>
                <textarea style={{ ...S.inp, minHeight: 56, resize: "vertical" }} value={noteVal}
                  onChange={e => setNoteVal(e.target.value)}
                  onBlur={() => updatePatient(p.id, { notes: noteVal })}
                  placeholder="Ek notlar..." />
              </div>

              <div style={{ display: "flex", gap: 8, marginTop: 14 }}>
                <button style={{ ...S.primBtn, flex: 2, background: p.done ? "#334155" : "#166534" }}
                  onClick={() => updatePatient(p.id, { done: !p.done })}>{p.done ? "Geri Al" : "✓ Tamamlandı"}</button>
                <button style={{ ...S.dangerBtn, flex: 1 }} onClick={() => setShowConfirm(p.id)}>Sil</button>
              </div>
            </div>
          );
        })() : view === "patient" ? (
          <div style={{ textAlign: "center", paddingTop: 60 }}>
            <p style={{ color: "#94a3b8" }}>Hasta bulunamadı</p>
            <button style={{ ...S.secBtn, width: "auto", padding: "10px 24px" }} onClick={() => setView("list")}>Listeye Dön</button>
          </div>
        ) : view === "tasks" ? (() => {
          const taskMap = {};
          patients.forEach(p => {
            (p.tasks || []).forEach(t => {
              if (!taskMap[t.taskId]) taskMap[t.taskId] = [];
              taskMap[t.taskId].push({ ...t, patient: p });
            });
          });
          const activeTaskTypes = TASKS.filter(t => taskMap[t.id] && taskMap[t.id].length > 0);
          const totalTC = Object.values(taskMap).reduce((s, a) => s + a.length, 0);
          const doneTC = Object.values(taskMap).reduce((s, a) => s + a.filter(x => x.completed).length, 0);

          return (
            <div>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 16 }}>
                <button style={S.backBtn} onClick={() => setView("list")}>←</button>
                <h2 style={{ ...S.formTitle, margin: 0 }}>İş Listesi</h2>
              </div>
              {totalTC > 0 && (
                <div style={{ display: "flex", gap: 8, marginBottom: 16, flexWrap: "wrap" }}>
                  <span style={{ fontSize: 12, padding: "4px 10px", borderRadius: 6, background: "#334155", color: "#94a3b8", fontWeight: 600 }}>
                    Toplam: <strong style={{ color: "#f1f5f9" }}>{totalTC}</strong>
                  </span>
                  <span style={{ fontSize: 12, padding: "4px 10px", borderRadius: 6, background: "#16653422", color: "#94a3b8", fontWeight: 600 }}>
                    Yapıldı: <strong style={{ color: "#22c55e" }}>{doneTC}</strong>
                  </span>
                  <span style={{ fontSize: 12, padding: "4px 10px", borderRadius: 6, background: "#ea580c22", color: "#94a3b8", fontWeight: 600 }}>
                    Kalan: <strong style={{ color: "#fb923c" }}>{totalTC - doneTC}</strong>
                  </span>
                </div>
              )}
              {activeTaskTypes.length === 0 ? (
                <div style={S.empty}>
                  <div style={{ fontSize: 48, marginBottom: 16 }}>✅</div>
                  <p style={{ color: "#94a3b8", fontSize: 14, fontFamily: F }}>Atanmış iş yok</p>
                </div>
              ) : (
                <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                  {activeTaskTypes.map(taskDef => {
                    const items = taskMap[taskDef.id];
                    const dc = items.filter(x => x.completed).length;
                    const allDone = dc === items.length;
                    return (
                      <div key={taskDef.id} style={{ background: "#1e293b", border: `1px solid ${allDone ? "#166534" : taskDef.color + "44"}`, borderRadius: 12, overflow: "hidden" }}>
                        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "12px 14px", borderBottom: "1px solid #0f172a", background: allDone ? "#0f1f15" : taskDef.color + "11" }}>
                          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                            <span style={{ fontSize: 20 }}>{taskDef.icon}</span>
                            <span style={{ fontSize: 14, fontWeight: 700, color: allDone ? "#4ade80" : "#f1f5f9" }}>{taskDef.label}</span>
                          </div>
                          <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                            <span style={{ fontSize: 22, fontWeight: 700, color: allDone ? "#22c55e" : taskDef.color, fontFamily: M }}>{items.length}</span>
                            {dc > 0 && !allDone && <span style={{ fontSize: 11, color: "#4ade80", fontFamily: M }}>({dc}✓)</span>}
                          </div>
                        </div>
                        <div>
                          {items.map((item, idx) => (
                            <div key={item.patient.id}
                              style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "10px 14px", borderBottom: idx < items.length - 1 ? "1px solid #0f172a" : "none", cursor: "pointer", opacity: item.completed ? 0.6 : 1 }}
                              onClick={() => { setSelId(item.patient.id); setView("patient"); }}>
                              <div style={{ display: "flex", alignItems: "center", gap: 10, flex: 1, minWidth: 0 }}>
                                <div style={{ ...S.bedBadge, background: item.completed ? "#166534" : "#1e3a5f", minWidth: 40, height: 30, fontSize: 11 }}>{item.patient.bed}</div>
                                <div style={{ minWidth: 0 }}>
                                  <div style={{ fontSize: 13, fontWeight: 600, color: item.completed ? "#4ade80" : "#e2e8f0", textDecoration: item.completed ? "line-through" : "none", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
                                    {item.patient.name || "—"}
                                  </div>
                                  {item.detail && <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 1 }}>→ {item.detail}</div>}
                                  {item.by && <div style={{ fontSize: 10, color: "#64748b", marginTop: 1 }}>👤 {item.by}</div>}
                                </div>
                              </div>
                              <button
                                style={{ background: "none", border: "none", fontSize: 18, cursor: "pointer", padding: "4px 8px", flexShrink: 0 }}
                                onClick={e => { e.stopPropagation(); completeTask(item.patient.id, item.taskId); }}>
                                {item.completed ? "✅" : "⬜"}
                              </button>
                            </div>
                          ))}
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          );
        })() : null}
      </div>

      {showConfirm && (
        <div style={S.overlay} onClick={() => setShowConfirm(null)}>
          <div style={S.dialog} onClick={e => e.stopPropagation()}>
            <p style={{ color: "#e2e8f0", fontSize: 15, margin: "0 0 16px", fontFamily: F }}>Bu hastayı silmek istediğine emin misin?</p>
            <div style={{ display: "flex", gap: 8 }}>
              <button style={S.dangerBtn} onClick={async () => { await removePatient(showConfirm); setShowConfirm(null); setView("list"); }}>Sil</button>
              <button style={S.secBtn} onClick={() => setShowConfirm(null)}>İptal</button>
            </div>
          </div>
        </div>
      )}

      <div style={S.nav}>
        <button style={{ ...S.navBtn, color: view === "list" ? "#60a5fa" : "#64748b" }} onClick={() => setView("list")}><span style={{ fontSize: 20 }}>🏥</span><span style={S.navLbl}>Hastalar</span></button>
        <button style={{ ...S.navBtn, color: view === "tasks" ? "#60a5fa" : "#64748b" }} onClick={() => setView("tasks")}><span style={{ fontSize: 20 }}>📋</span><span style={S.navLbl}>İşler</span></button>
        <button style={S.fab} onClick={() => setView("add")}><span style={{ fontSize: 24, lineHeight: 1 }}>+</span></button>
        <button style={{ ...S.navBtn, color: "#64748b" }} onClick={() => {
          const summary = patients.map(p => {
            const tasks = (p.tasks||[]).map(t => { const d = TASKS.find(td => td.id === t.taskId); return `${d?.icon} ${d?.label}${t.detail ? ' → '+t.detail : ''}${t.completed ? ' ✓' : ''}`; }).join('\n  ');
            return `${p.bed} - ${p.name||'—'}${tasks ? '\n  '+tasks : ''}`;
          }).join('\n');
          if (navigator.clipboard) navigator.clipboard.writeText(summary);
          alert('Özet panoya kopyalandı!\n\n' + summary);
        }}><span style={{ fontSize: 20 }}>📤</span><span style={S.navLbl}>Paylaş</span></button>
      </div>
    </div>
  );
}

const F = "'IBM Plex Sans', sans-serif";
const M = "'JetBrains Mono', monospace";

const globalCSS = `
  @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap');
  * { box-sizing: border-box; -webkit-tap-highlight-color: transparent; }
  body { margin: 0; padding: 0; background: #0f172a; overscroll-behavior: none; }
  input, textarea, button { font-family: ${F}; }
  input:focus, textarea:focus { border-color: #60a5fa !important; }
`;

const S = {
  app: { minHeight: "100vh", minHeight: "100dvh", background: "#0f172a", fontFamily: F, color: "#e2e8f0", display: "flex", flexDirection: "column", maxWidth: 480, margin: "0 auto", position: "relative" },
  loadWrap: { minHeight: "100vh", minHeight: "100dvh", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", background: "#0f172a" },
  header: { background: "linear-gradient(180deg, #1e293b 0%, #0f172a 100%)", padding: "14px 16px 0", borderBottom: "1px solid #1e293b", position: "sticky", top: 0, zIndex: 10 },
  headerRow: { display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 10 },
  title: { margin: 0, fontSize: 24, fontWeight: 700, letterSpacing: "-0.5px", color: "#f1f5f9", fontFamily: F },
  subtitle: { margin: "2px 0 0", fontSize: 11, color: "#64748b", fontWeight: 500, letterSpacing: "0.5px", textTransform: "uppercase" },
  dateBadge: { background: "#1e293b", border: "1px solid #334155", borderRadius: 8, padding: "5px 10px", fontSize: 12, fontWeight: 600, color: "#94a3b8", fontFamily: M },
  importBtn: { background: "#1e293b", border: "1px solid #334155", borderRadius: 8, padding: "5px 10px", color: "#94a3b8", cursor: "pointer", display: "flex", flexDirection: "column", alignItems: "center", gap: 1, fontFamily: F },
  importMsg: { textAlign: "center", padding: "6px 12px", borderRadius: 8, fontSize: 13, fontWeight: 600, color: "#fff", marginTop: 8 },
  statsBar: { display: "flex", borderTop: "1px solid #1e293b", padding: "8px 0" },
  statItem: { flex: 1, textAlign: "center", display: "flex", flexDirection: "column", gap: 1 },
  statNum: { fontSize: 16, fontWeight: 700, color: "#f1f5f9", fontFamily: M },
  statLabel: { fontSize: 9, color: "#64748b", textTransform: "uppercase", letterSpacing: "0.5px", fontWeight: 500 },
  filterBar: { display: "flex", gap: 6, paddingBottom: 10 },
  filterBtn: { flex: 1, background: "#1e293b", border: "1px solid #334155", borderRadius: 6, padding: "6px 0", fontSize: 12, fontWeight: 600, color: "#64748b", cursor: "pointer", fontFamily: F },
  filterActive: { background: "#2563eb22", borderColor: "#2563eb", color: "#60a5fa" },
  content: { flex: 1, padding: "12px 12px 100px", overflowY: "auto" },
  empty: { display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", paddingTop: 60 },
  emptyBtn: { marginTop: 16, background: "#2563eb", color: "#fff", border: "none", borderRadius: 10, padding: "12px 24px", fontSize: 14, fontWeight: 600, cursor: "pointer", fontFamily: F },
  list: { display: "flex", flexDirection: "column", gap: 8 },
  card: { background: "#1e293b", border: "1px solid #334155", borderRadius: 12, padding: "12px 14px", cursor: "pointer" },
  cardDone: { borderColor: "#166534", background: "#0f1f15", opacity: 0.7 },
  cardTop: { display: "flex", alignItems: "center", gap: 10 },
  bedBadge: { minWidth: 44, height: 36, borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700, color: "#fff", fontFamily: M, flexShrink: 0, padding: "0 4px" },
  pName: { fontSize: 14, fontWeight: 600, color: "#e2e8f0", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" },
  age: { fontSize: 12, fontWeight: 400, color: "#94a3b8" },
  diagLine: { fontSize: 11, color: "#94a3b8", marginTop: 2, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" },
  cardRight: { display: "flex", alignItems: "center", gap: 6, flexShrink: 0 },
  progRing: { fontSize: 11, fontWeight: 700, fontFamily: M },
  clinStrip: { display: "flex", flexWrap: "wrap", gap: 4, marginTop: 8 },
  clinChip: { fontSize: 10, fontWeight: 600, padding: "2px 6px", borderRadius: 4, background: "#334155", color: "#94a3b8", whiteSpace: "nowrap" },
  taskPrev: { display: "flex", flexWrap: "wrap", gap: 4, marginTop: 6 },
  tChip: { fontSize: 10, fontWeight: 600, padding: "2px 6px", borderRadius: 4, whiteSpace: "nowrap" },
  moreChip: { fontSize: 10, fontWeight: 600, padding: "2px 6px", borderRadius: 4, background: "#334155", color: "#94a3b8" },
  form: { padding: "16px 4px" },
  formTitle: { fontSize: 18, fontWeight: 700, margin: "0 0 16px", color: "#f1f5f9", fontFamily: F },
  ig: { marginBottom: 14 },
  il: { display: "block", fontSize: 11, fontWeight: 600, color: "#94a3b8", marginBottom: 5, textTransform: "uppercase", letterSpacing: "0.5px" },
  inp: { width: "100%", background: "#1e293b", border: "1px solid #334155", borderRadius: 10, padding: "11px 12px", fontSize: 14, color: "#e2e8f0", outline: "none", fontFamily: F, boxSizing: "border-box" },
  primBtn: { width: "100%", background: "#2563eb", color: "#fff", border: "none", borderRadius: 10, padding: "13px", fontSize: 14, fontWeight: 600, cursor: "pointer", fontFamily: F, marginBottom: 8 },
  secBtn: { width: "100%", background: "transparent", color: "#94a3b8", border: "1px solid #334155", borderRadius: 10, padding: "13px", fontSize: 14, fontWeight: 500, cursor: "pointer", fontFamily: F },
  dangerBtn: { flex: 1, background: "#7f1d1d", color: "#fca5a5", border: "1px solid #991b1b", borderRadius: 10, padding: "12px", fontSize: 13, fontWeight: 600, cursor: "pointer", fontFamily: F },
  detailHead: { display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 },
  backBtn: { background: "#334155", border: "none", borderRadius: 8, width: 36, height: 36, display: "flex", alignItems: "center", justifyContent: "center", color: "#e2e8f0", fontSize: 18, cursor: "pointer", flexShrink: 0, fontWeight: 700 },
  detailBed: { fontSize: 20, fontWeight: 700, color: "#60a5fa", fontFamily: M },
  detailName: { fontSize: 16, fontWeight: 600, color: "#e2e8f0" },
  doneBadge: { background: "#166534", color: "#86efac", fontSize: 14, fontWeight: 600, padding: "4px 10px", borderRadius: 6 },
  clinCard: { background: "#1e293b", border: "1px solid #334155", borderRadius: 10, padding: "12px 14px", marginBottom: 14 },
  clinRow: { display: "flex", gap: 8, padding: "4px 0", borderBottom: "1px solid #0f172a" },
  clinLbl: { fontSize: 11, fontWeight: 600, color: "#64748b", minWidth: 60, textTransform: "uppercase" },
  clinV: { fontSize: 13, color: "#e2e8f0", flex: 1 },
  inlineInput: { flex: 1, background: "#0f172a", border: "1px solid #60a5fa", borderRadius: 6, padding: "4px 8px", fontSize: 13, color: "#e2e8f0", outline: "none", fontFamily: F, boxSizing: "border-box" },
  labCard: { background: "#0f172a", border: "1px solid #334155", borderRadius: 10, padding: "10px 14px", marginBottom: 14 },
  labGrid: { display: "flex", flexWrap: "wrap", gap: 12 },
  labItem: { display: "flex", flexDirection: "column", alignItems: "center", minWidth: 56 },
  labKey: { fontSize: 10, fontWeight: 600, color: "#64748b", textTransform: "uppercase" },
  labVal: { fontSize: 15, fontWeight: 700, color: "#f1f5f9", fontFamily: M },
  secTitle: { fontSize: 11, fontWeight: 600, color: "#64748b", textTransform: "uppercase", letterSpacing: "0.5px", margin: "0 0 10px" },
  taskGrid: { display: "grid", gridTemplateColumns: "1fr 1fr", gap: 6, marginBottom: 16 },
  taskBtn: { width: "100%", border: "1px solid", borderRadius: 10, padding: "10px 8px", display: "flex", flexDirection: "column", alignItems: "center", gap: 4, cursor: "pointer", position: "relative", background: "none", color: "#e2e8f0", fontFamily: F },
  taskLbl: { fontSize: 10, fontWeight: 600, textAlign: "center", lineHeight: 1.3 },
  taskChk: { position: "absolute", top: 4, right: 4, fontSize: 13, cursor: "pointer" },
  taskDetInp: { width: "100%", background: "#0f172a", border: "1px solid #334155", borderRadius: "0 0 8px 8px", padding: "7px 10px", fontSize: 12, color: "#e2e8f0", outline: "none", fontFamily: F, marginTop: -3, boxSizing: "border-box" },
  overlay: { position: "fixed", inset: 0, background: "rgba(0,0,0,0.7)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 100 },
  dialog: { background: "#1e293b", border: "1px solid #334155", borderRadius: 14, padding: 20, width: "85%", maxWidth: 320 },
  nav: { position: "fixed", bottom: 0, left: "50%", transform: "translateX(-50%)", width: "100%", maxWidth: 480, background: "#1e293b", borderTop: "1px solid #334155", display: "flex", justifyContent: "space-around", alignItems: "center", padding: "8px 0 env(safe-area-inset-bottom, 12px)", zIndex: 20 },
  navBtn: { background: "none", border: "none", display: "flex", flexDirection: "column", alignItems: "center", gap: 2, cursor: "pointer", padding: "6px 14px", fontFamily: F },
  navLbl: { fontSize: 10, fontWeight: 600, letterSpacing: "0.3px" },
  fab: { width: 48, height: 48, borderRadius: "50%", background: "#2563eb", color: "#fff", border: "none", cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", marginTop: -22, boxShadow: "0 4px 20px rgba(37,99,235,0.4)" },
};
