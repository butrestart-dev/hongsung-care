import { useState, useEffect, useCallback, useMemo } from "react";
import * as XLSX from "xlsx";
import { Search, Plus, Users, Calendar, ClipboardList, ChevronLeft, Edit3, Trash2, Save, X, Download, Upload, AlertTriangle, CheckCircle, Clock, Home, FileText, Settings, UserPlus, Phone, MapPin, Heart, Briefcase, Pencil, Database, ArrowRight, Info, ChevronRight, Sparkles, Loader2, Cloud, CloudOff, Wifi } from "lucide-react";

const generateId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const formatDate = (d) => { if (!d) return ""; const dt = new Date(d); if (isNaN(dt)) return String(d); return `${dt.getFullYear()}.${String(dt.getMonth()+1).padStart(2,"0")}.${String(dt.getDate()).padStart(2,"0")}`; };
const toDateStr = (v) => { if (!v) return ""; if (typeof v === "string") return v.slice(0, 10); if (v instanceof Date) return v.toISOString().slice(0, 10); if (typeof v === "number") { const d = new Date((v - 25569) * 86400000); return d.toISOString().slice(0, 10); } return ""; };
const daysSince = (d) => { if (!d) return Infinity; return Math.floor((new Date() - new Date(d)) / 86400000); };
const today = () => new Date().toISOString().split("T")[0];

const VISIT_TYPES = ["정기심방", "병문안", "새가족", "상담", "경조사", "전화심방", "기타"];
const MEMBER_ROLES = ["새신자", "등록교인", "집사", "권사", "명예권사", "장로", "은퇴장로", "전도사", "은퇴목사", "기타"];
const CELL_GROUPS = ["1구역", "2구역", "3구역", "4구역", "5구역", "청년부", "교육부", "미배정"];

// ─── NAS 설정 관리 ───
const nasConfig = {
  get() {
    try {
      const raw = localStorage.getItem("hc-nas-config");
      return raw ? JSON.parse(raw) : null;
    } catch { return null; }
  },
  set(config) {
    try { localStorage.setItem("hc-nas-config", JSON.stringify(config)); } catch {}
  },
  clear() {
    try { localStorage.removeItem("hc-nas-config"); } catch {}
  }
};

// ─── 저장소 (localStorage + NAS 동기화) ───
const store = {
  async load() {
    try {
      // NAS 연결 시도
      const nas = nasConfig.get();
      if (nas?.url && nas?.pastorId) {
        try {
          const res = await Promise.race([
            fetch(nas.url, {
              headers: { "X-Access-Key": nas.accessKey || "", "X-Pastor-Id": nas.pastorId }
            }),
            new Promise((_, rej) => setTimeout(() => rej(new Error("timeout")), 5000))
          ]);
          if (res.ok) {
            const data = await res.json();
            if (data?.members) {
              localStorage.setItem("hc-v3", JSON.stringify(data));
              return data;
            }
          }
        } catch {}
      }
      // 로컬 폴백
      if (typeof window !== "undefined" && window.storage) {
        const r = await window.storage.get("hc-v3");
        return r ? JSON.parse(r.value) : null;
      }
      const raw = localStorage.getItem("hc-v3");
      return raw ? JSON.parse(raw) : null;
    } catch { return null; }
  },
  async save(data) {
    try {
      // 로컬 저장
      if (typeof window !== "undefined" && window.storage) {
        await window.storage.set("hc-v3", JSON.stringify(data));
      }
      localStorage.setItem("hc-v3", JSON.stringify(data));
      // NAS 동기화
      const nas = nasConfig.get();
      if (nas?.url && nas?.pastorId) {
        try {
          await fetch(nas.url, {
            method: "POST",
            headers: {
              "Content-Type": "application/json",
              "X-Access-Key": nas.accessKey || "",
              "X-Pastor-Id": nas.pastorId
            },
            body: JSON.stringify(data)
          });
        } catch {}
      }
    } catch {}
  }
};

const T = {
  bg: "#f0f5fa", card: "#ffffff", primary: "#3b82f6", primaryDark: "#1d4ed8", primaryLight: "#eff6ff", primaryMid: "#dbeafe",
  accent: "#f59e0b", accentLight: "#fef3c7", text: "#0f172a", textSub: "#64748b", textMuted: "#94a3b8",
  border: "#e2e8f0", borderLight: "#f1f5f9", danger: "#ef4444", dangerLight: "#fef2f2", success: "#10b981", successLight: "#ecfdf5",
  warn: "#f59e0b", warnLight: "#fffbeb", sidebar: "#1e293b", sidebarActive: "#334155",
  shadow: "0 1px 3px rgba(0,0,0,0.06)", shadowMd: "0 4px 6px -1px rgba(0,0,0,0.07)",
};

const S = {
  input: { width: "100%", padding: "10px 12px", borderRadius: 8, border: `1.5px solid ${T.border}`, fontSize: 14, outline: "none", fontFamily: "inherit", boxSizing: "border-box", background: "#fff", transition: "border-color 0.15s" },
  label: { display: "block", fontSize: 12, fontWeight: 700, color: T.textSub, marginBottom: 5 },
  card: { background: T.card, borderRadius: 14, padding: 20, marginBottom: 12, border: `1px solid ${T.border}`, boxShadow: T.shadow, transition: "border-color 0.15s, box-shadow 0.15s" },
  btn: { display: "inline-flex", alignItems: "center", gap: 6, padding: "8px 16px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 13, fontWeight: 600, transition: "all 0.15s" },
};

const escapeCSV = (v) => { if (v == null) return ""; const s = String(v); return (s.includes(",") || s.includes('"') || s.includes("\n")) ? `"${s.replace(/"/g, '""')}"` : s; };

export default function App() {
  const [data, setData] = useState({ members: [], visits: [] });
  const [loading, setLoading] = useState(true);
  const [view, setView] = useState("dashboard");
  const [selectedMember, setSelectedMember] = useState(null);
  const [searchQuery, setSearchQuery] = useState("");
  const [visitSearchQuery, setVisitSearchQuery] = useState("");
  const [showForm, setShowForm] = useState(null);
  const [visitForm, setVisitForm] = useState(null);
  const [editingVisit, setEditingVisit] = useState(null);
  const [toast, setToast] = useState(null);
  const [filterGroup, setFilterGroup] = useState("전체");
  const [filterRole, setFilterRole] = useState("전체");
  const [sortBy, setSortBy] = useState("name");
  const [overdueFilter, setOverdueFilter] = useState(90);
  const [importResult, setImportResult] = useState(null);
  const [nasSettings, setNasSettings] = useState(() => nasConfig.get() || { url: "", pastorId: "", accessKey: "hongsung2026" });
  const [nasStatus, setNasStatus] = useState("unknown"); // unknown, connected, disconnected
  const [aiMode, setAiMode] = useState(false);
  const [aiQuery, setAiQuery] = useState("");
  const [aiResults, setAiResults] = useState(null);
  const [aiLoading, setAiLoading] = useState(false);

  useEffect(() => {
    let done = false;
    (async () => {
      try {
        const s = await store.load();
        if (!done) { setData(s?.members?.length > 0 ? s : { members: [], visits: [] }); setLoading(false); done = true; }
      } catch {
        if (!done) { setData({ members: [], visits: [] }); setLoading(false); done = true; }
      }
    })();
    const t = setTimeout(() => { if (!done) { setData({ members: [], visits: [] }); setLoading(false); done = true; } }, 2000);
    return () => clearTimeout(t);
  }, []);
  useEffect(() => { if (!loading) store.save(data); }, [data, loading]);
  const showToast = (msg, type = "success") => { setToast({ msg, type }); setTimeout(() => setToast(null), 3000); };

  // ─── CRUD ───
  const addMember = (m) => { setData(p => ({ ...p, members: [...p.members, { ...m, id: generateId() }] })); showToast(`${m.name} 등록 완료`); setShowForm(null); };
  const updateMember = (m) => { setData(p => ({ ...p, members: p.members.map(x => x.id === m.id ? m : x) })); showToast("수정 완료"); setShowForm(null); if (selectedMember?.id === m.id) setSelectedMember(m); };
  const deleteMember = (id) => { const n = data.members.find(m => m.id === id)?.name; if (!confirm(`${n} 성도의 모든 정보가 삭제됩니다.`)) return; setData(p => ({ members: p.members.filter(m => m.id !== id), visits: p.visits.filter(v => v.memberId !== id) })); showToast(`${n} 삭제됨`, "warn"); setSelectedMember(null); setView("members"); };
  const addVisit = (v) => { setData(p => ({ ...p, visits: [...p.visits, { ...v, id: generateId() }] })); showToast("심방 기록 추가 완료"); setVisitForm(null); };
  const updateVisit = (v) => { setData(p => ({ ...p, visits: p.visits.map(x => x.id === v.id ? v : x) })); showToast("심방 기록 수정 완료"); setEditingVisit(null); };
  const deleteVisit = (id) => { if (!confirm("이 심방 기록을 삭제하시겠습니까?")) return; setData(p => ({ ...p, visits: p.visits.filter(v => v.id !== id) })); showToast("삭제됨", "warn"); };

  // ─── Computed ───
  const getVisits = useCallback((mid) => data.visits.filter(v => v.memberId === mid).sort((a, b) => b.date.localeCompare(a.date)), [data.visits]);
  const getLastVisit = useCallback((mid) => { const vs = getVisits(mid); return vs.length > 0 ? vs[0].date : null; }, [getVisits]);

  const filteredMembers = useMemo(() => {
    let list = [...data.members];
    if (searchQuery) { const q = searchQuery.toLowerCase(); list = list.filter(m => m.name?.includes(q) || m.phone?.includes(q) || m.address?.toLowerCase().includes(q) || m.workplace?.toLowerCase().includes(q) || m.notes?.toLowerCase().includes(q) || m.spouse?.toLowerCase().includes(q)); }
    if (filterGroup !== "전체") list = list.filter(m => m.group?.includes(filterGroup));
    if (filterRole !== "전체") list = list.filter(m => m.role === filterRole);
    if (sortBy === "name") list.sort((a, b) => (a.name || "").localeCompare(b.name || "", "ko"));
    else if (sortBy === "recent") list.sort((a, b) => { const la = getLastVisit(a.id), lb = getLastVisit(b.id); if (!la && !lb) return 0; if (!la) return 1; if (!lb) return -1; return lb.localeCompare(la); });
    else if (sortBy === "overdue") list.sort((a, b) => daysSince(getLastVisit(b.id)) - daysSince(getLastVisit(a.id)));
    return list;
  }, [data.members, searchQuery, filterGroup, filterRole, sortBy, getLastVisit]);

  const visitSearchResults = useMemo(() => {
    if (!visitSearchQuery) return [];
    const q = visitSearchQuery.toLowerCase();
    return data.visits.filter(v => v.content?.toLowerCase().includes(q) || v.type?.includes(q)).sort((a, b) => b.date.localeCompare(a.date)).map(v => ({ ...v, member: data.members.find(m => m.id === v.memberId) }));
  }, [data.visits, data.members, visitSearchQuery]);

  const overdueMembers = useMemo(() => data.members.map(m => ({ ...m, lastVisit: getLastVisit(m.id), days: daysSince(getLastVisit(m.id)) })).filter(m => m.days >= overdueFilter).sort((a, b) => b.days - a.days), [data.members, getLastVisit, overdueFilter]);

  const stats = useMemo(() => {
    const now = new Date();
    const thisMonth = data.visits.filter(v => { const d = new Date(v.date); return d.getMonth() === now.getMonth() && d.getFullYear() === now.getFullYear(); });
    const lastMonth = data.visits.filter(v => { const d = new Date(v.date); const lm = new Date(now.getFullYear(), now.getMonth() - 1); return d.getMonth() === lm.getMonth() && d.getFullYear() === lm.getFullYear(); });
    return { totalMembers: data.members.length, totalVisits: data.visits.length, thisMonth: thisMonth.length, lastMonth: lastMonth.length, overdue90: data.members.filter(m => daysSince(getLastVisit(m.id)) >= 90).length };
  }, [data, getLastVisit]);

  // ══════════════════════════════════════
  // ─── 디모데 IMPORT: 성도 목록 ───
  // ══════════════════════════════════════
  const importDimodeMembers = (e) => {
    const file = e.target.files?.[0]; if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array", cellDates: true });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
        if (!rows.length) { showToast("데이터가 없습니다", "error"); return; }

        const newMembers = [];
        const skipped = [];

        for (const r of rows) {
          const name = String(r["이름"] || "").trim();
          if (!name) { skipped.push("이름 없음"); continue; }

          const qualifier = String(r["구분자"] || "").trim();
          const fullName = qualifier ? `${name}${qualifier}` : name;
          const dimodeId = String(r["id"] || "").trim();

          // 중복 체크: 같은 디모데ID가 이미 있으면 건너뛰기
          if (dimodeId && data.members.some(m => m.dimodeId === dimodeId)) {
            skipped.push(`${fullName} (이미 등록됨)`);
            continue;
          }
          // 새로 추가되는 목록 내 중복도 체크
          if (dimodeId && newMembers.some(m => m.dimodeId === dimodeId)) {
            skipped.push(`${fullName} (중복)`);
            continue;
          }

          const org = String(r["장년"] || "").trim();
          let group = "미배정";
          if (org) {
            const cellMatch = org.match(/(\d+)셀/);
            const gyoguMatch = org.match(/(남성|여성)/);
            if (cellMatch) group = org;
            else group = org;
          }

          newMembers.push({
            id: generateId() + newMembers.length,
            dimodeId,
            name: fullName,
            phone: String(r["휴대전화"] || "").trim(),
            address: String(r["도로명주소"] || "").trim(),
            birth: toDateStr(r["생년월일"]),
            role: String(r["직분2"] || "등록교인").trim(),
            group: org || "미배정",
            joinDate: toDateStr(r["등록일"]),
            workplace: String(r["직장명"] || "").trim(),
            spouse: String(r["배우자"] || "").trim(),
            gender: String(r["성별"] || "").trim(),
            status: String(r["현재 상태"] || "").trim(),
            notes: "",
          });
        }

        if (!newMembers.length) { showToast("가져올 데이터가 없습니다", "error"); return; }

        setImportResult({
          type: "members",
          count: newMembers.length,
          skippedCount: skipped.length,
          skipped: skipped.slice(0, 20),
          data: newMembers,
        });
      } catch (err) { showToast("파일 오류: " + err.message, "error"); }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  };

  // ══════════════════════════════════════
  // ─── 디모데 IMPORT: 심방 기록 ───
  // ══════════════════════════════════════
  const importDimodeVisits = (e) => {
    const file = e.target.files?.[0]; if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array", cellDates: true });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
        if (!rows.length) { showToast("데이터가 없습니다", "error"); return; }

        const newVisits = [];
        const matched = [];
        const unmatched = [];

        for (const r of rows) {
          const dimodeId = String(r["id"] || "").trim();
          const content = String(r["심방내용"] || "").trim();
          if (!content) continue;

          // "대상자/직분/심방일" 파싱 (줄바꿈으로 구분)
          const targetField = String(r["대상자/직분/심방일"] || "");
          const parts = targetField.split(/[\n\\n]+/).map(s => s.trim()).filter(Boolean);
          const visitName = parts[0] || "";
          const visitDate = parts[2] || parts[parts.length - 1] || "";

          // 심방 유형 파싱
          const typeField = String(r["심방 구분/심방 종류"] || "").replace(/\n/g, " ").trim();
          let visitType = "기타";
          if (typeField.includes("전화")) visitType = "전화심방";
          else if (typeField.includes("방문") || typeField.includes("가정")) visitType = "정기심방";
          else if (typeField.includes("병문")) visitType = "병문안";
          else if (typeField.includes("새가족")) visitType = "새가족";
          else if (typeField.includes("상담")) visitType = "상담";
          else if (typeField.includes("경조")) visitType = "경조사";
          else if (typeField) visitType = typeField.split(/[\n\s]/)[0];

          // 디모데 ID로 매칭
          const member = data.members.find(m => m.dimodeId === dimodeId);
          if (member) {
            matched.push(visitName || member.name);
            newVisits.push({
              id: generateId() + newVisits.length,
              memberId: member.id,
              date: toDateStr(visitDate) || today(),
              type: visitType,
              content,
            });
          } else {
            unmatched.push(`${visitName} (ID: ${dimodeId})`);
          }
        }

        setImportResult({
          type: "visits",
          count: newVisits.length,
          matchedCount: matched.length,
          unmatchedCount: unmatched.length,
          unmatched: unmatched.slice(0, 30),
          data: newVisits,
        });
      } catch (err) { showToast("파일 오류: " + err.message, "error"); }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  };

  // ─── Import Confirm ───
  const confirmImport = () => {
    if (!importResult) return;
    if (importResult.type === "members") {
      setData(p => ({ ...p, members: [...p.members, ...importResult.data] }));
      showToast(`${importResult.count}명의 성도 등록 완료!`);
    } else {
      setData(p => ({ ...p, visits: [...p.visits, ...importResult.data] }));
      showToast(`${importResult.count}건의 심방 기록 가져오기 완료!`);
    }
    setImportResult(null);
  };

  // ─── CSV Export ───
  // ─── NAS 연결 ───
  const testNasConnection = async (url, pastorId, accessKey) => {
    try {
      const res = await Promise.race([
        fetch(url, { headers: { "X-Access-Key": accessKey, "X-Pastor-Id": pastorId || "test" } }),
        new Promise((_, rej) => setTimeout(() => rej(new Error("timeout")), 5000))
      ]);
      return res.ok;
    } catch { return false; }
  };

  const saveNasConfig = async () => {
    if (!nasSettings.url || !nasSettings.pastorId) {
      showToast("NAS 주소와 목회자 ID를 입력해주세요", "error");
      return;
    }
    setNasStatus("testing");
    const ok = await testNasConnection(nasSettings.url, nasSettings.pastorId, nasSettings.accessKey);
    if (ok) {
      nasConfig.set(nasSettings);
      setNasStatus("connected");
      showToast("NAS 연결 성공! PC↔핸드폰 동기화가 활성화됩니다");
      // 현재 데이터를 NAS에 즉시 동기화
      if (data.members.length > 0) {
        try {
          await fetch(nasSettings.url, {
            method: "POST",
            headers: { "Content-Type": "application/json", "X-Access-Key": nasSettings.accessKey, "X-Pastor-Id": nasSettings.pastorId },
            body: JSON.stringify(data)
          });
          showToast("현재 데이터가 NAS에 동기화되었습니다");
        } catch {}
      }
    } else {
      setNasStatus("disconnected");
      showToast("NAS 연결 실패. 주소를 확인해주세요", "error");
    }
  };

  const disconnectNas = () => {
    nasConfig.clear();
    setNasSettings({ url: "", pastorId: "", accessKey: "hongsung2026" });
    setNasStatus("unknown");
    showToast("NAS 연결이 해제되었습니다", "warn");
  };

  const syncFromNas = async () => {
    const nas = nasConfig.get();
    if (!nas?.url) return;
    try {
      const res = await fetch(nas.url, { headers: { "X-Access-Key": nas.accessKey, "X-Pastor-Id": nas.pastorId } });
      if (res.ok) {
        const nasData = await res.json();
        if (nasData?.members?.length > 0) {
          setData(nasData);
          showToast(`NAS에서 데이터를 가져왔습니다 (성도 ${nasData.members.length}명)`);
        } else {
          showToast("NAS에 저장된 데이터가 없습니다", "warn");
        }
      }
    } catch { showToast("NAS 동기화 실패", "error"); }
  };

  // 시작 시 NAS 상태 확인
  useEffect(() => {
    const nas = nasConfig.get();
    if (nas?.url) {
      testNasConnection(nas.url, nas.pastorId, nas.accessKey).then(ok => setNasStatus(ok ? "connected" : "disconnected"));
    }
  }, []);

  const exportMembersCSV = () => {
    const h = ["이름","연락처","주소","생년월일","직분","소속","등록일","직장","배우자","성별","상태","메모","디모데ID"].map(escapeCSV).join(",");
    const rows = data.members.map(m => [m.name,m.phone,m.address,m.birth,m.role,m.group,m.joinDate,m.workplace,m.spouse,m.gender,m.status,m.notes,m.dimodeId].map(escapeCSV).join(","));
    const blob = new Blob(["\uFEFF" + h + "\n" + rows.join("\n")], { type: "text/csv;charset=utf-8" });
    const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = `홍성교회_성도목록_${today()}.csv`; a.click(); showToast("CSV 내보내기 완료");
  };
  const exportVisitsCSV = () => {
    const h = ["성도이름","날짜","유형","내용"].map(escapeCSV).join(",");
    const rows = data.visits.map(v => [data.members.find(x => x.id === v.memberId)?.name || "삭제됨", v.date, v.type, v.content].map(escapeCSV).join(","));
    const blob = new Blob(["\uFEFF" + h + "\n" + rows.join("\n")], { type: "text/csv;charset=utf-8" });
    const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = `홍성교회_심방기록_${today()}.csv`; a.click(); showToast("CSV 내보내기 완료");
  };
  const exportJSON = () => { const blob = new Blob([JSON.stringify(data, null, 2)], { type: "application/json" }); const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = `홍성교회_전체백업_${today()}.json`; a.click(); showToast("백업 완료"); };
  const importJSON = (e) => { const file = e.target.files?.[0]; if (!file) return; const reader = new FileReader(); reader.onload = (ev) => { try { const d = JSON.parse(ev.target.result); if (d.members && d.visits) { setData(d); showToast(`복원 완료`); } else showToast("형식 오류", "error"); } catch { showToast("파일 오류", "error"); } }; reader.readAsText(file); e.target.value = ""; };

  // ─── AI Search ───
  // ─── 스마트 검색: 자연어 → 키워드 자동 확장 → 즉시 결과 ───
  const CATEGORY_MAP = {
    "질병/건강": { color: "danger", keywords: ["수술","입원","병원","암","치료","투병","디스크","당뇨","혈압","통증","아프","질병","건강","회복","재활","약","진단","전이","항암","낙상","골절","관절","척추","무릎","허리","두통","어지러","피로","간 이식","전립선","위암","폐","신장","심장","대장","뇌","컨디션","체력","열","감기","코로나"] },
    "기도제목": { color: "primary", keywords: ["기도","제목","간절","중보","응답","간구","소망","기도제목","축복","기도 요청","기도 부탁","기도해"] },
    "가정문제": { color: "warn", keywords: ["부부","남편","아내","이혼","갈등","자녀","아들","딸","반항","사춘기","가정","시댁","시어머니","고부","양육","부모","며느리","사위","손자","손녀","가족","형제","자매"] },
    "새가족": { color: "success", keywords: ["새가족","정착","등록","전도","기초반","양육","적응","첫 심방","첫 방문","처음","새신자"] },
    "결혼/경조": { color: "accent", keywords: ["결혼","준비","혼인","약혼","청첩","축하","장례","조문","출산","임신","돌잔치","회갑","칠순","팔순"] },
    "직장/경제": { color: "textSub", keywords: ["직장","실직","퇴직","사업","폐업","취업","해고","경제","재정","어려움","빚","부도","월급","수입","생활고","사업장"] },
    "이사/전출": { color: "textSub", keywords: ["이사","이전","전입","전출","이동","이주","귀농","귀촌"] },
    "교육": { color: "primary", keywords: ["학업","시험","진학","입학","졸업","유학","학교","공부","대학","고등학교","중학교"] },
    "신앙생활": { color: "primary", keywords: ["예배","출석","셀","구역","봉사","헌금","성경","말씀","찬양","기도","새벽","수요","주일성수","제자","훈련"] },
    "정서/심리": { color: "warn", keywords: ["우울","외로","힘들","스트레스","불안","걱정","고민","눈물","위로","격려","상담","마음","슬프","지침"] },
  };

  const runAiSearch = (overrideQuery) => {
    const q = overrideQuery || aiQuery;
    if (!q.trim()) return;
    if (overrideQuery) setAiQuery(overrideQuery);
    const query = q.toLowerCase();

    // 질문에서 관련 카테고리 & 키워드 추출
    const matchedCategories = [];
    let allKeywords = [];

    for (const [cat, { keywords }] of Object.entries(CATEGORY_MAP)) {
      const catName = cat.split("/").join("");
      if (query.includes(catName) || keywords.some(k => query.includes(k))) {
        matchedCategories.push(cat);
        allKeywords.push(...keywords);
      }
    }

    // 질문 자체의 핵심 단어도 추가
    const qWords = query.replace(/[을를이가에서의은는도로만으로하고싶어찾아줘알려줘검색해보여줘있는걸리신성도들교구내에]/g, " ").split(/\s+/).filter(w => w.length >= 2);
    allKeywords.push(...qWords);
    allKeywords = [...new Set(allKeywords)];

    if (allKeywords.length === 0) {
      setAiResults({ query: q, results: [], totalSearched: 0, totalVisits: data.visits.length });
      return;
    }

    // 전체 심방 기록에서 키워드 매칭
    const matched = [];
    for (const v of data.visits) {
      const content = (v.content || "").toLowerCase();
      const hitKeywords = allKeywords.filter(k => content.includes(k));
      if (hitKeywords.length > 0) {
        const member = data.members.find(m => m.id === v.memberId);
        // 매칭된 키워드 주변 텍스트 추출 (요약)
        let snippet = "";
        const firstHit = hitKeywords[0];
        const idx = content.indexOf(firstHit);
        if (idx >= 0) {
          const start = Math.max(0, idx - 20);
          const end = Math.min(content.length, idx + 80);
          snippet = (start > 0 ? "..." : "") + v.content.slice(start, end) + (end < content.length ? "..." : "");
        } else {
          snippet = v.content.slice(0, 100) + (v.content.length > 100 ? "..." : "");
        }

        // 카테고리 자동 분류
        let category = "";
        for (const [cat, { keywords }] of Object.entries(CATEGORY_MAP)) {
          if (keywords.some(k => content.includes(k)) && matchedCategories.includes(cat)) {
            category = cat;
            break;
          }
        }
        if (!category) {
          for (const [cat, { keywords }] of Object.entries(CATEGORY_MAP)) {
            if (keywords.some(k => content.includes(k))) { category = cat; break; }
          }
        }

        matched.push({
          visitId: v.id,
          memberId: v.memberId,
          member,
          name: member?.name || "?",
          date: v.date,
          type: v.type,
          summary: snippet,
          category,
          relevance: hitKeywords.length,
          hitKeywords,
        });
      }
    }

    // 성도별로 그룹핑 (가장 관련도 높은 기록 + 건수)
    const byMember = {};
    for (const m of matched) {
      if (!byMember[m.memberId]) {
        byMember[m.memberId] = { ...m, visitCount: 1 };
      } else {
        byMember[m.memberId].visitCount++;
        if (m.relevance > byMember[m.memberId].relevance || m.date > byMember[m.memberId].date) {
          byMember[m.memberId] = { ...m, visitCount: byMember[m.memberId].visitCount };
        }
      }
    }

    // 관련도 → 최신 날짜 순 정렬
    const results = Object.values(byMember).sort((a, b) => b.relevance - a.relevance || b.date.localeCompare(a.date));

    setAiResults({
      query: q,
      results,
      totalSearched: data.visits.length,
      totalVisits: data.visits.length,
      matchedVisits: matched.length,
      categories: matchedCategories,
    });
  };

  // ─── Badge ───
  const Badge = ({ memberId }) => {
    const d = daysSince(getLastVisit(memberId));
    const s = { fontSize: 11, padding: "2px 10px", borderRadius: 99, fontWeight: 600 };
    if (d === Infinity) return <span style={{ ...s, background: "#f3e8ff", color: "#7c3aed" }}>미심방</span>;
    if (d <= 30) return <span style={{ ...s, background: T.successLight, color: T.success }}>최근</span>;
    if (d <= 90) return <span style={{ ...s, background: T.warnLight, color: "#b45309" }}>{d}일전</span>;
    return <span style={{ ...s, background: T.dangerLight, color: T.danger }}>{d}일전</span>;
  };

  if (loading) return <div style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100vh", background: T.bg }}><div style={{ textAlign: "center", color: T.textSub }}><div style={{ width: 36, height: 36, border: `3px solid ${T.primaryMid}`, borderTopColor: T.primary, borderRadius: "50%", animation: "spin 0.8s linear infinite", margin: "0 auto 12px" }}/>불러오는 중...</div></div>;

  const navItems = [
    { id: "dashboard", icon: Home, label: "대시보드" },
    { id: "members", icon: Users, label: "성도관리" },
    { id: "visitSearch", icon: Search, label: "심방검색" },
    { id: "overdue", icon: Clock, label: "심방현황" },
    { id: "settings", icon: Settings, label: "설정" },
  ];

  // ── Modal: Member Form ──
  const MemberForm = ({ member, onSave, onCancel }) => {
    const [f, setF] = useState(member || { name: "", phone: "", address: "", birth: "", role: "등록교인", group: "미배정", joinDate: today(), workplace: "", spouse: "", gender: "", notes: "" });
    const set = (k, v) => setF(p => ({ ...p, [k]: v }));
    return (
      <div style={{ position: "fixed", inset: 0, background: "rgba(15,23,42,0.5)", backdropFilter: "blur(4px)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 100, padding: 16 }}>
        <div style={{ background: "#fff", borderRadius: 20, padding: 28, width: "100%", maxWidth: 520, maxHeight: "90vh", overflow: "auto", boxShadow: "0 20px 60px rgba(0,0,0,0.15)" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 22 }}>
            <h3 style={{ margin: 0, fontSize: 18, fontWeight: 800 }}>{member ? "성도 정보 수정" : "새 성도 등록"}</h3>
            <button onClick={onCancel} style={{ ...S.btn, padding: 6, background: T.borderLight, borderRadius: "50%" }}><X size={16} color={T.textSub}/></button>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
            <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 12 }}>
              <div><label style={S.label}>이름 *</label><input style={S.input} value={f.name} onChange={e => set("name", e.target.value)} placeholder="성도 이름"/></div>
              <div><label style={S.label}>성별</label><select style={S.input} value={f.gender || ""} onChange={e => set("gender", e.target.value)}><option value="">선택</option><option>남</option><option>여</option></select></div>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div><label style={S.label}>연락처</label><input style={S.input} value={f.phone} onChange={e => set("phone", e.target.value)} placeholder="010-0000-0000"/></div>
              <div><label style={S.label}>생년월일</label><input style={S.input} type="date" value={f.birth} onChange={e => set("birth", e.target.value)}/></div>
            </div>
            <div><label style={S.label}>주소</label><input style={S.input} value={f.address} onChange={e => set("address", e.target.value)} placeholder="주소"/></div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div><label style={S.label}>직장</label><input style={S.input} value={f.workplace || ""} onChange={e => set("workplace", e.target.value)} placeholder="직장명"/></div>
              <div><label style={S.label}>배우자</label><input style={S.input} value={f.spouse || ""} onChange={e => set("spouse", e.target.value)} placeholder="배우자 이름"/></div>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 12 }}>
              <div><label style={S.label}>직분</label><select style={S.input} value={f.role} onChange={e => set("role", e.target.value)}>{MEMBER_ROLES.map(r => <option key={r}>{r}</option>)}</select></div>
              <div><label style={S.label}>소속</label><input style={S.input} value={f.group} onChange={e => set("group", e.target.value)} placeholder="소속"/></div>
              <div><label style={S.label}>등록일</label><input style={S.input} type="date" value={f.joinDate} onChange={e => set("joinDate", e.target.value)}/></div>
            </div>
            <div><label style={S.label}>메모</label><textarea style={{ ...S.input, minHeight: 56, resize: "vertical" }} value={f.notes} onChange={e => set("notes", e.target.value)} placeholder="특이사항, 은사, 봉사 등"/></div>
          </div>
          <div style={{ display: "flex", gap: 8, marginTop: 22, justifyContent: "flex-end" }}>
            <button onClick={onCancel} style={{ ...S.btn, background: T.borderLight, color: T.textSub }}>취소</button>
            <button onClick={() => { if (!f.name.trim()) return alert("이름을 입력해주세요"); member ? onSave({ ...member, ...f }) : onSave(f); }} style={{ ...S.btn, background: T.primary, color: "#fff" }}><Save size={14}/>{member ? "수정 완료" : "등록"}</button>
          </div>
        </div>
      </div>
    );
  };

  // ── Modal: Visit Form ──
  const VisitFormModal = ({ visit, memberId, onSave, onCancel, isEdit }) => {
    const [f, setF] = useState(visit || { memberId, date: today(), type: "정기심방", content: "" });
    const set = (k, v) => setF(p => ({ ...p, [k]: v }));
    const mName = data.members.find(m => m.id === (visit?.memberId || memberId))?.name || "";
    return (
      <div style={{ position: "fixed", inset: 0, background: "rgba(15,23,42,0.5)", backdropFilter: "blur(4px)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 100, padding: 16 }}>
        <div style={{ background: "#fff", borderRadius: 20, padding: 28, width: "100%", maxWidth: 500, maxHeight: "90vh", overflow: "auto", boxShadow: "0 20px 60px rgba(0,0,0,0.15)" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 22 }}>
            <h3 style={{ margin: 0, fontSize: 18, fontWeight: 800 }}>{isEdit ? "심방 기록 수정" : "심방 기록 추가"}</h3>
            <button onClick={onCancel} style={{ ...S.btn, padding: 6, background: T.borderLight, borderRadius: "50%" }}><X size={16} color={T.textSub}/></button>
          </div>
          <div style={{ background: T.primaryLight, padding: "10px 14px", borderRadius: 10, marginBottom: 18, fontSize: 14, fontWeight: 700, color: T.primaryDark }}>{mName} 성도</div>
          <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div><label style={S.label}>날짜</label><input style={S.input} type="date" value={f.date} onChange={e => set("date", e.target.value)}/></div>
              <div><label style={S.label}>유형</label><select style={S.input} value={f.type} onChange={e => set("type", e.target.value)}>{VISIT_TYPES.map(t => <option key={t}>{t}</option>)}</select></div>
            </div>
            <div><label style={S.label}>심방 내용 *</label><textarea style={{ ...S.input, minHeight: 140, resize: "vertical", lineHeight: 1.7 }} value={f.content} onChange={e => set("content", e.target.value)} placeholder={"심방 내용을 기록해주세요.\n기도제목, 특이사항, 후속조치 등"}/></div>
          </div>
          <div style={{ display: "flex", gap: 8, marginTop: 22, justifyContent: "flex-end" }}>
            <button onClick={onCancel} style={{ ...S.btn, background: T.borderLight, color: T.textSub }}>취소</button>
            <button onClick={() => { if (!f.content.trim()) return alert("심방 내용을 입력해주세요"); onSave(isEdit ? { ...visit, ...f } : f); }} style={{ ...S.btn, background: T.primary, color: "#fff" }}><Save size={14}/>{isEdit ? "수정 완료" : "저장"}</button>
          </div>
        </div>
      </div>
    );
  };

  // ── Import Result Modal ──
  const ImportResultModal = () => {
    if (!importResult) return null;
    const isMembers = importResult.type === "members";
    return (
      <div style={{ position: "fixed", inset: 0, background: "rgba(15,23,42,0.5)", backdropFilter: "blur(4px)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 100, padding: 16 }}>
        <div style={{ background: "#fff", borderRadius: 20, padding: 28, width: "100%", maxWidth: 520, maxHeight: "90vh", overflow: "auto", boxShadow: "0 20px 60px rgba(0,0,0,0.15)" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
            <h3 style={{ margin: 0, fontSize: 18, fontWeight: 800, display: "flex", alignItems: "center", gap: 8 }}>
              <Database size={20} color={T.primary}/>
              {isMembers ? "성도 가져오기 결과" : "심방 가져오기 결과"}
            </h3>
            <button onClick={() => setImportResult(null)} style={{ ...S.btn, padding: 6, background: T.borderLight, borderRadius: "50%" }}><X size={16}/></button>
          </div>

          <div style={{ display: "grid", gridTemplateColumns: isMembers ? "1fr 1fr" : "1fr 1fr 1fr", gap: 10, marginBottom: 20 }}>
            <div style={{ background: T.successLight, borderRadius: 12, padding: 16, textAlign: "center" }}>
              <div style={{ fontSize: 28, fontWeight: 800, color: T.success }}>{importResult.count}</div>
              <div style={{ fontSize: 12, color: T.success, fontWeight: 600 }}>{isMembers ? "등록 가능" : "매칭 성공"}</div>
            </div>
            {isMembers ? (
              <div style={{ background: T.warnLight, borderRadius: 12, padding: 16, textAlign: "center" }}>
                <div style={{ fontSize: 28, fontWeight: 800, color: "#b45309" }}>{importResult.skippedCount}</div>
                <div style={{ fontSize: 12, color: "#b45309", fontWeight: 600 }}>건너뜀</div>
              </div>
            ) : (<>
              <div style={{ background: T.dangerLight, borderRadius: 12, padding: 16, textAlign: "center" }}>
                <div style={{ fontSize: 28, fontWeight: 800, color: T.danger }}>{importResult.unmatchedCount}</div>
                <div style={{ fontSize: 12, color: T.danger, fontWeight: 600 }}>매칭 실패</div>
              </div>
              <div style={{ background: T.primaryLight, borderRadius: 12, padding: 16, textAlign: "center" }}>
                <div style={{ fontSize: 28, fontWeight: 800, color: T.primaryDark }}>{data.members.length}</div>
                <div style={{ fontSize: 12, color: T.primaryDark, fontWeight: 600 }}>현재 등록 성도</div>
              </div>
            </>)}
          </div>

          {isMembers && importResult.skipped.length > 0 && (
            <div style={{ marginBottom: 16 }}>
              <div style={{ fontSize: 13, fontWeight: 700, color: T.textSub, marginBottom: 6 }}>건너뛴 항목:</div>
              <div style={{ background: T.borderLight, borderRadius: 10, padding: 12, maxHeight: 120, overflow: "auto", fontSize: 13, color: T.textSub, lineHeight: 1.8 }}>
                {importResult.skipped.map((s, i) => <div key={i}>· {s}</div>)}
              </div>
            </div>
          )}

          {!isMembers && importResult.unmatched.length > 0 && (
            <div style={{ marginBottom: 16 }}>
              <div style={{ fontSize: 13, fontWeight: 700, color: T.danger, marginBottom: 6, display: "flex", alignItems: "center", gap: 4 }}><AlertTriangle size={13}/>매칭 실패 (성도 목록에 없는 ID):</div>
              <div style={{ background: T.dangerLight, borderRadius: 10, padding: 12, maxHeight: 150, overflow: "auto", fontSize: 13, color: "#991b1b", lineHeight: 1.8 }}>
                {importResult.unmatched.map((s, i) => <div key={i}>· {s}</div>)}
              </div>
              <div style={{ fontSize: 12, color: T.textMuted, marginTop: 6 }}>※ 성도 목록을 먼저 가져온 후 심방 기록을 가져오면 매칭률이 높아집니다.</div>
            </div>
          )}

          <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
            <button onClick={() => setImportResult(null)} style={{ ...S.btn, background: T.borderLight, color: T.textSub }}>취소</button>
            <button onClick={confirmImport} style={{ ...S.btn, background: T.primary, color: "#fff", padding: "10px 24px" }}>
              <CheckCircle size={15}/>
              {isMembers ? `${importResult.count}명 등록하기` : `${importResult.count}건 가져오기`}
            </button>
          </div>
        </div>
      </div>
    );
  };

  // ── Dashboard ──
  const Dashboard = () => {
    const recent = [...data.visits].sort((a, b) => b.date.localeCompare(a.date)).slice(0, 5).map(v => ({ ...v, member: data.members.find(m => m.id === v.memberId) }));
    const StatCard = ({ icon: Icon, label, value, color }) => (
      <div style={{ ...S.card, padding: 18, display: "flex", alignItems: "center", gap: 14 }}>
        <div style={{ width: 46, height: 46, borderRadius: 13, background: color + "15", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}><Icon size={21} color={color}/></div>
        <div><div style={{ fontSize: 26, fontWeight: 800, lineHeight: 1 }}>{value}</div><div style={{ fontSize: 12, color: T.textSub, marginTop: 3 }}>{label}</div></div>
      </div>
    );

    const isEmpty = data.members.length === 0;

    if (isEmpty) return (
      <div>
        <div style={{ marginBottom: 28 }}>
          <h1 style={{ fontSize: 26, fontWeight: 800, margin: 0 }}>홍성교회 <span style={{ color: T.primary }}>성도관리</span></h1>
          <p style={{ color: T.textMuted, fontSize: 13, margin: "4px 0 0" }}>시작하기</p>
        </div>
        <div style={{ ...S.card, padding: 40, textAlign: "center" }}>
          <Database size={48} color={T.primary} style={{ marginBottom: 16 }}/>
          <h2 style={{ fontSize: 20, fontWeight: 800, margin: "0 0 8px" }}>데이터를 가져와주세요</h2>
          <p style={{ color: T.textSub, fontSize: 14, margin: "0 0 24px", lineHeight: 1.7 }}>
            디모데watching에서 내보낸 엑셀 파일로<br/>성도 목록과 심방 기록을 한 번에 가져올 수 있습니다.
          </p>
          <div style={{ display: "flex", flexDirection: "column", gap: 12, maxWidth: 360, margin: "0 auto" }}>
            <div style={{ ...S.card, padding: 16, display: "flex", alignItems: "center", gap: 14, textAlign: "left", marginBottom: 0 }}>
              <div style={{ width: 36, height: 36, borderRadius: 10, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, fontSize: 16, fontWeight: 800, color: T.primary }}>1</div>
              <div style={{ flex: 1 }}>
                <div style={{ fontSize: 14, fontWeight: 700 }}>성도 목록 가져오기</div>
                <div style={{ fontSize: 12, color: T.textMuted }}>디모데 교인 엑셀 파일 (.xlsx)</div>
              </div>
              <label style={{ ...S.btn, background: T.primary, color: "#fff", cursor: "pointer", padding: "6px 14px" }}><Upload size={14}/>파일 선택<input type="file" accept=".xlsx,.xls" onChange={importDimodeMembers} style={{ display: "none" }}/></label>
            </div>
            <div style={{ ...S.card, padding: 16, display: "flex", alignItems: "center", gap: 14, textAlign: "left", marginBottom: 0, opacity: 0.5 }}>
              <div style={{ width: 36, height: 36, borderRadius: 10, background: T.borderLight, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, fontSize: 16, fontWeight: 800, color: T.textMuted }}>2</div>
              <div style={{ flex: 1 }}>
                <div style={{ fontSize: 14, fontWeight: 700, color: T.textMuted }}>심방 기록 가져오기</div>
                <div style={{ fontSize: 12, color: T.textMuted }}>성도 등록 후 진행 가능</div>
              </div>
            </div>
          </div>
        </div>
      </div>
    );

    return (
      <div>
        <div style={{ marginBottom: 28 }}>
          <h1 style={{ fontSize: 26, fontWeight: 800, margin: 0 }}>홍성교회 <span style={{ color: T.primary }}>성도관리</span></h1>
          <p style={{ color: T.textMuted, fontSize: 13, margin: "4px 0 0" }}>{formatDate(today())} 기준</p>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(165px, 1fr))", gap: 12, marginBottom: 28 }}>
          <StatCard icon={Users} label="전체 성도" value={stats.totalMembers} color={T.primary}/>
          <StatCard icon={Calendar} label="이번 달 심방" value={stats.thisMonth} color={T.success}/>
          <StatCard icon={Calendar} label="지난 달 심방" value={stats.lastMonth} color={T.textSub}/>
          <StatCard icon={AlertTriangle} label="90일 초과" value={stats.overdue90} color={stats.overdue90 > 0 ? T.danger : T.success}/>
        </div>
        <div className="dash-grid" style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
          <div style={{ minWidth: 0 }}>
            <h3 style={{ fontSize: 15, fontWeight: 700, margin: "0 0 10px", display: "flex", alignItems: "center", gap: 6 }}><ClipboardList size={16} color={T.primary}/>최근 심방</h3>
            {recent.length === 0 ? <div style={{ ...S.card, color: T.textSub, padding: 24, textAlign: "center" }}>심방 기록이 없습니다</div> : recent.map(v => (
              <div key={v.id} style={{ ...S.card, padding: 14, cursor: "pointer" }} onClick={() => { if (v.member) { setSelectedMember(v.member); setView("detail"); } }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <div style={{ width: 32, height: 32, borderRadius: 10, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 13, fontWeight: 800, color: T.primaryDark }}>{v.member?.name?.[0] || "?"}</div>
                    <div><span style={{ fontSize: 14, fontWeight: 700 }}>{v.member?.name || "삭제됨"}</span><span style={{ fontSize: 12, color: T.textMuted, marginLeft: 6 }}>{v.type}</span></div>
                  </div>
                  <span style={{ fontSize: 12, color: T.textMuted }}>{formatDate(v.date)}</span>
                </div>
                <p style={{ margin: "6px 0 0", fontSize: 13, color: T.textSub, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{v.content}</p>
              </div>
            ))}
          </div>
          <div style={{ minWidth: 0 }}>
            <h3 style={{ fontSize: 15, fontWeight: 700, margin: "0 0 10px", color: T.danger, display: "flex", alignItems: "center", gap: 6 }}><AlertTriangle size={16}/>심방 필요</h3>
            {overdueMembers.slice(0, 5).length === 0 ? <div style={{ ...S.card, color: T.success, textAlign: "center", padding: 32 }}><CheckCircle size={24} style={{ marginBottom: 6 }}/><br/>모든 성도를 잘 돌보고 계십니다!</div> :
              overdueMembers.slice(0, 5).map(m => (
                <div key={m.id} style={{ ...S.card, padding: 14, cursor: "pointer", borderLeft: `3px solid ${m.days >= 180 ? T.danger : T.warn}` }} onClick={() => { setSelectedMember(m); setView("detail"); }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                    <span style={{ fontSize: 14, fontWeight: 700 }}>{m.name} <span style={{ fontWeight: 400, color: T.textMuted, fontSize: 12 }}>{m.role}</span></span>
                    <span style={{ fontSize: 13, fontWeight: 800, color: m.days >= 180 ? T.danger : T.warn }}>{m.days === Infinity ? "미심방" : `${m.days}일`}</span>
                  </div>
                  {m.lastVisit && <span style={{ fontSize: 12, color: T.textMuted }}>마지막: {formatDate(m.lastVisit)}</span>}
                </div>
              ))
            }
            {overdueMembers.length > 5 && <button onClick={() => setView("overdue")} style={{ ...S.btn, width: "100%", justifyContent: "center", marginTop: 4, background: T.borderLight, color: T.textSub }}>전체 보기 ({overdueMembers.length}명)</button>}
          </div>
        </div>
      </div>
    );
  };

  // ── Members List ──
  const MembersList = () => (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16, flexWrap: "wrap", gap: 8 }}>
        <h2 style={{ fontSize: 20, fontWeight: 800, margin: 0 }}>성도 관리 <span style={{ color: T.primary, fontSize: 16 }}>({filteredMembers.length}명)</span></h2>
        <button onClick={() => setShowForm({})} style={{ ...S.btn, background: T.primary, color: "#fff" }}><UserPlus size={15}/>성도 등록</button>
      </div>
      <div style={{ ...S.card, display: "flex", flexDirection: "column", gap: 10, marginBottom: 14 }}>
        <div style={{ position: "relative" }}>
          <Search size={16} style={{ position: "absolute", left: 12, top: 11, color: T.textMuted }}/>
          <input style={{ ...S.input, paddingLeft: 38 }} placeholder="이름, 연락처, 주소, 직장, 배우자, 메모로 검색..." value={searchQuery} onChange={e => setSearchQuery(e.target.value)}/>
        </div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          <select style={{ ...S.input, width: "auto", fontSize: 13 }} value={filterRole} onChange={e => setFilterRole(e.target.value)}><option>전체</option>{MEMBER_ROLES.map(r => <option key={r}>{r}</option>)}</select>
          <select style={{ ...S.input, width: "auto", fontSize: 13 }} value={sortBy} onChange={e => setSortBy(e.target.value)}><option value="name">이름순</option><option value="recent">최근심방순</option><option value="overdue">오래된순</option></select>
        </div>
      </div>
      {filteredMembers.map(m => (
        <div key={m.id} style={{ ...S.card, padding: 16, cursor: "pointer" }} onClick={() => { setSelectedMember(m); setView("detail"); }}
          onMouseEnter={e => { e.currentTarget.style.borderColor = T.primary; e.currentTarget.style.boxShadow = T.shadowMd; }} onMouseLeave={e => { e.currentTarget.style.borderColor = T.border; e.currentTarget.style.boxShadow = T.shadow; }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
              <div style={{ width: 42, height: 42, borderRadius: 12, background: `linear-gradient(135deg, ${T.primaryLight}, ${T.primaryMid})`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 15, fontWeight: 800, color: T.primaryDark, flexShrink: 0 }}>{m.name?.[0]}</div>
              <div>
                <div style={{ display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap" }}>
                  <span style={{ fontSize: 15, fontWeight: 700 }}>{m.name}</span>
                  <span style={{ fontSize: 12, color: T.textMuted }}>{m.role}</span>
                  {m.status && <span style={{ fontSize: 11, color: T.textMuted }}>· {m.status}</span>}
                </div>
                <div style={{ display: "flex", gap: 10, marginTop: 2, flexWrap: "wrap" }}>
                  {m.phone && <span style={{ fontSize: 12, color: T.textSub }}>{m.phone}</span>}
                  {m.group && <span style={{ fontSize: 12, color: T.textSub }}>{m.group}</span>}
                </div>
              </div>
            </div>
            <div style={{ textAlign: "right", flexShrink: 0 }}>
              <Badge memberId={m.id}/><div style={{ fontSize: 11, color: T.textMuted, marginTop: 3 }}>{getVisits(m.id).length}회</div>
            </div>
          </div>
        </div>
      ))}
      {filteredMembers.length === 0 && <div style={{ textAlign: "center", color: T.textSub, padding: 48 }}>검색 결과가 없습니다</div>}
    </div>
  );

  // ── Member Detail ──
  const MemberDetail = () => {
    if (!selectedMember) return null;
    const m = data.members.find(x => x.id === selectedMember.id);
    if (!m) return null;
    const visits = getVisits(m.id);
    return (
      <div>
        <button onClick={() => { setSelectedMember(null); setView("members"); }} style={{ ...S.btn, background: T.borderLight, color: T.textSub, marginBottom: 16 }}><ChevronLeft size={16}/>목록으로</button>
        <div style={S.card}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", flexWrap: "wrap", gap: 12 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
              <div style={{ width: 58, height: 58, borderRadius: 18, background: `linear-gradient(135deg, ${T.primary}, ${T.primaryDark})`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, fontWeight: 800, color: "#fff", boxShadow: "0 4px 12px rgba(59,130,246,0.3)" }}>{m.name?.[0]}</div>
              <div>
                <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
                  <span style={{ fontSize: 22, fontWeight: 800 }}>{m.name}</span>
                  <span style={{ fontSize: 12, padding: "3px 10px", borderRadius: 99, background: T.primaryLight, color: T.primaryDark, fontWeight: 700 }}>{m.role}</span>
                  <Badge memberId={m.id}/>
                </div>
                <div style={{ color: T.textMuted, fontSize: 13, marginTop: 3 }}>{m.group}{m.status ? ` · ${m.status}` : ""}</div>
              </div>
            </div>
            <div style={{ display: "flex", gap: 6 }}>
              <button onClick={() => setShowForm(m)} style={{ ...S.btn, background: T.primaryLight, color: T.primaryDark }}><Edit3 size={13}/>수정</button>
              <button onClick={() => deleteMember(m.id)} style={{ ...S.btn, background: T.dangerLight, color: T.danger }}><Trash2 size={13}/>삭제</button>
            </div>
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))", gap: 10, marginTop: 20, padding: 18, background: T.bg, borderRadius: 12 }}>
            {m.phone && <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 14 }}><div style={{ width: 28, height: 28, borderRadius: 8, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center" }}><Phone size={13} color={T.primary}/></div>{m.phone}</div>}
            {m.address && <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 14 }}><div style={{ width: 28, height: 28, borderRadius: 8, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center" }}><MapPin size={13} color={T.primary}/></div><span style={{ wordBreak: "break-all" }}>{m.address}</span></div>}
            {m.workplace && <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 14 }}><div style={{ width: 28, height: 28, borderRadius: 8, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center" }}><Briefcase size={13} color={T.primary}/></div>{m.workplace}</div>}
            {m.spouse && <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 14 }}><div style={{ width: 28, height: 28, borderRadius: 8, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center" }}><Heart size={13} color={T.primary}/></div>배우자: {m.spouse}</div>}
            {m.birth && <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 14 }}><div style={{ width: 28, height: 28, borderRadius: 8, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center" }}><Heart size={13} color={T.primary}/></div>생일: {formatDate(m.birth)}</div>}
            {m.joinDate && <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 14 }}><div style={{ width: 28, height: 28, borderRadius: 8, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center" }}><Calendar size={13} color={T.primary}/></div>등록: {formatDate(m.joinDate)}</div>}
          </div>
          {m.notes && <div style={{ marginTop: 14, padding: "10px 14px", background: T.accentLight, borderRadius: 10, fontSize: 14, color: "#92400e", borderLeft: `3px solid ${T.accent}` }}>{m.notes}</div>}
        </div>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", margin: "24px 0 12px" }}>
          <h3 style={{ margin: 0, fontSize: 16, fontWeight: 800 }}>심방 기록 <span style={{ color: T.primary }}>{visits.length}건</span></h3>
          <button onClick={() => setVisitForm(m.id)} style={{ ...S.btn, background: T.primary, color: "#fff", fontSize: 13 }}><Plus size={14}/>심방 추가</button>
        </div>
        {visits.length === 0 ? <div style={{ ...S.card, textAlign: "center", color: T.textSub, padding: 40 }}>아직 심방 기록이 없습니다</div> :
          visits.map(v => (
            <div key={v.id} style={S.card}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 14, fontWeight: 800, color: T.primaryDark }}>{formatDate(v.date)}</span>
                  <span style={{ fontSize: 11, padding: "2px 10px", borderRadius: 99, background: T.primaryLight, color: T.primaryDark, fontWeight: 600 }}>{v.type}</span>
                </div>
                <div style={{ display: "flex", gap: 4 }}>
                  <button onClick={() => setEditingVisit(v)} style={{ ...S.btn, padding: "5px 10px", background: T.primaryLight, color: T.primaryDark, fontSize: 12 }}><Pencil size={12}/>수정</button>
                  <button onClick={() => deleteVisit(v.id)} style={{ ...S.btn, padding: "5px 10px", background: T.borderLight, color: T.textMuted, fontSize: 12 }}><Trash2 size={12}/>삭제</button>
                </div>
              </div>
              <p style={{ margin: 0, fontSize: 14, lineHeight: 1.85, color: "#374151", whiteSpace: "pre-wrap" }}>{v.content}</p>
            </div>
          ))
        }
      </div>
    );
  };

  // ── Visit Search ──
  const VisitSearch = () => {
    const aiExamples = [
      "질병에 걸리신 성도들을 찾아줘",
      "기도제목이 있는 성도를 정리해줘",
      "가정 문제(부부, 자녀)가 있는 성도",
      "새가족 정착 현황을 알려줘",
      "최근 입원하거나 수술한 성도",
      "직장을 잃거나 사업이 어려운 성도",
    ];
    return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16, flexWrap: "wrap", gap: 8 }}>
        <h2 style={{ fontSize: 20, fontWeight: 800, margin: 0 }}>심방 검색</h2>
        <div style={{ display: "flex", background: T.borderLight, borderRadius: 10, padding: 3 }}>
          <button onClick={() => setAiMode(false)} style={{ ...S.btn, padding: "6px 14px", background: !aiMode ? "#fff" : "transparent", color: !aiMode ? T.text : T.textMuted, boxShadow: !aiMode ? T.shadow : "none", borderRadius: 8 }}><Search size={14}/>키워드</button>
          <button onClick={() => setAiMode(true)} style={{ ...S.btn, padding: "6px 14px", background: aiMode ? "#fff" : "transparent", color: aiMode ? T.primaryDark : T.textMuted, boxShadow: aiMode ? T.shadow : "none", borderRadius: 8 }}><Sparkles size={14}/>AI 검색</button>
        </div>
      </div>

      {!aiMode ? (
        <>
          <div style={S.card}><div style={{ position: "relative" }}><Search size={16} style={{ position: "absolute", left: 12, top: 11, color: T.textMuted }}/><input style={{ ...S.input, paddingLeft: 38 }} placeholder="심방 내용 키워드로 검색 (예: 수술, 기도제목, 결혼...)" value={visitSearchQuery} onChange={e => setVisitSearchQuery(e.target.value)}/></div></div>
          {visitSearchQuery && <div style={{ fontSize: 13, color: T.textSub, margin: "14px 0 8px" }}>검색 결과: <strong style={{ color: T.text }}>{visitSearchResults.length}건</strong></div>}
          {visitSearchResults.map(v => (
            <div key={v.id} style={{ ...S.card, cursor: "pointer", borderLeft: `3px solid ${T.accent}` }} onClick={() => { if (v.member) { setSelectedMember(v.member); setView("detail"); } }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}><span style={{ fontWeight: 800, color: T.primaryDark }}>{v.member?.name || "삭제됨"}</span><span style={{ fontSize: 11, padding: "2px 8px", borderRadius: 6, background: T.primaryLight, color: T.primaryDark, fontWeight: 600 }}>{v.type}</span></div>
                <span style={{ fontSize: 12, color: T.textMuted }}>{formatDate(v.date)}</span>
              </div>
              <p style={{ margin: 0, fontSize: 14, lineHeight: 1.7, color: "#374151" }}>{v.content?.split(new RegExp(`(${visitSearchQuery.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')})`, "gi")).map((part, i) => part.toLowerCase() === visitSearchQuery.toLowerCase() ? <mark key={i} style={{ background: "#fde68a", padding: "1px 3px", borderRadius: 3 }}>{part}</mark> : part)}</p>
            </div>
          ))}
          {visitSearchQuery && !visitSearchResults.length && <div style={{ textAlign: "center", color: T.textSub, padding: 48 }}>검색 결과가 없습니다</div>}
          {!visitSearchQuery && <div style={{ textAlign: "center", color: T.textMuted, padding: 48 }}><FileText size={36} style={{ marginBottom: 8 }}/><br/><span style={{ fontSize: 14 }}>심방 내용에서 키워드를 검색합니다</span><br/><span style={{ fontSize: 13 }}>예) "수술", "기도제목", "이사", "결혼"</span></div>}
        </>
      ) : (
        <>
          <div style={{ ...S.card, border: `1.5px solid ${T.primary}`, background: T.primaryLight }}>
            <div style={{ display: "flex", gap: 8 }}>
              <div style={{ position: "relative", flex: 1 }}>
                <Sparkles size={16} style={{ position: "absolute", left: 12, top: 11, color: T.primary }}/>
                <input
                  style={{ ...S.input, paddingLeft: 38, background: "#fff", borderColor: T.primaryMid }}
                  placeholder="자연어로 질문하세요 (예: 질병에 걸리신 성도들을 찾아줘)"
                  value={aiQuery}
                  onChange={e => setAiQuery(e.target.value)}
                  onKeyDown={e => { if (e.key === "Enter") runAiSearch(); }}
                />
              </div>
              <button onClick={runAiSearch} disabled={!aiQuery.trim()} style={{ ...S.btn, background: T.primary, color: "#fff", opacity: !aiQuery.trim() ? 0.6 : 1, padding: "8px 20px" }}>
                <Sparkles size={14}/>검색
              </button>
            </div>
            {!aiResults && (
              <div style={{ marginTop: 14 }}>
                <div style={{ fontSize: 12, color: T.textSub, marginBottom: 8 }}>이런 질문을 해보세요:</div>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                  {aiExamples.map((ex, i) => (
                    <button key={i} onClick={() => runAiSearch(ex)} style={{ ...S.btn, padding: "5px 12px", background: "#fff", color: T.primaryDark, fontSize: 12, border: `1px solid ${T.primaryMid}`, borderRadius: 20 }}>{ex}</button>
                  ))}
                </div>
              </div>
            )}
          </div>

          {aiResults && (
            <div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", margin: "16px 0 10px" }}>
                <div style={{ fontSize: 13, color: T.textSub }}>
                  "<strong style={{ color: T.text }}>{aiResults.query}</strong>" 검색 결과: <strong style={{ color: T.primary }}>{aiResults.results.length}명</strong>
                  <span style={{ color: T.textMuted, marginLeft: 8 }}>(전체 {aiResults.totalVisits}건에서 검색)</span>
                  {aiResults.matchedVisits > 0 && <span style={{ color: T.textMuted, marginLeft: 4 }}>· 관련 심방 {aiResults.matchedVisits}건</span>}
                </div>
              </div>

              {aiResults.results.length === 0 ? (
                <div style={{ ...S.card, textAlign: "center", padding: 40, color: T.textSub }}>
                  {aiResults.error ? (aiResults.errorMsg || "AI 검색 오류. 다시 시도해주세요.") : "해당하는 성도를 찾지 못했습니다. 다른 질문을 시도해보세요."}
                </div>
              ) : (
                aiResults.results.map((r, i) => (
                  <div key={i} style={{ ...S.card, cursor: r.member ? "pointer" : "default", borderLeft: `3px solid ${
                    r.category?.includes("질병") || r.category?.includes("건강") ? T.danger :
                    r.category?.includes("기도") ? T.primary :
                    r.category?.includes("가정") || r.category?.includes("부부") || r.category?.includes("자녀") ? T.warn :
                    r.category?.includes("새가족") ? T.success : T.accent
                  }` }} onClick={() => { if (r.member) { setSelectedMember(r.member); setView("detail"); } }}>
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                        <div style={{ width: 34, height: 34, borderRadius: 10, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 14, fontWeight: 800, color: T.primaryDark }}>{r.name?.[0]}</div>
                        <span style={{ fontWeight: 800, fontSize: 15, color: T.primaryDark }}>{r.name}</span>
                        {r.category && <span style={{ fontSize: 11, padding: "2px 8px", borderRadius: 6, fontWeight: 600, background:
                          r.category?.includes("질병") || r.category?.includes("건강") ? T.dangerLight :
                          r.category?.includes("기도") ? T.primaryLight :
                          r.category?.includes("가정") ? T.warnLight :
                          r.category?.includes("새가족") ? T.successLight : T.borderLight,
                          color:
                          r.category?.includes("질병") || r.category?.includes("건강") ? T.danger :
                          r.category?.includes("기도") ? T.primaryDark :
                          r.category?.includes("가정") ? "#b45309" :
                          r.category?.includes("새가족") ? T.success : T.textSub
                        }}>{r.category}</span>}
                      </div>
                      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                        {r.visitCount > 1 && <span style={{ fontSize: 11, color: T.textMuted }}>관련 {r.visitCount}건</span>}
                        {r.date && <span style={{ fontSize: 12, color: T.textMuted }}>{formatDate(r.date)}</span>}
                        {r.member && <ChevronRight size={14} color={T.textMuted}/>}
                      </div>
                    </div>
                    <p style={{ margin: 0, fontSize: 14, lineHeight: 1.75, color: "#374151" }}>{r.summary}</p>
                  </div>
                ))
              )}
            </div>
          )}
        </>
      )}
    </div>
    );
  };

  // ── Overdue ──
  const OverdueView = () => (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16, flexWrap: "wrap", gap: 8 }}>
        <h2 style={{ fontSize: 20, fontWeight: 800, margin: 0 }}>심방 현황</h2>
        <select style={{ ...S.input, width: "auto", fontSize: 13 }} value={overdueFilter} onChange={e => setOverdueFilter(Number(e.target.value))}><option value={30}>30일 이상</option><option value={60}>60일 이상</option><option value={90}>90일 이상</option><option value={180}>180일 이상</option></select>
      </div>
      <div style={{ ...S.card, textAlign: "center", padding: 16, background: overdueMembers.length > 0 ? T.dangerLight : T.successLight }}>{overdueMembers.length > 0 ? <span style={{ color: T.danger, fontWeight: 800 }}>{overdueFilter}일 이상 심방 필요: {overdueMembers.length}명</span> : <span style={{ color: T.success, fontWeight: 800 }}>모든 성도를 잘 돌보고 계십니다!</span>}</div>
      {overdueMembers.map(m => (
        <div key={m.id} style={{ ...S.card, padding: 16, cursor: "pointer", borderLeft: `3px solid ${m.days >= 180 ? T.danger : m.days >= 90 ? T.warn : T.textMuted}` }} onClick={() => { setSelectedMember(m); setView("detail"); }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
              <div style={{ width: 38, height: 38, borderRadius: 12, background: T.primaryLight, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 14, fontWeight: 800, color: T.primaryDark }}>{m.name?.[0]}</div>
              <div><span style={{ fontSize: 14, fontWeight: 700 }}>{m.name}</span><span style={{ fontSize: 12, color: T.textMuted, marginLeft: 6 }}>{m.role}</span></div>
            </div>
            <div style={{ textAlign: "right" }}><div style={{ fontSize: 15, fontWeight: 800, color: m.days >= 180 ? T.danger : T.warn }}>{m.days === Infinity ? "미심방" : `${m.days}일`}</div><div style={{ fontSize: 11, color: T.textMuted }}>{m.lastVisit ? `마지막: ${formatDate(m.lastVisit)}` : "기록 없음"}</div></div>
          </div>
        </div>
      ))}
    </div>
  );

  // ── Settings ──
  const SettingsView = () => (
    <div>
      <h2 style={{ fontSize: 20, fontWeight: 800, margin: "0 0 20px" }}>설정</h2>

      {/* NAS 연동 */}
      <div style={{ ...S.card, border: `2px solid ${nasStatus === "connected" ? T.success : T.border}`, background: nasStatus === "connected" ? T.successLight : "#fff" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
          <h3 style={{ fontSize: 16, fontWeight: 800, margin: 0, display: "flex", alignItems: "center", gap: 8, color: nasStatus === "connected" ? T.success : T.text }}>
            {nasStatus === "connected" ? <Cloud size={18}/> : <CloudOff size={18}/>}
            NAS 연동 (PC↔핸드폰 동기화)
          </h3>
          {nasStatus === "connected" && <span style={{ fontSize: 12, padding: "3px 10px", borderRadius: 99, background: T.success, color: "#fff", fontWeight: 700 }}>연결됨</span>}
          {nasStatus === "disconnected" && <span style={{ fontSize: 12, padding: "3px 10px", borderRadius: 99, background: T.danger, color: "#fff", fontWeight: 700 }}>연결 실패</span>}
          {nasStatus === "testing" && <span style={{ fontSize: 12, padding: "3px 10px", borderRadius: 99, background: T.accent, color: "#fff", fontWeight: 700 }}>테스트 중...</span>}
        </div>

        {nasStatus === "connected" ? (
          <div>
            <div style={{ background: "#fff", borderRadius: 10, padding: 14, marginBottom: 10 }}>
              <div style={{ fontSize: 13, color: T.textSub, lineHeight: 1.8 }}>
                NAS 주소: <strong style={{ color: T.text }}>{nasSettings.url}</strong><br/>
                목회자 ID: <strong style={{ color: T.text }}>{nasSettings.pastorId}</strong>
              </div>
            </div>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
              <button onClick={syncFromNas} style={{ ...S.btn, background: T.primaryLight, color: T.primaryDark }}><Cloud size={14}/>NAS에서 불러오기</button>
              <button onClick={() => store.save(data).then(() => showToast("NAS에 동기화 완료"))} style={{ ...S.btn, background: T.primaryLight, color: T.primaryDark }}><Upload size={14}/>NAS에 저장</button>
              <button onClick={disconnectNas} style={{ ...S.btn, background: T.borderLight, color: T.textSub }}><CloudOff size={14}/>연결 해제</button>
            </div>
          </div>
        ) : (
          <div>
            <p style={{ fontSize: 13, color: T.textSub, margin: "0 0 14px" }}>Synology NAS에 연결하면 PC와 핸드폰에서 같은 데이터를 사용할 수 있습니다.</p>
            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              <div>
                <label style={S.label}>NAS API 주소 *</label>
                <input style={S.input} value={nasSettings.url} onChange={e => setNasSettings(p => ({ ...p, url: e.target.value }))} placeholder="https://your-nas.synology.me/care/api.php"/>
                <div style={{ fontSize: 11, color: T.textMuted, marginTop: 3 }}>예: https://홍성교회.synology.me/care/api.php</div>
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
                <div>
                  <label style={S.label}>목회자 ID *</label>
                  <input style={S.input} value={nasSettings.pastorId} onChange={e => setNasSettings(p => ({ ...p, pastorId: e.target.value }))} placeholder="예: 정승찬"/>
                  <div style={{ fontSize: 11, color: T.textMuted, marginTop: 3 }}>각 목회자별 고유 이름</div>
                </div>
                <div>
                  <label style={S.label}>접속 키</label>
                  <input style={S.input} value={nasSettings.accessKey} onChange={e => setNasSettings(p => ({ ...p, accessKey: e.target.value }))} placeholder="hongsung2026"/>
                </div>
              </div>
              <button onClick={saveNasConfig} disabled={nasStatus === "testing"} style={{ ...S.btn, background: T.primary, color: "#fff", padding: "10px 20px", justifyContent: "center", opacity: nasStatus === "testing" ? 0.6 : 1 }}>
                {nasStatus === "testing" ? <><Wifi size={14}/>연결 테스트 중...</> : <><Cloud size={14}/>NAS 연결하기</>}
              </button>
            </div>
          </div>
        )}
      </div>

      {/* 디모데 가져오기 */}
      <div style={{ ...S.card, border: `2px solid ${T.primary}`, background: T.primaryLight }}>
        <h3 style={{ fontSize: 16, fontWeight: 800, marginBottom: 4, display: "flex", alignItems: "center", gap: 8, color: T.primaryDark }}><Database size={18}/>디모데watching 데이터 가져오기</h3>
        <p style={{ fontSize: 13, color: T.textSub, margin: "0 0 16px" }}>디모데에서 내보낸 엑셀 파일(.xlsx)을 바로 가져옵니다.</p>

        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          <div style={{ background: "#fff", borderRadius: 12, padding: 16, display: "flex", alignItems: "center", gap: 14 }}>
            <div style={{ width: 36, height: 36, borderRadius: 10, background: T.primaryMid, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, fontSize: 16, fontWeight: 800, color: T.primaryDark }}>1</div>
            <div style={{ flex: 1 }}>
              <div style={{ fontSize: 14, fontWeight: 700 }}>성도 목록 가져오기</div>
              <div style={{ fontSize: 12, color: T.textMuted }}>디모데 교인 엑셀 → 성도 자동 등록 (ID로 중복 방지)</div>
            </div>
            <label style={{ ...S.btn, background: T.primary, color: "#fff", cursor: "pointer" }}><Upload size={14}/>파일 선택<input type="file" accept=".xlsx,.xls" onChange={importDimodeMembers} style={{ display: "none" }}/></label>
          </div>
          <div style={{ background: "#fff", borderRadius: 12, padding: 16, display: "flex", alignItems: "center", gap: 14 }}>
            <div style={{ width: 36, height: 36, borderRadius: 10, background: T.primaryMid, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, fontSize: 16, fontWeight: 800, color: T.primaryDark }}>2</div>
            <div style={{ flex: 1 }}>
              <div style={{ fontSize: 14, fontWeight: 700 }}>심방 기록 가져오기</div>
              <div style={{ fontSize: 12, color: T.textMuted }}>디모데 심방 엑셀 → 디모데 ID로 자동 매칭</div>
            </div>
            <label style={{ ...S.btn, background: data.members.length > 0 ? T.primary : T.textMuted, color: "#fff", cursor: data.members.length > 0 ? "pointer" : "default", opacity: data.members.length > 0 ? 1 : 0.5 }}>
              <Upload size={14}/>파일 선택
              <input type="file" accept=".xlsx,.xls" onChange={importDimodeVisits} style={{ display: "none" }} disabled={data.members.length === 0}/>
            </label>
          </div>
        </div>
        {data.members.length === 0 && <div style={{ background: T.warnLight, borderRadius: 8, padding: "8px 12px", marginTop: 12, fontSize: 12, color: "#92400e", display: "flex", alignItems: "center", gap: 6 }}><Info size={13}/>성도 목록을 먼저 가져와야 심방 기록을 매칭할 수 있습니다.</div>}
      </div>

      {/* CSV */}
      <div style={S.card}>
        <h3 style={{ fontSize: 15, fontWeight: 800, marginBottom: 12, display: "flex", alignItems: "center", gap: 6 }}><Download size={16} color={T.primary}/>CSV 내보내기</h3>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}><button onClick={exportMembersCSV} style={{ ...S.btn, background: T.primaryLight, color: T.primaryDark }}><Users size={14}/>성도 목록</button><button onClick={exportVisitsCSV} style={{ ...S.btn, background: T.primaryLight, color: T.primaryDark }}><ClipboardList size={14}/>심방 기록</button></div>
      </div>

      {/* JSON */}
      <div style={S.card}>
        <h3 style={{ fontSize: 15, fontWeight: 800, marginBottom: 12, display: "flex", alignItems: "center", gap: 6 }}><FileText size={16} color={T.accent}/>전체 백업 (JSON)</h3>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}><button onClick={exportJSON} style={{ ...S.btn, background: T.accentLight, color: "#92400e" }}><Download size={14}/>전체 백업</button><label style={{ ...S.btn, background: T.borderLight, color: T.textSub, cursor: "pointer" }}><Upload size={14}/>백업 복원<input type="file" accept=".json" onChange={importJSON} style={{ display: "none" }}/></label></div>
      </div>

      {/* Stats */}
      <div style={S.card}><h3 style={{ fontSize: 15, fontWeight: 800, marginBottom: 6 }}>현재 데이터</h3><div style={{ fontSize: 14, color: T.textSub }}>성도 <strong style={{ color: T.text }}>{data.members.length}명</strong> · 심방 <strong style={{ color: T.text }}>{data.visits.length}건</strong></div></div>

      {/* Reset */}
      <div style={{ ...S.card, borderColor: "#fca5a5" }}>
        <h3 style={{ fontSize: 15, fontWeight: 800, color: T.danger, marginBottom: 8 }}>데이터 초기화</h3>
        <button onClick={() => { if (confirm("정말 모든 데이터를 삭제하시겠습니까?")) { setData({ members: [], visits: [] }); showToast("초기화 완료", "warn"); }}} style={{ ...S.btn, background: T.dangerLight, color: T.danger }}><Trash2 size={14}/>초기화</button>
      </div>
    </div>
  );

  // ── Render ──
  return (
    <div style={{ display: "flex", minHeight: "100vh", fontFamily: "'Noto Sans KR', -apple-system, sans-serif", background: T.bg, color: T.text }}>
      <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;600;700;800&display=swap" rel="stylesheet"/>
      <style>{`* { box-sizing: border-box; } body { margin: 0; } ::selection { background: ${T.primaryMid}; } input:focus, select:focus, textarea:focus { border-color: ${T.primary} !important; box-shadow: 0 0 0 3px ${T.primaryLight}; } @keyframes spin { to { transform: rotate(360deg); } } @media (max-width: 767px) { .sb { display: none !important; } .mn { margin-left: 0 !important; padding: 14px !important; } .dash-grid { grid-template-columns: 1fr !important; } } @media (min-width: 768px) { .mb { display: none !important; } } .nb:hover { background: ${T.sidebarActive} !important; }`}</style>

      <nav className="sb" style={{ width: 230, background: T.sidebar, color: "#fff", padding: "28px 0", display: "flex", flexDirection: "column", position: "fixed", top: 0, left: 0, height: "100vh", zIndex: 50 }}>
        <div style={{ padding: "0 22px", marginBottom: 32 }}><div style={{ fontSize: 18, fontWeight: 800 }}>홍성교회</div><div style={{ fontSize: 12, opacity: 0.5, marginTop: 2 }}>성도관리 시스템</div></div>
        {navItems.map(n => {
          const a = view === n.id || (view === "detail" && n.id === "members");
          return <button key={n.id} className="nb" onClick={() => { setView(n.id); setSelectedMember(null); }} style={{ display: "flex", alignItems: "center", gap: 10, padding: "11px 22px", border: "none", background: a ? T.sidebarActive : "transparent", color: "#fff", cursor: "pointer", fontSize: 14, fontWeight: a ? 700 : 400, textAlign: "left", borderLeft: a ? `3px solid ${T.primary}` : "3px solid transparent" }}><n.icon size={17}/>{n.label}</button>;
        })}
      </nav>

      <div className="mb" style={{ position: "fixed", top: 0, left: 0, right: 0, background: T.sidebar, color: "#fff", padding: "6px 8px", display: "flex", justifyContent: "space-around", alignItems: "center", zIndex: 50 }}>
        {navItems.map(n => {
          const a = view === n.id || (view === "detail" && n.id === "members");
          return <button key={n.id} onClick={() => { setView(n.id); setSelectedMember(null); }} style={{ padding: "6px 10px", border: "none", background: a ? T.sidebarActive : "transparent", color: "#fff", borderRadius: 8, cursor: "pointer", fontSize: 10, display: "flex", flexDirection: "column", alignItems: "center", gap: 2 }}><n.icon size={16}/><span>{n.label}</span></button>;
        })}
      </div>

      <main className="mn" style={{ marginLeft: 230, flex: 1, padding: "28px 36px", minHeight: "100vh", maxWidth: 1100 }}>
        <div style={{ paddingTop: typeof window !== "undefined" && window.innerWidth < 768 ? 58 : 0 }}>
          {view === "dashboard" && Dashboard()}
          {view === "members" && MembersList()}
          {view === "detail" && MemberDetail()}
          {view === "visitSearch" && VisitSearch()}
          {view === "overdue" && OverdueView()}
          {view === "settings" && SettingsView()}
        </div>
      </main>

      {showForm && <MemberForm member={showForm.id ? showForm : null} onSave={showForm.id ? updateMember : addMember} onCancel={() => setShowForm(null)}/>}
      {visitForm && <VisitFormModal memberId={visitForm} onSave={addVisit} onCancel={() => setVisitForm(null)}/>}
      {editingVisit && <VisitFormModal visit={editingVisit} isEdit onSave={updateVisit} onCancel={() => setEditingVisit(null)}/>}
      <ImportResultModal/>
      {toast && <div style={{ position: "fixed", bottom: 24, left: "50%", transform: "translateX(-50%)", background: toast.type === "error" ? T.danger : toast.type === "warn" ? "#92400e" : "#065f46", color: "#fff", padding: "10px 22px", borderRadius: 12, fontSize: 14, fontWeight: 600, zIndex: 200, boxShadow: "0 8px 24px rgba(0,0,0,0.2)", display: "flex", alignItems: "center", gap: 8 }}>{toast.type === "success" ? <CheckCircle size={16}/> : <AlertTriangle size={16}/>}{toast.msg}</div>}
    </div>
  );
}
