import { useState, useRef, useCallback, useEffect } from "react";
import * as XLSX from "xlsx";

const PDFJS_CDN    = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js";
const PDFJS_WORKER = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
const MAX_BYTES    = 4 * 1024 * 1024;

// ── localStorage 기반 스토리지 ─────────────────────────────────────────────
const SK = {
  results:  "suhaeng:results",
  settings: "suhaeng:settings",
  criteria: "suhaeng:criteria",
  example:  "suhaeng:example",
};

/** @param {string} k @param {*} v */
const save = async (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch {} };
/** @param {string} k @param {*} fallback */
const load = async (k, fallback) => {
  try { const r = localStorage.getItem(k); return r ? JSON.parse(r) : fallback; } catch { return fallback; }
};
/** @param {string} k */
const del  = async (k) => { try { localStorage.removeItem(k); } catch {} };

// ── 이미지 헬퍼 ───────────────────────────────────────────────────────────────
const canvasToSafeB64 = (canvas) => {
  for (const q of [0.85, 0.70, 0.55]) {
    const b64 = canvas.toDataURL("image/jpeg", q).split(",")[1];
    if (b64.length * 0.75 <= MAX_BYTES) return b64;
  }
  const s = document.createElement("canvas");
  s.width  = Math.floor(canvas.width  / 2);
  s.height = Math.floor(canvas.height / 2);
  s.getContext("2d").drawImage(canvas, 0, 0, s.width, s.height);
  return s.toDataURL("image/jpeg", 0.80).split(",")[1];
};

const fileToB64 = (file) => new Promise((res, rej) => {
  const r = new FileReader();
  r.onload  = () => res({ b64: r.result.split(",")[1], mime: file.type || "image/jpeg" });
  r.onerror = rej;
  r.readAsDataURL(file);
});

// ── pdf.js ────────────────────────────────────────────────────────────────────
const loadPdfJs = () => new Promise((res) => {
  if (window.pdfjsLib) { res(window.pdfjsLib); return; }
  const s = document.createElement("script");
  s.src    = PDFJS_CDN;
  s.onload = () => { window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER; res(window.pdfjsLib); };
  document.head.appendChild(s);
});

const pdfToPages = async (file, onProg) => {
  const lib   = await loadPdfJs();
  const pdf   = await lib.getDocument({ data: await file.arrayBuffer() }).promise;
  const total = pdf.numPages;
  const pages = [];
  for (let i = 1; i <= total; i++) {
    onProg && onProg(i, total);
    const page     = await pdf.getPage(i);
    const viewport = page.getViewport({ scale: 1.8 });
    const canvas   = document.createElement("canvas");
    canvas.width   = viewport.width;
    canvas.height  = viewport.height;
    await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
    pages.push({
      b64:     canvasToSafeB64(canvas),
      mime:    "image/jpeg",
      preview: canvas.toDataURL("image/jpeg", 0.3),
      label:   `${file.name} — ${i}p`,
      pageNum: i,
    });
  }
  return pages;
};

// ── API 호출 (/api/ocr, /api/eval) ───────────────────────────────────────────
/**
 * Gemini OCR — 서버 /api/ocr 경유
 * @param {Array<{b64:string,mime:string}>} pageList
 */
const geminiOcr = async (pageList) => {
  const res  = await fetch("/api/ocr", {
    method:  "POST",
    headers: { "Content-Type": "application/json" },
    body:    JSON.stringify({ pageList }),
  });
  const data = await res.json();
  if (!res.ok) throw new Error(data.error || `OCR HTTP ${res.status}`);
  return data.text;
};

/**
 * Claude 채점 — 서버 /api/eval 경유
 * @param {string} ocrText
 * @param {{subjectName,gradeType,maxScore,criteria,example}} settings
 */
const claudeEval = async (ocrText, settings) => {
  const res  = await fetch("/api/eval", {
    method:  "POST",
    headers: { "Content-Type": "application/json" },
    body:    JSON.stringify({ ocrText, settings }),
  });
  const data = await res.json();
  if (!res.ok) throw new Error(data.error || `Eval HTTP ${res.status}`);
  return data.result;
};

// ── 스타일 상수 ───────────────────────────────────────────────────────────────
const LM = {
  상: { badge: "bg-violet-900 text-violet-300 border border-violet-700", color: "text-violet-300", border: "border-violet-800/50 bg-violet-950/20" },
  중: { badge: "bg-blue-900 text-blue-300 border border-blue-700",       color: "text-blue-300",   border: "border-blue-800/50 bg-blue-950/20"   },
  하: { badge: "bg-teal-900 text-teal-300 border border-teal-700",       color: "text-teal-300",   border: "border-teal-800/50 bg-teal-950/20"   },
};
const GS = {
  A: "bg-emerald-900 text-emerald-300 border border-emerald-700",
  B: "bg-sky-900 text-sky-300 border border-sky-700",
  C: "bg-amber-900 text-amber-300 border border-amber-700",
  D: "bg-orange-900 text-orange-300 border border-orange-700",
  E: "bg-red-900 text-red-300 border border-red-700",
  상:  "bg-emerald-900 text-emerald-300 border border-emerald-700",
  중상: "bg-sky-900 text-sky-300 border border-sky-700",
  중:  "bg-amber-900 text-amber-300 border border-amber-700",
  중하: "bg-orange-900 text-orange-300 border border-orange-700",
  하:  "bg-red-900 text-red-300 border border-red-700",
};
const gs = (g) => GS[g] || "bg-slate-700 text-slate-300 border border-slate-600";

// ── UI 컴포넌트 ───────────────────────────────────────────────────────────────
/** @param {{ current: number }} props */
function StepBar({ current }) {
  const steps = ["설정", "업로드", "결과"];
  return (
    <div className="flex items-center justify-center gap-0 mb-8">
      {steps.map((label, i) => {
        const idx = i + 1, active = idx === current, done = idx < current;
        return (
          <div key={idx} className="flex items-center">
            <div className="flex flex-col items-center">
              <div className={`w-9 h-9 rounded-full flex items-center justify-center text-sm font-bold
                ${done ? "bg-amber-500 text-slate-900" : active ? "bg-amber-500 text-slate-900 ring-4 ring-amber-500/30" : "bg-slate-700 text-slate-400"}`}>
                {done ? "✓" : idx}
              </div>
              <span className={`mt-1.5 text-xs font-medium ${active ? "text-amber-400" : done ? "text-amber-600" : "text-slate-500"}`}>{label}</span>
            </div>
            {i < steps.length - 1 && <div className={`w-16 h-0.5 mx-1 mb-5 ${done ? "bg-amber-500" : "bg-slate-700"}`} />}
          </div>
        );
      })}
    </div>
  );
}

const Card = ({ children, className = "" }) => (
  <div className={`bg-slate-800 border border-slate-700 rounded-xl p-6 ${className}`}>{children}</div>
);
const ic = "w-full bg-slate-900 border border-slate-600 rounded-lg px-3 py-2.5 text-slate-100 text-sm placeholder-slate-500 focus:outline-none focus:border-amber-500 focus:ring-1 focus:ring-amber-500/40 transition";

// ── App ───────────────────────────────────────────────────────────────────────
export default function App() {
  const [subjectName, setSubjectName] = useState("");
  const [gradeType,   setGradeType]   = useState("상중하");
  const [maxScore,    setMaxScore]    = useState(100);
  const [pagesPerStu, setPagesPerStu] = useState(1);
  const [criteria,    setCriteria]    = useState({ 상: "", 중: "", 하: "" });
  const [example,     setExample]     = useState({ 상: "", 중: "", 하: "" });
  const [criteriaTab, setCriteriaTab] = useState("상");

  const [pages,         setPages]         = useState([]);
  const [pdfLoading,    setPdfLoading]    = useState(false);
  const [pdfProg,       setPdfProg]       = useState({ cur: 0, tot: 0 });
  const [excludedPages, setExcludedPages] = useState(new Set());

  const [step,       setStep]       = useState(1);
  const [results,    setResults]    = useState([]);
  const [errors,     setErrors]     = useState([]);
  const [processing, setProcessing] = useState(false);
  const [progress,   setProgress]   = useState({ current: 0, total: 0, msg: "", stage: "" });

  const [expandedRow, setExpandedRow] = useState(null);
  const [filterLevel, setFilterLevel] = useState("전체");
  const [editRow,     setEditRow]     = useState(null);
  const [editField,   setEditField]   = useState("");
  const [editValue,   setEditValue]   = useState("");
  const [dragging,    setDragging]    = useState(false);
  const [savedSess,   setSavedSess]   = useState(null);
  const [ready,       setReady]       = useState(false);

  /** 서버 API 키 연결 상태 */
  const [serverStatus, setServerStatus] = useState(null); // null | { gemini }

  // OCR 테스트 모달
  const [testGroup,   setTestGroup]   = useState(null);
  const [testOcr,     setTestOcr]     = useState(null);
  const [testLoading, setTestLoading] = useState(false);

  const fileRef = useRef();
  const procRef = useRef(false);

  // ── 초기화 ────────────────────────────────────────────────────────────────
  useEffect(() => {
    (async () => {
      const sr = await load(SK.results,  []);
      const ss = await load(SK.settings, null);
      const sc = await load(SK.criteria, { 상: "", 중: "", 하: "" });
      const se = await load(SK.example,  { 상: "", 중: "", 하: "" });

      if (ss) {
        setSubjectName(ss.subjectName || "");
        setGradeType(ss.gradeType     || "상중하");
        setMaxScore(ss.maxScore       || 100);
        setPagesPerStu(ss.pagesPerStu || 1);
      }
      setCriteria(sc);
      setExample(se);
      if (sr.length > 0) { setResults(sr); setSavedSess({ count: sr.length }); setStep(3); }
      setReady(true);

      // 서버 상태 확인
      try {
        const r = await fetch("/api/health");
        const d = await r.json();
        setServerStatus(d);
      } catch {
        setServerStatus({ ok: false });
      }
    })();
  }, []);

  useEffect(() => { if (ready) save(SK.settings, { subjectName, gradeType, maxScore, pagesPerStu }); },
    [subjectName, gradeType, maxScore, pagesPerStu, ready]);
  useEffect(() => { if (ready) save(SK.criteria, criteria); }, [criteria, ready]);
  useEffect(() => { if (ready) save(SK.example,  example);  }, [example,  ready]);

  // ── 파일 처리 ─────────────────────────────────────────────────────────────
  const handleFiles = useCallback(async (files) => {
    const arr  = Array.from(files);
    const pdfs = arr.filter(f => f.type === "application/pdf" || f.name.toLowerCase().endsWith(".pdf"));
    const imgs = arr.filter(f => f.type.startsWith("image/"));

    const imgPgs = await Promise.all(
      imgs.map(async (f, i) => {
        const { b64, mime } = await fileToB64(f);
        return { b64, mime, preview: URL.createObjectURL(f), label: f.name, pageNum: i + 1 };
      })
    );

    if (pdfs.length) {
      setPdfLoading(true);
      let all = [];
      for (const pdf of pdfs) {
        const pg = await pdfToPages(pdf, (c, t) => setPdfProg({ cur: c, tot: t }));
        all = [...all, ...pg];
      }
      setPdfLoading(false);
      setPages(prev => [...prev, ...all, ...imgPgs]);
    } else {
      setPages(prev => [...prev, ...imgPgs]);
    }
  }, []);

  const handleDrop = (e) => { e.preventDefault(); setDragging(false); handleFiles(e.dataTransfer.files); };

  // ── 페이지 그루핑 ─────────────────────────────────────────────────────────
  const activePages    = pages.filter((_, i) => !excludedPages.has(i));
  const studentGroups  = (() => {
    const g = [];
    for (let i = 0; i < activePages.length; i += pagesPerStu) g.push(activePages.slice(i, i + pagesPerStu));
    return g;
  })();

  const pageGroups = (() => {
    const g = [];
    for (let i = 0; i < pages.length; i += pagesPerStu)
      g.push(pages.slice(i, i + pagesPerStu).map((pg, j) => ({ pg, idx: i + j })));
    return g;
  })();

  const toggleGroupExclude = (groupIdx) => {
    const group = pageGroups[groupIdx];
    const allExcluded = group.every(({ idx }) => excludedPages.has(idx));
    setExcludedPages(prev => {
      const n = new Set(prev);
      group.forEach(({ idx }) => { allExcluded ? n.delete(idx) : n.add(idx); });
      return n;
    });
  };

  // ── OCR 테스트 ────────────────────────────────────────────────────────────
  const runOcrTest = async (grp) => {
    setTestLoading(true); setTestOcr(null);
    try {
      const text = await geminiOcr(grp);
      setTestOcr({ text, error: null });
    } catch (e) {
      setTestOcr({ text: null, error: e.message });
    }
    setTestLoading(false);
  };

  // ── 채점 처리 ─────────────────────────────────────────────────────────────
  const startProcessing = async () => {
    if (procRef.current || !studentGroups.length) return;
    procRef.current = true; setProcessing(true); setResults([]); setErrors([]);
    await del(SK.results);
    const ok = [], errs = [];
    const settings = { subjectName, gradeType, maxScore, criteria, example };

    for (let i = 0; i < studentGroups.length; i++) {
      const grp      = studentGroups[i];
      const label    = grp.map(p => p.label).join(" + ");
      const groupNum = i + 1;

      // Stage 1: Gemini OCR
      setProgress({ current: groupNum, total: studentGroups.length, msg: label, stage: "🔍 Gemini OCR" });
      let ocrText = "";
      try {
        ocrText = await geminiOcr(grp);
      } catch (e) {
        errs.push({ name: `학생 ${groupNum} (${label})`, error: `OCR 실패: ${e.message}` });
        continue;
      }

      // Stage 2: Claude 채점
      setProgress({ current: groupNum, total: studentGroups.length, msg: label, stage: "✏️ Claude 채점" });
      try {
        const res = await claudeEval(ocrText, settings);
        ok.push({ ...res, _label: label, _pages: grp.length });
        const sorted = [...ok].sort((a, b) => {
          const n = s => parseInt((s.학번 || "").replace(/\D/g, "") || "999999");
          return n(a) - n(b);
        });
        setResults([...sorted]);
        await save(SK.results, sorted);
      } catch (e) {
        errs.push({ name: `학생 ${groupNum}`, error: `채점 실패: ${e.message}` });
      }
    }

    const sorted = [...ok].sort((a, b) => {
      const n = s => parseInt((s.학번 || "").replace(/\D/g, "") || "999999");
      return n(a) - n(b);
    });
    setResults(sorted); setErrors(errs);
    await save(SK.results, sorted);
    setProcessing(false); procRef.current = false; setStep(3);
  };

  const clearSession = async () => { await del(SK.results); setResults([]); setErrors([]); setSavedSess(null); setStep(2); };

  const saveEdit = async () => {
    const u = results.map((r, i) => i === editRow ? { ...r, [editField]: editValue } : r);
    setResults(u); await save(SK.results, u); setEditRow(null);
  };

  const exportExcel = () => {
    const wb = XLSX.utils.book_new();
    const ws0 = XLSX.utils.json_to_sheet(results.map(r => ({
      학번: r.학번 || "", 이름: r.이름 || "", 난이도: r.난이도 || "", 수행제목: r.수행제목 || "",
      평가등급: r.평가등급 || "", 점수: r.점수 ?? "", "OCR 원문": r.ocr원문 || "",
      요약: r.요약 || "", "생기부 문장": r.생기부문장 || "",
    })));
    ws0["!cols"] = [{ wch: 14 }, { wch: 10 }, { wch: 8 }, { wch: 30 }, { wch: 10 }, { wch: 8 }, { wch: 60 }, { wch: 40 }, { wch: 80 }];
    XLSX.utils.book_append_sheet(wb, ws0, "전체");
    ["상", "중", "하"].forEach(lv => {
      const rows = results.filter(r => r.난이도 === lv);
      if (!rows.length) return;
      const ws = XLSX.utils.json_to_sheet(rows.map(r => ({
        학번: r.학번 || "", 이름: r.이름 || "", 평가등급: r.평가등급 || "", 점수: r.점수 ?? "",
        "OCR 원문": r.ocr원문 || "", 요약: r.요약 || "", "생기부 문장": r.생기부문장 || "",
      })));
      ws["!cols"] = [{ wch: 14 }, { wch: 10 }, { wch: 10 }, { wch: 8 }, { wch: 60 }, { wch: 40 }, { wch: 80 }];
      XLSX.utils.book_append_sheet(wb, ws, `난이도_${lv}`);
    });
    XLSX.writeFile(wb, `수행평가_${subjectName || "결과"}.xlsx`);
  };

  const display = filterLevel === "전체" ? results : results.filter(r => r.난이도 === filterLevel);
  const lc      = { 상: 0, 중: 0, 하: 0 };
  results.forEach(r => { if (r.난이도 && lc[r.난이도] !== undefined) lc[r.난이도]++; });

  const leftover = activePages.length % pagesPerStu;
  const canStart = serverStatus?.gemini && studentGroups.length > 0 && !processing;

  // ── OCR 테스트 모달 ───────────────────────────────────────────────────────
  const OcrModal = () => {
    if (!testGroup) return null;
    return (
      <div className="fixed inset-0 bg-black/75 z-50 flex items-center justify-center p-4">
        <div className="bg-slate-800 border border-slate-600 rounded-2xl w-full max-w-2xl max-h-[90vh] overflow-y-auto">
          <div className="flex items-center justify-between p-5 border-b border-slate-700">
            <div>
              <h3 className="font-bold text-amber-400 text-lg">🔍 Gemini OCR 테스트</h3>
              <p className="text-xs text-slate-500 mt-0.5">{testGroup.length}페이지 → 학생 1명</p>
            </div>
            <button onClick={() => { setTestGroup(null); setTestOcr(null); }}
              className="text-slate-400 hover:text-white text-2xl w-8 h-8 flex items-center justify-center">✕</button>
          </div>
          <div className="p-5 space-y-4">
            <div className="flex gap-2 flex-wrap">
              {testGroup.map((pg, i) => (
                <div key={i} className="text-center">
                  <img src={pg.preview} alt="" className="h-28 object-cover rounded-lg border border-slate-600" />
                  <p className="text-xs text-slate-500 mt-1">{i + 1}번째 페이지</p>
                </div>
              ))}
            </div>
            <button onClick={() => runOcrTest(testGroup)} disabled={testLoading || !serverStatus?.gemini}
              className="w-full px-5 py-2.5 bg-green-600 hover:bg-green-500 disabled:bg-slate-700 text-white font-bold rounded-lg text-sm transition">
              {testLoading ? `${testGroup.length}페이지 OCR 인식 중...` : `▶ Gemini OCR 실행 (${testGroup.length}페이지)`}
            </button>
            {testLoading && (
              <div className="flex items-center gap-3 text-green-400 text-sm p-3 bg-green-950/30 rounded-lg border border-green-800/40">
                <div className="w-4 h-4 border-2 border-green-400 border-t-transparent rounded-full animate-spin flex-shrink-0" />
                Gemini가 {testGroup.length}페이지를 함께 분석하고 있습니다...
              </div>
            )}
            {testOcr && (
              testOcr.error ? (
                <div className="p-4 bg-red-950/40 border border-red-800/50 rounded-lg">
                  <p className="text-red-400 font-bold text-sm mb-2">❌ OCR 실패</p>
                  <p className="text-xs text-red-300 font-mono">{testOcr.error}</p>
                </div>
              ) : (
                <div className="p-4 bg-emerald-950/30 border border-emerald-800/40 rounded-lg">
                  <p className="text-emerald-400 font-bold text-sm mb-3">✅ OCR 성공 — 추출된 텍스트</p>
                  <pre className="text-sm text-slate-200 whitespace-pre-wrap leading-relaxed max-h-72 overflow-y-auto font-sans">{testOcr.text}</pre>
                </div>
              )
            )}
          </div>
        </div>
      </div>
    );
  };

  // ── 렌더링 ────────────────────────────────────────────────────────────────
  return (
    <div className="min-h-screen bg-slate-900 text-slate-100" style={{ fontFamily: "'Noto Sans KR','Apple SD Gothic Neo',sans-serif" }}>
      <OcrModal />

      {/* 헤더 */}
      <div className="bg-slate-950 border-b border-slate-800 px-6 py-4 flex flex-wrap items-center gap-3">
        <div className="w-8 h-8 rounded-lg bg-amber-500 flex items-center justify-center flex-shrink-0">
          <span className="text-slate-900 font-bold text-sm">수</span>
        </div>
        <div>
          <h1 className="font-bold text-lg leading-tight">수행평가 AI 채점 시스템</h1>
          <p className="text-xs text-slate-500">
            <span className="text-green-400 font-bold">Gemini OCR</span>
            <span className="text-slate-600 mx-1">→</span>
            <span className="text-amber-400 font-bold">Claude 채점·생기부</span>
          </p>
        </div>
        <div className="ml-auto flex flex-wrap gap-2 items-center text-xs">
          {subjectName && (
            <span className="bg-slate-800 border border-slate-700 px-3 py-1 rounded-full text-amber-400">{subjectName}</span>
          )}
          <span className="bg-slate-800 border border-slate-700 px-3 py-1 rounded-full text-slate-300">
            학생당 <span className="text-amber-400 font-bold">{pagesPerStu}p</span>
          </span>
          {/* 서버 API 키 상태 배지 */}
          <span className={`px-3 py-1 rounded-full border flex items-center gap-1.5
            ${serverStatus?.gemini ? "bg-green-950 border-green-800 text-green-400" : "bg-slate-800 border-slate-700 text-slate-400"}`}>
            <span className={`w-1.5 h-1.5 rounded-full inline-block ${serverStatus?.gemini ? "bg-green-400 animate-pulse" : "bg-slate-500"}`} />
            {serverStatus?.gemini ? "Gemini 연결됨" : "Gemini 미설정"}
          </span>
          <span className="px-3 py-1 rounded-full border flex items-center gap-1.5 bg-amber-950 border-amber-800 text-amber-400">
            <span className="w-1.5 h-1.5 rounded-full inline-block bg-amber-400 animate-pulse" />
            Claude Pro
          </span>
        </div>
      </div>

      <div className="max-w-5xl mx-auto px-4 py-8">
        <StepBar current={step} />

        {/* API 키 미설정 경고 */}
        {serverStatus && !serverStatus.gemini && (
          <div className="mb-5 p-4 rounded-xl bg-red-950/40 border border-red-800/50">
            <p className="text-red-400 font-semibold text-sm mb-1">⚠ .env 파일에 API 키를 설정해주세요</p>
            <code className="text-xs text-slate-400 block">
              GEMINI_API_KEY=AIza... ← Google AI Studio에서 발급
            </code>
            <p className="text-xs text-slate-500 mt-2">.env 수정 후 서버를 재시작하면 자동으로 반영됩니다.</p>
          </div>
        )}

        {savedSess && step === 3 && (
          <div className="mb-5 p-4 rounded-xl bg-emerald-950/40 border border-emerald-800/50 flex flex-wrap items-center gap-3">
            <p className="text-emerald-400 font-semibold text-sm">✅ 이전 세션 복원 — {savedSess.count}명 저장됨</p>
            <div className="ml-auto flex gap-2">
              <button onClick={() => setSavedSess(null)} className="text-xs px-3 py-1.5 bg-emerald-800/50 text-emerald-300 rounded-lg">확인</button>
              <button onClick={clearSession}             className="text-xs px-3 py-1.5 bg-red-900/40 text-red-400 rounded-lg">초기화</button>
            </div>
          </div>
        )}

        {/* ── STEP 1 ─────────────────────────────────────────────────────── */}
        {step === 1 && (
          <div className="max-w-2xl mx-auto space-y-5">
            <Card>
              <h2 className="text-lg font-bold text-amber-400 mb-4">① 기본 설정</h2>
              <div className="mb-4">
                <label className="block text-sm font-semibold text-slate-300 mb-1">과목 / 수행평가명</label>
                <input className={ic} placeholder="예: 생활과 윤리 - 윤리적 딜레마 논술"
                  value={subjectName} onChange={e => setSubjectName(e.target.value)} />
              </div>

              {/* 학생당 페이지 수 */}
              <div className="mb-4 p-4 rounded-xl bg-amber-950/20 border border-amber-700/30">
                <label className="block text-sm font-semibold text-amber-300 mb-2">학생 1명당 페이지 수</label>
                <div className="flex gap-3">
                  {[1, 2, 3].map(n => (
                    <button key={n} onClick={() => setPagesPerStu(n)}
                      className={`flex-1 py-3 rounded-xl text-sm font-bold border-2 transition
                        ${pagesPerStu === n
                          ? "bg-amber-500 text-slate-900 border-amber-400 shadow-lg shadow-amber-900/30"
                          : "bg-slate-900 text-slate-400 border-slate-600 hover:border-amber-600 hover:text-amber-400"}`}>
                      <div className="text-2xl font-black">{n}</div>
                      <div className="text-xs mt-0.5 opacity-80">{n === 1 ? "기본" : n === 2 ? "앞·뒤면" : "3페이지"}</div>
                    </button>
                  ))}
                </div>
                <p className="text-xs text-slate-500 mt-3">
                  현재 설정: PDF 연속 <span className="text-amber-400 font-bold">{pagesPerStu}페이지</span>가 학생 1명 분량
                  {pagesPerStu === 2 && " — 예) 1·2p → 학생1, 3·4p → 학생2"}
                  {pagesPerStu === 3 && " — 예) 1·2·3p → 학생1, 4·5·6p → 학생2"}
                </p>
              </div>

              <div>
                <label className="block text-sm font-semibold text-slate-300 mb-2">등급 방식</label>
                <div className="flex gap-3 flex-wrap">
                  {["상중하", "ABCDE", "점수"].map(t => (
                    <button key={t} onClick={() => setGradeType(t)}
                      className={`px-4 py-2 rounded-lg text-sm font-medium border transition
                        ${gradeType === t ? "bg-amber-500 text-slate-900 border-amber-500" : "bg-slate-900 text-slate-400 border-slate-600 hover:border-amber-600"}`}>
                      {t === "점수" ? `점수 (/${maxScore})` : t}
                    </button>
                  ))}
                </div>
                {gradeType === "점수" && (
                  <div className="mt-3 flex items-center gap-2">
                    <span className="text-sm text-slate-400">만점:</span>
                    <input type="number" className={`${ic} w-24`} value={maxScore}
                      onChange={e => setMaxScore(Number(e.target.value))} />
                  </div>
                )}
              </div>
            </Card>

            {/* 난이도별 기준 */}
            <Card>
              <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
                <h2 className="text-lg font-bold text-amber-400">② 난이도별 평가 기준</h2>
                <div className="flex gap-1 bg-slate-900 rounded-lg p-1">
                  {["상", "중", "하"].map(lv => (
                    <button key={lv} onClick={() => setCriteriaTab(lv)}
                      className={`px-3 py-1.5 rounded-md text-sm font-bold transition
                        ${criteriaTab === lv ? LM[lv].badge : "text-slate-500 hover:text-slate-300"}`}>
                      {lv === "상" ? "상 (기본)" : lv === "중" ? "중 [(중)]" : "하 [(easy)]"}
                    </button>
                  ))}
                </div>
              </div>
              <div className={`p-3 rounded-lg mb-4 text-xs border ${
                criteriaTab === "상" ? "bg-violet-950/30 border-violet-800/40 text-violet-300" :
                criteriaTab === "중" ? "bg-blue-950/30 border-blue-800/40 text-blue-300" :
                "bg-teal-950/30 border-teal-800/40 text-teal-300"}`}>
                {criteriaTab === "상" ? "📌 제목에 (중)·(easy) 없음 → 상 수준" :
                 criteriaTab === "중" ? "📌 제목에 '(중)' 포함 → 중 수준" :
                 "📌 제목에 '(easy)' 포함 → 하 수준"}
              </div>
              <div className="mb-4">
                <label className="block text-sm font-semibold text-slate-300 mb-1">평가 기준</label>
                <textarea className={`${ic} h-24 resize-none`} value={criteria[criteriaTab]}
                  placeholder={
                    criteriaTab === "상" ? "예: ① 심층적 개념 적용\n② 비판적 논거 제시\n③ 창의적 대안" :
                    criteriaTab === "중" ? "예: ① 기본 개념 이해\n② 논리적 서술\n③ 자신의 의견" :
                    "예: ① 핵심 개념 서술\n② 자신의 생각\n③ 성실한 작성"
                  }
                  onChange={e => setCriteria(p => ({ ...p, [criteriaTab]: e.target.value }))} />
              </div>
              <div>
                <label className="block text-sm font-semibold text-slate-300 mb-1">
                  생기부 예시문 <span className="text-xs font-normal text-slate-500">(선택)</span>
                </label>
                <textarea className={`${ic} h-20 resize-none`} value={example[criteriaTab]}
                  placeholder="예: 윤리적 딜레마 상황에서 다양한 관점을 비교·분석하여 독창적인 해결 방안을 제시함."
                  onChange={e => setExample(p => ({ ...p, [criteriaTab]: e.target.value }))} />
              </div>
            </Card>

            <button onClick={() => setStep(2)}
              className="w-full bg-amber-500 hover:bg-amber-400 text-slate-900 font-bold py-3 rounded-xl transition">
              다음: 파일 업로드 →
            </button>
          </div>
        )}

        {/* ── STEP 2 ─────────────────────────────────────────────────────── */}
        {step === 2 && (
          <div className="max-w-4xl mx-auto space-y-5">
            <div className="p-3 rounded-xl bg-amber-950/30 border border-amber-700/40 text-xs text-amber-300 flex items-start gap-2">
              <span className="text-base flex-shrink-0">📐</span>
              <span>현재 설정: <strong>학생 1명 = {pagesPerStu}페이지</strong>. 그룹을 클릭하면 Gemini OCR 테스트를 할 수 있습니다. 설정을 바꾸려면 ← 기준 수정으로 돌아가세요.</span>
            </div>

            {/* 드래그·드롭 영역 */}
            <div
              onDrop={handleDrop}
              onDragOver={e => { e.preventDefault(); setDragging(true); }}
              onDragLeave={() => setDragging(false)}
              onClick={() => !pdfLoading && fileRef.current?.click()}
              className={`border-2 border-dashed rounded-xl p-10 text-center transition cursor-pointer
                ${pdfLoading ? "border-amber-600 bg-amber-950/20 cursor-wait" :
                  dragging   ? "border-amber-400 bg-amber-500/10" :
                  "border-slate-600 bg-slate-800/50 hover:border-amber-600 hover:bg-slate-800"}`}>
              {pdfLoading ? (
                <div className="space-y-3">
                  <div className="flex items-center justify-center gap-3">
                    <div className="w-5 h-5 border-2 border-amber-400 border-t-transparent rounded-full animate-spin" />
                    <span className="text-amber-400 font-semibold">PDF 분리 중... ({pdfProg.cur}/{pdfProg.tot})</span>
                  </div>
                  <div className="w-64 mx-auto bg-slate-700 rounded-full h-2">
                    <div className="bg-amber-500 h-2 rounded-full" style={{ width: `${pdfProg.tot ? (pdfProg.cur / pdfProg.tot * 100) : 0}%` }} />
                  </div>
                </div>
              ) : (
                <>
                  <div className="text-4xl mb-3">📄</div>
                  <p className="text-slate-300 font-medium">PDF 또는 이미지 업로드</p>
                  <p className="text-slate-500 text-sm mt-1">전체 스캔 PDF → 자동 분리 후 {pagesPerStu}p씩 묶음</p>
                </>
              )}
              <input ref={fileRef} type="file" accept="application/pdf,image/*" multiple className="hidden"
                onChange={e => handleFiles(e.target.files)} />
            </div>

            {/* 페이지 그룹 그리드 */}
            {pages.length > 0 && (
              <Card>
                <div className="flex items-center justify-between mb-2 flex-wrap gap-2">
                  <div className="flex items-center gap-3 flex-wrap">
                    <span className="text-sm font-semibold text-slate-300">
                      총 <span className="text-amber-400">{pages.length}p</span>
                      <span className="text-slate-500 mx-1">÷</span>
                      <span className="text-amber-400">{pagesPerStu}p</span>
                      <span className="text-slate-500 mx-1">=</span>
                      <span className="text-green-400 font-bold">{studentGroups.length}명</span>
                    </span>
                    {excludedPages.size > 0 && (
                      <span className="text-xs bg-red-900/40 border border-red-800/50 text-red-300 px-2 py-0.5 rounded-full">
                        {Math.ceil(excludedPages.size / pagesPerStu)}그룹 제외
                      </span>
                    )}
                  </div>
                  <button onClick={() => setPages([])} className="text-xs text-slate-500 hover:text-red-400 transition">전체 삭제</button>
                </div>

                {leftover > 0 && (
                  <div className="mb-3 p-2.5 rounded-lg bg-orange-950/40 border border-orange-700/40 text-xs text-orange-300 flex items-center gap-2">
                    <span>⚠</span>
                    <span>마지막 <strong>{leftover}페이지</strong>는 {pagesPerStu}p 단위에 맞지 않아 별도 처리됩니다.</span>
                  </div>
                )}

                <p className="text-xs text-slate-500 mb-3">
                  💡 <span className="text-green-400">그룹 클릭</span> → OCR 테스트 &nbsp;|&nbsp; <span className="text-red-400">✕</span> → 그룹 제외
                </p>

                <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 gap-3">
                  {pageGroups.map((grpItems, gi) => {
                    const allExcl   = grpItems.every(({ idx }) => excludedPages.has(idx));
                    const activeGrp = grpItems.filter(({ idx }) => !excludedPages.has(idx)).map(({ pg }) => pg);
                    return (
                      <div key={gi}
                        className={`relative group rounded-xl border-2 p-2 transition cursor-pointer
                          ${allExcl ? "border-red-700/60 bg-red-950/20 opacity-50" : "border-slate-600 hover:border-green-500 bg-slate-900/40"}`}
                        onClick={() => { if (!allExcl && activeGrp.length) { setTestGroup(activeGrp); setTestOcr(null); } }}>
                        <div className="flex items-center justify-between mb-1.5">
                          <span className={`text-xs font-bold ${allExcl ? "text-red-400" : "text-slate-400"}`}>학생 {gi + 1}</span>
                          {allExcl && <span className="text-xs text-red-400 font-bold">제외됨</span>}
                        </div>
                        <div className={`flex gap-1 ${pagesPerStu === 1 ? "justify-center" : ""}`}>
                          {grpItems.map(({ pg }, pi) => (
                            <div key={pi} className="flex-1 min-w-0">
                              <img src={pg.preview} alt="" className="w-full h-16 object-cover rounded-md border border-slate-700" />
                              <p className="text-center mt-0.5" style={{ fontSize: "8px" }}>
                                <span className="text-slate-500">{pg.pageNum}p</span>
                              </p>
                            </div>
                          ))}
                        </div>
                        <button
                          onClick={e => { e.stopPropagation(); toggleGroupExclude(gi); }}
                          className={`absolute top-1.5 right-1.5 w-5 h-5 rounded-full text-xs font-bold flex items-center justify-center transition
                            ${allExcl ? "bg-red-600 text-white opacity-100" : "bg-slate-700 text-slate-300 opacity-0 group-hover:opacity-100 hover:bg-red-600 hover:text-white"}`}>
                          ✕
                        </button>
                      </div>
                    );
                  })}
                </div>
              </Card>
            )}

            {/* 진행 상황 */}
            {processing && (
              <Card className="border-amber-700/50 bg-amber-950/30">
                <div className="flex items-center gap-3 mb-3">
                  <div className="w-4 h-4 border-2 border-amber-400 border-t-transparent rounded-full animate-spin" />
                  <span className="text-amber-400 font-semibold text-sm">
                    {progress.stage} ({progress.current}/{progress.total}명)
                  </span>
                </div>
                <div className="w-full bg-slate-700 rounded-full h-2 mb-2">
                  <div className="bg-amber-500 h-2 rounded-full transition-all"
                    style={{ width: `${(progress.current / progress.total) * 100}%` }} />
                </div>
                <p className="text-xs text-slate-400 truncate">{progress.msg}</p>
                <p className="text-xs text-emerald-500 mt-1">✅ {results.length}명 완료 · 자동 저장됨</p>
              </Card>
            )}

            {processing && results.length > 0 && (
              <Card>
                <p className="text-sm font-semibold text-slate-300 mb-2">완료 ({results.length}명)</p>
                <div className="space-y-1 max-h-32 overflow-y-auto">
                  {results.map((r, i) => (
                    <div key={i} className="flex items-center gap-3 text-xs py-1 border-b border-slate-700/30">
                      <span className="font-mono text-amber-400 w-20">{r.학번 || "—"}</span>
                      <span className="text-slate-300 w-14">{r.이름 || "—"}</span>
                      <span className={`px-2 py-0.5 rounded font-bold ${(LM[r.난이도] || LM["상"]).badge}`}>{r.난이도}</span>
                      <span className={`px-2 py-0.5 rounded font-bold ${gs(r.평가등급)}`}>{r.평가등급 || "—"}</span>
                    </div>
                  ))}
                </div>
              </Card>
            )}

            <div className="flex gap-3">
              <button onClick={() => setStep(1)}
                className="px-5 py-3 bg-slate-700 hover:bg-slate-600 text-slate-300 font-medium rounded-xl transition text-sm">
                ← 기준 수정
              </button>
              <button onClick={startProcessing} disabled={!canStart}
                className="flex-1 bg-amber-500 hover:bg-amber-400 disabled:bg-slate-700 disabled:text-slate-500 text-slate-900 font-bold py-3 rounded-xl transition">
                {!serverStatus?.gemini
                  ? "GEMINI_API_KEY 설정 필요"
                  : processing
                  ? `처리 중 (${progress.current}/${progress.total})...`
                  : `AI 채점 시작 — ${studentGroups.length}명 (${pagesPerStu}p/명)`}
              </button>
            </div>
          </div>
        )}

        {/* ── STEP 3 ─────────────────────────────────────────────────────── */}
        {step === 3 && (
          <div className="space-y-5">
            {processing && (
              <div className="p-4 rounded-xl bg-amber-950/40 border border-amber-700/50 flex items-center gap-3">
                <div className="w-4 h-4 border-2 border-amber-400 border-t-transparent rounded-full animate-spin flex-shrink-0" />
                <p className="text-amber-400 font-semibold text-sm">{progress.stage} ({progress.current}/{progress.total})</p>
              </div>
            )}

            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4">
              <Card className="text-center py-4">
                <p className="text-xs text-slate-500 mb-1">전체</p>
                <p className="text-2xl font-bold">{results.length}<span className="text-sm font-normal text-slate-400 ml-1">명</span></p>
              </Card>
              {["상", "중", "하"].map(lv => (
                <Card key={lv} className={`text-center py-4 border ${LM[lv].border}`}>
                  <p className={`text-xs mb-1 ${LM[lv].color}`}>{lv === "상" ? "상 수준" : lv === "중" ? "중 수준" : "하 수준"}</p>
                  <p className={`text-2xl font-bold ${LM[lv].color}`}>{lc[lv] || 0}<span className="text-sm font-normal text-slate-400 ml-1">명</span></p>
                </Card>
              ))}
            </div>

            {errors.length > 0 && (
              <Card className="border-red-800/50 bg-red-950/20">
                <p className="text-red-400 font-semibold text-sm mb-2">⚠ 실패 ({errors.length}건)</p>
                {errors.map((e, i) => (
                  <p key={i} className="text-xs font-mono text-slate-400">
                    <span className="text-red-300">{e.name}</span>: {e.error}
                  </p>
                ))}
              </Card>
            )}

            <Card className="p-0 overflow-hidden">
              <div className="flex flex-wrap items-center justify-between gap-3 px-5 py-4 border-b border-slate-700">
                <div className="flex flex-wrap items-center gap-2">
                  <h3 className="font-bold text-slate-200 mr-1">결과 (학번순)</h3>
                  {["전체", "상", "중", "하"].map(lv => (
                    <button key={lv} onClick={() => setFilterLevel(lv)}
                      className={`text-xs px-3 py-1.5 rounded-lg border transition font-medium
                        ${filterLevel === lv
                          ? lv === "전체" ? "bg-slate-600 text-slate-100 border-slate-500" : LM[lv].badge
                          : "bg-slate-900 text-slate-500 border-slate-700 hover:border-slate-500"}`}>
                      {lv}{lv !== "전체" && ` (${lc[lv] || 0})`}
                    </button>
                  ))}
                </div>
                <div className="flex gap-2">
                  <button onClick={clearSession}  className="text-xs px-3 py-1.5 bg-red-900/40 hover:bg-red-800/40 text-red-400 rounded-lg transition">🗑 초기화</button>
                  <button onClick={() => setStep(2)} className="text-xs px-3 py-1.5 bg-slate-700 hover:bg-slate-600 text-slate-300 rounded-lg transition">← 추가</button>
                  <button onClick={exportExcel}   className="text-xs px-4 py-1.5 bg-amber-500 hover:bg-amber-400 text-slate-900 font-bold rounded-lg transition">📥 엑셀</button>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="bg-slate-900/60 text-slate-400 text-xs uppercase tracking-wider">
                      <th className="px-4 py-3 text-left">학번</th>
                      <th className="px-4 py-3 text-left">이름</th>
                      <th className="px-4 py-3 text-left">난이도</th>
                      <th className="px-4 py-3 text-left">등급</th>
                      {gradeType === "점수" && <th className="px-4 py-3 text-left">점수</th>}
                      <th className="px-4 py-3 text-left">요약</th>
                      <th className="px-4 py-3 text-left">생기부 문장</th>
                      <th className="px-4 py-3 text-center">▼</th>
                    </tr>
                  </thead>
                  <tbody>
                    {display.map(r => {
                      const ri = results.indexOf(r);
                      const lv = LM[r.난이도] || LM["상"];
                      return (
                        <>
                          <tr key={ri} className={`border-t border-slate-700/50 hover:bg-slate-800/60 transition ${expandedRow === ri ? "bg-slate-800/40" : ""}`}>
                            <td className="px-4 py-3 font-mono text-amber-400 font-medium whitespace-nowrap">{r.학번 || "—"}</td>
                            <td className="px-4 py-3 text-slate-200 whitespace-nowrap">{r.이름 || "—"}</td>
                            <td className="px-4 py-3"><span className={`text-xs px-2.5 py-1 rounded-md font-bold ${lv.badge}`}>{r.난이도 || "—"}</span></td>
                            <td className="px-4 py-3"><span className={`text-xs px-2.5 py-1 rounded-md font-bold ${gs(r.평가등급)}`}>{r.평가등급 || "—"}</span></td>
                            {gradeType === "점수" && <td className="px-4 py-3 font-mono">{r.점수 ?? "—"}</td>}
                            <td className="px-4 py-3 text-slate-400 text-xs max-w-xs"><p className="line-clamp-2">{r.요약 || "—"}</p></td>
                            <td className="px-4 py-3 text-xs max-w-sm">
                              {editRow === ri && editField === "생기부문장" ? (
                                <div className="flex gap-2">
                                  <textarea className="flex-1 bg-slate-900 border border-amber-500 rounded px-2 py-1 text-slate-100 text-xs resize-none h-16"
                                    value={editValue} onChange={e => setEditValue(e.target.value)} autoFocus />
                                  <div className="flex flex-col gap-1">
                                    <button onClick={saveEdit} className="text-xs bg-amber-500 text-slate-900 px-2 py-1 rounded font-bold">저장</button>
                                    <button onClick={() => setEditRow(null)} className="text-xs bg-slate-600 text-slate-300 px-2 py-1 rounded">취소</button>
                                  </div>
                                </div>
                              ) : (
                                <p className="line-clamp-2 text-slate-300 cursor-pointer hover:text-amber-300 transition"
                                  onClick={() => { setEditRow(ri); setEditField("생기부문장"); setEditValue(r.생기부문장 || ""); }}>
                                  {r.생기부문장 || "—"}
                                </p>
                              )}
                            </td>
                            <td className="px-4 py-3 text-center">
                              <button onClick={() => setExpandedRow(expandedRow === ri ? null : ri)}
                                className="text-slate-500 hover:text-amber-400 transition">
                                {expandedRow === ri ? "▲" : "▼"}
                              </button>
                            </td>
                          </tr>
                          {expandedRow === ri && (
                            <tr key={`e${ri}`} className="bg-slate-900/40 border-t border-slate-700/30">
                              <td colSpan={gradeType === "점수" ? 8 : 7} className="px-6 py-4">
                                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                                  <div>
                                    <p className="text-xs font-bold uppercase tracking-widest mb-2 text-slate-500">수행제목 / 난이도</p>
                                    <p className="text-xs text-slate-300 bg-slate-800 rounded-lg p-3 mb-2">{r.수행제목 || "—"}</p>
                                    <span className={`text-xs px-2.5 py-1 rounded-md font-bold ${lv.badge}`}>{r.난이도} 수준</span>
                                    <p className="text-xs text-slate-500 mt-2">{r._label}</p>
                                  </div>
                                  <div>
                                    <p className="text-xs font-bold uppercase tracking-widest mb-2 text-green-500">Gemini OCR 원문</p>
                                    <pre className="text-xs text-slate-300 bg-slate-800 rounded-lg p-3 whitespace-pre-wrap max-h-48 overflow-y-auto leading-relaxed">{r.ocr원문 || "없음"}</pre>
                                  </div>
                                  <div>
                                    <p className="text-xs font-bold uppercase tracking-widest mb-2 text-amber-500">생기부 전문</p>
                                    <p className="text-xs text-slate-300 bg-slate-800 rounded-lg p-3 max-h-48 overflow-y-auto leading-relaxed">{r.생기부문장 || "없음"}</p>
                                  </div>
                                </div>
                              </td>
                            </tr>
                          )}
                        </>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </Card>

            <div className="flex justify-center pt-2 pb-6">
              <button onClick={exportExcel}
                className="px-8 py-3.5 bg-amber-500 hover:bg-amber-400 text-slate-900 font-bold rounded-xl shadow-lg shadow-amber-900/30 transition text-base">
                📥 엑셀 저장 — 전체 + 난이도별 시트
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
