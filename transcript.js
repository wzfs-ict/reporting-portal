"use strict";
// ─────────────────────────────────────────────────────────────
//  WZFS High School Transcript Studio (Grades 9–12)
//  Loaded after app.js. Uses app.js globals (S, P, L, $, $$, esc, lc, blank,
//  notice, flash, graph, batch, batchFailures, itemsUrl, readList, loadXlsx,
//  readSheet, download, marksListName, subjectDisplay, canTranscript,
//  rosterFor, studentById, trGradeNum, trSem).
// ─────────────────────────────────────────────────────────────

const TR_CONFIG_ID = "_CONFIG_";
const TR_CREDIT_PRESETS = [0.25, 0.5, 1, 2];

const TR = {
  loaded: false,
  loading: null,
  liveBySid: new Map(),   // sid -> [{ g, year, s, course, mark, source: "live" }]
  historyItems: [],       // raw SharePoint items from Transcript History
  infoBySid: new Map(),   // sid -> raw SharePoint item from Transcript Info
  configItem: null,       // reserved _CONFIG_ item from Transcript Info
  savedCfg: null,         // parsed JSON from _CONFIG_.Attendance
  subTab: "readiness",    // "readiness" | "student" | "import" | "settings"
  grade: "",              // selected HS grade in Readiness / Student
  search: "",
  statusFilter: "all",    // "all" | "ready" | "missing_years" | "needs_fix"
  studentId: "",
  editGrade: 9,
  editYear: "",
  editRows: null,         // working copy for active (studentId, editGrade)
  editDirty: false,
  editKey: "",            // `${studentId}|${editGrade}`
  pasteOpen: false,
  pasteText: "",
  bulkMode: "pdf",        // "pdf" | "file" | "paste"
  bulkFileName: "",
  bulkPaste: "",
  bulkParsed: null,       // { valid: [], errors: [] }
  bulkBusy: false,
  tplGrade: "G12",        // "G12" | "G11" | "G10" | "ALL"
  pdfDocs: [],            // extracted old Report Card PDFs ready for review / export / import
  pdfBusy: false,
  dateIssued: "",
  pendingOv: new Map(),   // sid -> { "grade|course": credit } unsaved override previews
  resetArmed: false,
  guideTopic: "pdf_upload",
};

// ── Effective settings & Ryan's Credit Engine ────────────────
function trDefaults() {
  const base = P().transcript || {};
  return {
    school: base.school || "WEIHAI ZHONGSHI FOREIGN SCHOOL",
    title: base.title || "Official High School Transcript",
    address: base.address || "",
    contact: base.contact || "",
    web: base.web || "",
    footer: Array.isArray(base.footer) ? base.footer : [],
    names: base.names || {},
    credits: Array.isArray(base.credits) ? base.credits : [],
    registrar: {
      name: base.registrar?.name || "Ryan Park",
      title: base.registrar?.title || "Registrar",
      sig: base.registrar?.sig ?? "cert/sig-registrar.png",
      showSig: base.registrar?.showSig !== false,
    },
    gpaMode: base.gpaMode || "linear",
    scale: (base.scale || []).map((r) => [r[0] || "", r[1] || "", r[2] || "", r[3] || "", r[4] || ""]),
    customCredits: [],
    cambridgeBasis: base.cambridgeBasis || "school",
    cambridgeNotes: {
      school: base.cambridgeNotes?.school || "Footnote: Grades reported for IGCSE, AS, and A-Level courses reflect WZFS school-based internal assessments only and do not include external Cambridge International examination results.",
      cambridge: base.cambridgeNotes?.cambridge || "Footnote: Grades reported for IGCSE, AS, and A-Level courses incorporate official Cambridge International examination results alongside WZFS school-based assessments.",
    },
  };
}

function trSettings() {
  const def = trDefaults();
  const s = TR.savedCfg || {};
  const validBasis = ["school", "cambridge", "none"];
  return {
    ...def,
    registrar: {
      name: s.registrar?.name ?? def.registrar.name,
      title: s.registrar?.title ?? def.registrar.title,
      sig: s.registrar?.sig ?? def.registrar.sig,
      showSig: s.registrar?.showSig !== undefined ? Boolean(s.registrar.showSig) : def.registrar.showSig,
    },
    gpaMode: s.gpaMode === "banded" ? "banded" : "linear",
    scale: Array.isArray(s.scale) && s.scale.length ? s.scale.map((r) => [r[0] || "", r[1] || "", r[2] || "", r[3] || "", r[4] || ""]) : def.scale,
    customCredits: Array.isArray(s.customCredits) ? s.customCredits.filter((x) => x && x.match && Number(x.credit) > 0) : [],
    cambridgeBasis: validBasis.includes(s.cambridgeBasis) ? s.cambridgeBasis : def.cambridgeBasis,
    cambridgeNotes: {
      school: typeof s.cambridgeNotes?.school === "string" ? s.cambridgeNotes.school : def.cambridgeNotes.school,
      cambridge: typeof s.cambridgeNotes?.cambridge === "string" ? s.cambridgeNotes.cambridge : def.cambridgeNotes.cambridge,
    },
  };
}

function trResolveCambridgeNote(cbBasis, cbNote, T0) {
  const mode = cbBasis || T0.cambridgeBasis || "school";
  if (mode === "none") return "";
  if (mode === "custom") return String(cbNote || "").trim();
  if (mode === "cambridge") return String(T0.cambridgeNotes?.cambridge || "").trim();
  return String(T0.cambridgeNotes?.school || "").trim();
}

function trCambridgeBasisLabel(mode) {
  if (mode === "cambridge") return "Includes official Cambridge exam results";
  if (mode === "none") return "No footnote";
  if (mode === "custom") return "Custom footnote";
  return "School-based internal marks only";
}

function trAutoCredit(courseName, T0) {
  const name = String(courseName || "").trim();
  if (!name) return null;
  const low = name.toLowerCase();
  // 1. Team-added custom rules (exact match, substring, or regex)
  for (const r of (T0.customCredits || [])) {
    const m = String(r.match || "").trim();
    const cr = Number(r.credit);
    if (!m || !Number.isFinite(cr) || cr <= 0) continue;
    if (low === m.toLowerCase() || low.includes(m.toLowerCase())) return cr;
    try {
      if (new RegExp(m, "i").test(name)) return cr;
    } catch (_) {}
  }
  // 2. Built-in Ryan Park rules (first match wins)
  for (const [pat, cr] of (T0.credits || [])) {
    try {
      if (new RegExp(pat, "i").test(name)) return Number(cr);
    } catch (_) {}
  }
  return null;
}

function trParseInfo(item) {
  let raw = {};
  try { raw = JSON.parse(item?.f?.Attendance || "{}"); } catch (_) {}
  const att = {};
  for (const n of [9, 10, 11, 12]) {
    if (raw[n] && typeof raw[n] === "object") att[n] = raw[n];
  }
  const overrides = (raw._overrides && typeof raw._overrides === "object") ? { ...raw._overrides } : {};
  const cbBasis = typeof raw._cbBasis === "string" ? raw._cbBasis : "";
  const cbNote = typeof raw._cbNote === "string" ? raw._cbNote : "";
  return {
    gender: item?.f?.Gender || "",
    grad: item?.f?.GraduationDate || "",
    att,
    overrides,
    cbBasis,
    cbNote,
    item: item || null,
  };
}

function trSerializeInfoPayload(att, overrides, cbBasis, cbNote) {
  const out = {};
  for (const n of [9, 10, 11, 12]) {
    const row = att[n];
    if (!row) continue;
    const clean = {};
    for (const k of ["p", "a", "x"]) {
      if (row[k] !== "" && row[k] !== null && row[k] !== undefined && Number.isFinite(Number(row[k]))) {
        clean[k] = Number(row[k]);
      }
    }
    for (const sk of ["s1", "s2"]) {
      if (row[sk] && typeof row[sk] === "object") {
        const sub = {};
        for (const k of ["p", "a", "x"]) {
          if (row[sk][k] !== "" && row[sk][k] !== null && row[sk][k] !== undefined && Number.isFinite(Number(row[sk][k]))) {
            sub[k] = Number(row[sk][k]);
          }
        }
        if (Object.keys(sub).length) clean[sk] = sub;
      }
    }
    if (Object.keys(clean).length) out[n] = clean;
  }
  const cleanOv = {};
  for (const [k, v] of Object.entries(overrides || {})) {
    const num = Number(v);
    if (Number.isFinite(num) && num > 0) cleanOv[k] = num;
  }
  if (Object.keys(cleanOv).length) out._overrides = cleanOv;
  if (cbBasis && ["school", "cambridge", "custom", "none"].includes(cbBasis)) out._cbBasis = cbBasis;
  if (cbBasis === "custom" && String(cbNote || "").trim()) out._cbNote = String(cbNote).trim();
  return JSON.stringify(out);
}

function trMergePdfAttendance(attMap, gNum, sem, pdfAtt) {
  if (!gNum || gNum < 9 || gNum > 12 || !pdfAtt) return attMap || {};
  const next = { ...(attMap || {}) };
  const prev = next[gNum] && typeof next[gNum] === "object" ? { ...next[gNum] } : {};
  const semKey = sem === 2 ? "s2" : "s1";
  prev[semKey] = {
    p: Number(pdfAtt.present) || 0,
    a: Number(pdfAtt.auth) || 0,
    x: Number(pdfAtt.unauth) || 0,
  };
  const s1 = prev.s1 && typeof prev.s1 === "object" ? prev.s1 : null;
  const s2 = prev.s2 && typeof prev.s2 === "object" ? prev.s2 : null;
  prev.p = (s1 ? Number(s1.p) || 0 : 0) + (s2 ? Number(s2.p) || 0 : 0);
  prev.a = (s1 ? Number(s1.a) || 0 : 0) + (s2 ? Number(s2.a) || 0 : 0);
  prev.x = (s1 ? Number(s1.x) || 0 : 0) + (s2 ? Number(s2.x) || 0 : 0);
  next[gNum] = prev;
  return next;
}

function trOverrideKey(g, course) {
  return `${Number(g)}|${lc(course)}`;
}

function trBandedGpa(avg, scale) {
  if (avg === null || avg === undefined || !Number.isFinite(avg)) return null;
  for (const row of (scale || [])) {
    const range = String(row[0] || "").trim();
    const pts = Number(row[4]);
    if (!Number.isFinite(pts)) continue;
    const mBand = /^(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)$/.exec(range);
    if (mBand) {
      const lo = Number(mBand[1]), hi = Number(mBand[2]);
      if (avg >= lo - 0.0001 && avg <= hi + 0.9999) return pts;
    }
    const mBelow = /^(?:below|<)\s*(\d+(?:\.\d+)?)$/i.exec(range);
    if (mBelow && avg < Number(mBelow[1])) return pts;
  }
  return (avg * 4) / 100;
}

function trComputeGpa(yearAvg, T0) {
  if (yearAvg === null || yearAvg === undefined) return null;
  if (T0.gpaMode === "banded") return trBandedGpa(yearAvg, T0.scale);
  return (yearAvg * 4) / 100;
}

// Upgraded transcript builder: respects per-student overrides > explicit history Credits > auto rules
function buildTranscriptStudio(rows, T0, overrides = {}) {
  const out = {};
  for (const r of rows) {
    const g = Number(r.g);
    if (!(g >= 9 && g <= 12) || !r.s) continue;
    const b = (out[g] = out[g] || { g, year: r.year || "", map: new Map() });
    if (!b.year && r.year) b.year = r.year;
    const key = lc(r.course);
    let c = b.map.get(key);
    if (!c) {
      const ov = overrides[trOverrideKey(g, r.course)];
      const autoCr = trAutoCredit(r.course, T0);
      c = {
        name: r.course,
        autoCredit: autoCr,
        historyCredit: null,
        overrideCredit: Number.isFinite(Number(ov)) && Number(ov) > 0 ? Number(ov) : null,
        credit: null,
        creditSource: "missing",
        s1: null,
        s2: null,
        hasLive: false,
        hasHist: false,
      };
      b.map.set(key, c);
    }
    if (r.source === "live") c.hasLive = true; else c.hasHist = true;
    if (r.credits !== null && r.credits !== undefined && r.credits !== "" && Number.isFinite(Number(r.credits)) && Number(r.credits) > 0) {
      c.historyCredit = Number(r.credits);
    }
    c["s" + r.s] = Number(r.mark);
  }
  for (const b of Object.values(out)) {
    for (const c of b.map.values()) {
      if (c.overrideCredit !== null) {
        c.credit = c.overrideCredit;
        c.creditSource = "override";
      } else if (c.historyCredit !== null) {
        c.credit = c.historyCredit;
        c.creditSource = "history";
      } else if (c.autoCredit !== null) {
        c.credit = c.autoCredit;
        c.creditSource = "auto";
      } else {
        c.credit = null;
        c.creditSource = "missing";
      }
    }
    const isEl = (c) => /^elective/i.test(c.name);
    let n = 0;
    b.courses = [...b.map.values()]
      .sort((a, c) => isEl(a) - isEl(c) || (c.credit ?? 0) - (a.credit ?? 0) || a.name.localeCompare(c.name))
      .map((c) => ({
        ...c,
        label: isEl(c)
          ? `Electives ${++n} (${c.name.replace(/^electives?\s*\d*\s*\(?/i, "").replace(/\)\s*$/, "")})`
          : (T0.names || {})[c.name] || c.name,
      }));
    b.missing = b.courses.filter((c) => c.credit === null).map((c) => c.name);
    const avg = (k) => {
      const v = b.courses.filter((c) => c[k] !== null && c.credit !== null);
      const w = v.reduce((a, c) => a + c.credit, 0);
      return w ? v.reduce((a, c) => a + c[k] * c.credit, 0) / w : null;
    };
    b.avg = [avg("s1"), avg("s2")];
    b.partial = b.avg.some((x) => x === null);
    const have = b.avg.filter((x) => x !== null);
    b.yearAvg = have.length ? have.reduce((a, c) => a + c, 0) / have.length : null;
    b.gpa = b.missing.length ? null : trComputeGpa(b.yearAvg, T0);
  }
  return out;
}

// ── Helpers for grades, academic years, and student rows ─────
function trHsGrades() {
  const all = P().grades.filter((g) => (trGradeNum(g) || 0) >= 9 && rosterFor(g).length);
  // Put G12, G11, G10 first (highest grade first) since Ryan's focus is G12 -> G11 -> G10
  return [...all].sort((a, b) => (trGradeNum(b) || 0) - (trGradeNum(a) || 0) || a.localeCompare(b));
}

function trRequiredYearsFor(gradeLabel) {
  const n = trGradeNum(gradeLabel) || 12;
  const arr = [];
  for (let i = 9; i <= Math.min(12, Math.max(9, n)); i++) arr.push(i);
  return arr;
}

function trSuggestYear(currentGradeLabel, targetGradeNum) {
  const curNum = trGradeNum(currentGradeLabel);
  const ay = String(P().academicYear || "");
  const m = /^(\d{4})-(\d{2,4})$/.exec(ay.trim());
  if (!curNum || !m) return ay;
  const diff = curNum - Number(targetGradeNum);
  const start = Number(m[1]) - diff;
  const endTwo = String((start + 1) % 100).padStart(2, "0");
  return `${start}-${endTwo}`;
}

function trStudentRows(sid) {
  const hist = TR.historyItems
    .filter((r) => r.f.StudentID === sid && !blank(r.f.Mark))
    .map((r) => ({
      id: r.id,
      g: trGradeNum(r.f.Grade) ?? Number(r.f.Grade),
      year: r.f.AcademicYear || "",
      s: trSem(r.f.Semester),
      course: String(r.f.Course || "").trim(),
      mark: Number(r.f.Mark),
      credits: blank(r.f.Credits) ? null : Number(r.f.Credits),
      source: "history",
    }))
    .filter((r) => r.g >= 9 && r.g <= 12 && r.s && r.course);
  const live = TR.liveBySid.get(sid) || [];
  return [...hist, ...live];
}

function trStudentSummary(st, gradeLabel, T0) {
  const sid = st.f.Title;
  const info = trParseInfo(TR.infoBySid.get(sid));
  const rows = trStudentRows(sid);
  const tr = buildTranscriptStudio(rows, T0, info.overrides);
  const req = trRequiredYearsFor(gradeLabel);
  const missingYears = req.filter((n) => !tr[n] || !tr[n].courses.length);
  const missingPrior = missingYears.filter((n) => n < (trGradeNum(gradeLabel) || 12));
  const missingCredits = req.flatMap((n) => (tr[n]?.missing || []).map((c) => `G${n}: ${c}`));
  const detailGaps = [];
  if (!info.gender) detailGaps.push("Gender");
  if (!info.grad) detailGaps.push("Grad date");
  const gpas = req.map((n) => tr[n]?.gpa).filter((v) => v !== null && v !== undefined);
  const cumGpa = gpas.length ? gpas.reduce((a, c) => a + c, 0) / gpas.length : null;
  const ready = missingPrior.length === 0 && missingCredits.length === 0 && detailGaps.length === 0 && Object.keys(tr).length > 0;
  return { sid, st, info, tr, req, missingYears, missingPrior, missingCredits, detailGaps, cumGpa, ready };
}

function trDmy(d) {
  return `${String(d.getDate()).padStart(2, "0")} ${d.toLocaleString("en-GB", { month: "short" }).toUpperCase()}. ${d.getFullYear()}`;
}

function trTodayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

function trFormatIssueDate(val) {
  const s = String(val || "").trim();
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (!m) return s || trDmy(new Date());
  return trDmy(new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
}

function trFormatCredit(c) {
  if (c === null || c === undefined || !Number.isFinite(Number(c))) return "?";
  const n = Number(c);
  return Number.isInteger(n) ? String(n) : String(n);
}

// ── SharePoint Loader (Lazy on Transcripts tab open) ─────────
async function ensureTranscriptData(force = false) {
  if (TR.loaded && !force) return;
  if (TR.loading && !force) return TR.loading;
  TR.loading = (async () => {
    const hsMarkGrades = P().grades.filter((g) => (trGradeNum(g) || 0) >= 9 && S.lists[marksListName(g)]);
    const [histItems, infoItems, ...liveLists] = await Promise.all([
      S.lists[L.history] ? readList(L.history) : Promise.resolve([]),
      S.lists[L.transcriptInfo] ? readList(L.transcriptInfo) : Promise.resolve([]),
      ...hsMarkGrades.map((g) => readList(marksListName(g)).then((items) => ({ g, items }))),
    ]);
    TR.historyItems = histItems;
    TR.infoBySid = new Map();
    TR.configItem = null;
    TR.savedCfg = null;
    for (const it of infoItems) {
      const sid = String(it.f.StudentID || it.f.Title || "").trim();
      if (sid === TR_CONFIG_ID) {
        TR.configItem = it;
        try { TR.savedCfg = JSON.parse(it.f.Attendance || "{}"); } catch (_) { TR.savedCfg = null; }
      } else if (sid) {
        TR.infoBySid.set(sid, it);
      }
    }
    TR.liveBySid = new Map();
    for (const { g, items } of liveLists) {
      const gNum = trGradeNum(g);
      for (const r of items) {
        if (blank(r.f.Score) || (r.f.Period || "Final") !== "Final") continue;
        const sem = trSem(r.f.Semester);
        const sid = r.f.StudentID;
        if (!sid || !sem || !gNum) continue;
        const arr = TR.liveBySid.get(sid) || [];
        arr.push({
          g: gNum,
          year: r.f.AcademicYear || "",
          s: sem,
          course: subjectDisplay(r.f),
          mark: Number(r.f.Score),
          credits: null,
          source: "live",
        });
        TR.liveBySid.set(sid, arr);
      }
    }
    TR.loaded = true;
    TR.loading = null;
  })().catch((e) => {
    TR.loading = null;
    throw e;
  });
  return TR.loading;
}

// ── Main View Router ─────────────────────────────────────────
function viewTranscriptStudio(main) {
  if (!canTranscript()) return (main.innerHTML = `<p class="muted">Not available.</p>`);
  if (S.trOpenGuide) {
    TR.subTab = "guide";
    S.trOpenGuide = false;
  }
  const grades = trHsGrades();
  if (!TR.grade || !grades.includes(TR.grade)) {
    TR.grade = grades.includes("G12") ? "G12" : grades[0] || "";
  }
  if (!TR.dateIssued) TR.dateIssued = trTodayIso();

  const missingLists = !S.lists[L.transcriptInfo] || !S.lists[L.history];

  main.innerHTML = `
    <div class="no-print">
      <div class="tr-studio-head">
        <div>
          <h1>High School Transcripts</h1>
          <p class="lede">Grades 9–12 official transcripts, historical marks entry, credit overrides, readiness checks, and Excel export.</p>
        </div>
        <div class="tr-actions-bar">
          <div class="flow-seg" role="tablist" aria-label="Transcript views">
            ${[
              ["readiness", "Readiness"],
              ["student", "Student & Past Marks"],
              ["import", "Bulk Import"],
              ["settings", "Settings"],
              ["guide", "How-to Guide"],
            ].map(([k, lbl]) => `<button type="button" role="tab" data-trtab="${k}" aria-selected="${TR.subTab === k}">${lbl}</button>`).join("")}
          </div>
          <button type="button" class="btn" id="trRefresh" ${TR.loading ? "disabled" : ""}>Refresh</button>
        </div>
      </div>
      <div id="flash"></div>
      ${missingLists ? notice("warn", "The <b>Transcript Info</b> and <b>Transcript History</b> lists don't exist yet. Ask ICT to run <b>Setup → step 1 (Check lists)</b> and <b>step 4 (Apply permissions)</b>.") : ""}
    </div>
    <div id="trBody">${TR.loaded || TR.subTab === "guide" ? "" : `<p class="muted no-print">Loading Grade 9–12 marks and transcript history…</p>`}</div>`;

  $$("[data-trtab]", main).forEach((b) => {
    b.onclick = () => {
      TR.subTab = b.dataset.trtab;
      viewTranscriptStudio(main);
    };
  });
  $("#trRefresh", main).onclick = async () => {
    TR.loaded = false;
    TR.editKey = "";
    TR.editDirty = false;
    viewTranscriptStudio(main);
  };

  const paintBody = () => {
    const body = $("#trBody", main);
    if (!body) return;
    if (TR.subTab === "readiness") renderTrReadiness(body, main);
    else if (TR.subTab === "student") renderTrStudent(body, main);
    else if (TR.subTab === "import") renderTrImport(body, main);
    else if (TR.subTab === "settings") renderTrSettings(body, main);
    else if (TR.subTab === "guide") renderTrGuide(body, main);
  };

  if (TR.subTab === "guide") {
    paintBody();
    if (!TR.loaded && !TR.loading) ensureTranscriptData().catch(() => {});
  } else if (TR.loaded) {
    paintBody();
  } else {
    ensureTranscriptData().then(() => {
      if (S.tab === "transcript") paintBody();
    }).catch((e) => {
      const body = $("#trBody", main);
      if (body) body.innerHTML = "";
      flash("error", e.message || "Couldn't load transcript records.");
    });
  }
}

// ── Sub-tab 1: G10–G12 Readiness Checklist ───────────────────
function renderTrReadiness(body, main) {
  const T0 = trSettings();
  const grades = trHsGrades();
  const g = TR.grade || grades[0] || "";
  const req = trRequiredYearsFor(g);
  const roster = rosterFor(g).sort((a, b) => (a.f.FullName || "").localeCompare(b.f.FullName || ""));
  const summaries = roster.map((st) => trStudentSummary(st, g, T0));

  const readyCount = summaries.filter((x) => x.ready).length;
  const missPriorCount = summaries.filter((x) => x.missingPrior.length > 0).length;
  const missFixCount = summaries.filter((x) => x.missingCredits.length > 0 || x.detailGaps.length > 0).length;

  const q = lc(TR.search);
  const shown = summaries.filter((x) => {
    if (q && !lc(x.st.f.FullName).includes(q) && !lc(x.st.f.CalledName).includes(q) && !lc(x.sid).includes(q)) return false;
    if (TR.statusFilter === "ready") return x.ready;
    if (TR.statusFilter === "missing_years") return x.missingPrior.length > 0;
    if (TR.statusFilter === "needs_fix") return x.missingCredits.length > 0 || x.detailGaps.length > 0;
    return true;
  });

  const yearCell = (x, n) => {
    const b = x.tr[n];
    if (!b || !b.courses.length) return `<td class="tr-yr-cell tr-yr-miss">Missing</td>`;
    if (b.missing.length) return `<td class="tr-yr-cell tr-yr-err" title="${esc(b.missing.join(", "))}">${b.courses.length} subj · ${b.missing.length} no credit</td>`;
    if (b.partial) return `<td class="tr-yr-cell tr-yr-part">${b.courses.length} subj · 1 sem</td>`;
    return `<td class="tr-yr-cell tr-yr-ok">${b.courses.length} subj · ${b.gpa !== null ? b.gpa.toFixed(2) : "–"}</td>`;
  };

  body.innerHTML = `
    <div class="tr-kpi-grid no-print">
      <div class="tr-kpi"><span class="k">${esc(g || "Grade")} Students</span><span class="v">${summaries.length}</span><span class="sub">Required grades: ${req.map((n) => "G" + n).join(", ")}</span></div>
      <div class="tr-kpi"><span class="k">Ready to Print</span><span class="v c-ok">${readyCount}</span><span class="sub">${summaries.length ? Math.round((readyCount / summaries.length) * 100) : 0}% complete</span></div>
      <div class="tr-kpi"><span class="k">Missing Prior Years</span><span class="v ${missPriorCount ? "c-warn" : "c-ok"}">${missPriorCount}</span><span class="sub">Need G9–G${Math.max(9, (trGradeNum(g) || 12) - 1)} past marks</span></div>
      <div class="tr-kpi"><span class="k">Missing Details / Credits</span><span class="v ${missFixCount ? "c-bad" : "c-ok"}">${missFixCount}</span><span class="sub">Gender, grad date, or credit rules</span></div>
    </div>

    <div class="card no-print">
      <div class="row" style="align-items:flex-end; margin-bottom:12px">
        <label style="max-width:140px"><span>Grade</span>
          <select id="trRdGrade">${grades.map((x) => `<option value="${esc(x)}" ${x === g ? "selected" : ""}>${esc(x)}</option>`).join("")}</select>
        </label>
        <label style="max-width:240px"><span>Search bobae</span>
          <input id="trRdSearch" type="search" placeholder="Name or Student ID…" value="${esc(TR.search)}">
        </label>
        <label style="max-width:210px"><span>Filter</span>
          <select id="trRdFilter">
            <option value="all" ${TR.statusFilter === "all" ? "selected" : ""}>All students (${summaries.length})</option>
            <option value="ready" ${TR.statusFilter === "ready" ? "selected" : ""}>Ready to print (${readyCount})</option>
            <option value="missing_years" ${TR.statusFilter === "missing_years" ? "selected" : ""}>Missing prior years (${missPriorCount})</option>
            <option value="needs_fix" ${TR.statusFilter === "needs_fix" ? "selected" : ""}>Missing details or credits (${missFixCount})</option>
          </select>
        </label>
        <div style="margin-left:auto" class="tr-actions-bar">
          <button type="button" class="btn" id="trRdGoImport">Bulk Import PDFs / Excel</button>
          <button type="button" class="btn primary" id="trRdExport" ${summaries.length ? "" : "disabled"}>Export ${esc(g)} (.xlsx)</button>
        </div>
      </div>

      ${shown.length ? `
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Bobae</th>
                ${req.map((n) => `<th>Grade ${n}</th>`).join("")}
                <th>Details</th>
                <th class="tr-num">Avg GPA</th>
                <th>Actions</th>
              </tr>
            </thead>
            <tbody>
              ${shown.map((x) => {
                const det = x.detailGaps.length ? `<span class="tr-status-warn">Missing ${esc(x.detailGaps.join(", "))}</span>` : `<span class="tr-status-ok">Complete</span>`;
                const nextMiss = x.missingPrior[0] || x.missingYears[0] || Math.max(9, (trGradeNum(g) || 12) - 1);
                return `<tr>
                  <td><b>${esc(x.st.f.FullName)}</b>${x.st.f.CalledName ? ` <span class="muted">(${esc(x.st.f.CalledName)})</span>` : ""}<div class="small muted">${esc(x.sid)}</div></td>
                  ${req.map((n) => yearCell(x, n)).join("")}
                  <td class="small">${det}</td>
                  <td class="tr-num"><b>${x.cumGpa !== null ? x.cumGpa.toFixed(2) : "–"}</b></td>
                  <td style="white-space:nowrap">
                    <button type="button" class="btn" data-edit-sid="${esc(x.sid)}" data-edit-g="${nextMiss}">Edit G${nextMiss}</button>
                    <button type="button" class="btn" data-open-sid="${esc(x.sid)}">Transcript</button>
                  </td>
                </tr>`;
              }).join("")}
            </tbody>
          </table>
        </div>` : `<p class="muted">No students match this filter.</p>`}
    </div>`;

  $("#trRdGrade", body).onchange = (e) => { TR.grade = e.target.value; TR.studentId = ""; renderTrReadiness(body, main); };
  $("#trRdSearch", body).oninput = (e) => { TR.search = e.target.value; renderTrReadiness(body, main); };
  $("#trRdFilter", body).onchange = (e) => { TR.statusFilter = e.target.value; renderTrReadiness(body, main); };
  $("#trRdGoImport", body).onclick = () => { TR.subTab = "import"; viewTranscriptStudio(main); };

  $$("[data-edit-sid]", body).forEach((b) => {
    b.onclick = () => {
      TR.studentId = b.dataset.editSid;
      TR.editGrade = Number(b.dataset.editG) || 9;
      TR.editKey = "";
      TR.editDirty = false;
      TR.subTab = "student";
      viewTranscriptStudio(main);
    };
  });
  $$("[data-open-sid]", body).forEach((b) => {
    b.onclick = () => {
      TR.studentId = b.dataset.openSid;
      TR.editKey = "";
      TR.editDirty = false;
      TR.subTab = "student";
      viewTranscriptStudio(main);
      setTimeout(() => { const p = $(".tr-page"); if (p) p.scrollIntoView({ behavior: "smooth", block: "start" }); }, 60);
    };
  });

  $("#trRdExport", body).onclick = async () => {
    try {
      await loadXlsx();
      const rows = summaries.map((x) => {
        const rec = {
          StudentID: x.sid,
          FullName: x.st.f.FullName || "",
          CalledName: x.st.f.CalledName || "",
          Grade: g,
          Gender: x.info.gender || "",
          GraduationDate: x.info.grad || "",
        };
        for (const n of req) {
          const b = x.tr[n];
          rec[`G${n}_Courses`] = b ? b.courses.length : 0;
          rec[`G${n}_YearAvg`] = b && b.yearAvg !== null ? Number(b.yearAvg.toFixed(1)) : "";
          rec[`G${n}_GPA`] = b && b.gpa !== null ? Number(b.gpa.toFixed(2)) : "";
        }
        rec.Cumulative_GPA = x.cumGpa !== null ? Number(x.cumGpa.toFixed(2)) : "";
        rec.Missing_Credits = x.missingCredits.join("; ");
        rec.Status = x.ready ? "Ready" : (x.missingPrior.length ? `Missing G${x.missingPrior.join(", G")}` : `Missing ${x.detailGaps.join(", ") || "credits"}`);
        return rec;
      });
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), `${g} Readiness`);
      download(wb, `Transcript_Readiness_${g}_${P().academicYear || "WZFS"}.xlsx`);
      flash("ok", `Exported ${g} readiness summary (${rows.length} students).`);
    } catch (e) {
      flash("error", e.message || "Excel export failed.");
    }
  };
}

// ── Sub-tab 2: Student Transcript & Past Marks Editor ────────
function loadEditorRowsFor(sid, gNum, gradeLabel) {
  const key = `${sid}|${gNum}`;
  if (TR.editKey === key && TR.editRows) return;
  const hist = TR.historyItems.filter((r) => r.f.StudentID === sid && (trGradeNum(r.f.Grade) ?? Number(r.f.Grade)) === gNum);
  const byCourse = new Map();
  let foundYear = "";
  for (const r of hist) {
    const course = String(r.f.Course || "").trim();
    const sem = trSem(r.f.Semester);
    if (!course || !sem) continue;
    if (!foundYear && r.f.AcademicYear) foundYear = r.f.AcademicYear;
    const k = lc(course);
    let row = byCourse.get(k);
    if (!row) {
      row = { course, credits: "", s1: "", s2: "", id1: null, id2: null };
      byCourse.set(k, row);
    }
    if (!blank(r.f.Credits) && row.credits === "") row.credits = String(r.f.Credits);
    if (sem === 1) { row.s1 = blank(r.f.Mark) ? "" : String(r.f.Mark); row.id1 = r.id; }
    if (sem === 2) { row.s2 = blank(r.f.Mark) ? "" : String(r.f.Mark); row.id2 = r.id; }
  }
  TR.editKey = key;
  TR.editYear = foundYear || trSuggestYear(gradeLabel, gNum);
  TR.editRows = [...byCourse.values()];
  TR.editDirty = false;
}

function trCourseSuggestions() {
  const set = new Set([
    "IGCSE English", "IGCSE Mathematics", "IGCSE Physics", "IGCSE Chemistry", "IGCSE Biology",
    "IGCSE ICT", "IGCSE Economics", "IGCSE Business Studies", "IGCSE History", "IGCSE Geography",
    "IGCSE Art & Design", "IGCSE Music", "IGCSE Chinese",
    "AS Mathematics", "AS Physics", "AS Chemistry", "AS Biology", "AS Economics", "AS Business",
    "AS Computer Science", "AS English", "AS Chinese", "AS Global Perspectives", "AS Art & Design",
    "A Level Mathematics", "A Level Physics", "A Level Chemistry", "A Level Biology", "A Level Economics",
    "A Level Business", "A Level Computer Science", "A Level Chinese", "A Level Art & Design",
    "Academic English", "Chinese", "PE", "PSME", "Careers", "Art", "Music",
  ]);
  for (const s of (S.subjects || [])) {
    if ((trGradeNum(s.f.Grade) || 0) >= 9 && s.f.Title) set.add(s.f.Title);
  }
  for (const r of TR.historyItems) {
    if (r.f.Course) set.add(String(r.f.Course).trim());
  }
  return [...set].sort((a, b) => a.localeCompare(b));
}

function trParseQuickPaste(text) {
  const lines = String(text || "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const parsed = [];
  const skipped = [];
  const parseMark = (v) => {
    const s = String(v ?? "").trim();
    if (!s || /^(n\/a|na|-|–|—)$/i.test(s)) return "";
    const n = Number(s.replace(/%$/, ""));
    return Number.isFinite(n) && n >= 0 && n <= 100 ? String(n) : null;
  };
  for (const line of lines) {
    const cols = line.includes("\t") ? line.split("\t").map((x) => x.trim()) : line.split(/\s{2,}|,/).map((x) => x.trim());
    if (cols.length < 2) { skipped.push(line); continue; }
    if (/^(subject|course|class)$/i.test(cols[0])) continue;
    const course = cols[0];
    if (!course) { skipped.push(line); continue; }
    let credits = "", s1 = "", s2 = "";
    if (cols.length >= 4) {
      // Course | Credit | S1 | S2
      const maybeCr = Number(cols[1]);
      const m1 = parseMark(cols[2]);
      const m2 = parseMark(cols[3]);
      if (Number.isFinite(maybeCr) && maybeCr > 0 && maybeCr <= 4 && m1 !== null && m2 !== null) {
        credits = String(maybeCr); s1 = m1; s2 = m2;
      } else {
        skipped.push(line); continue;
      }
    } else if (cols.length === 3) {
      // Course | S1 | S2
      const m1 = parseMark(cols[1]);
      const m2 = parseMark(cols[2]);
      if (m1 === null || m2 === null) { skipped.push(line); continue; }
      s1 = m1; s2 = m2;
    } else {
      // Course | S1
      const m1 = parseMark(cols[1]);
      if (m1 === null) { skipped.push(line); continue; }
      s1 = m1;
    }
    if (s1 === "" && s2 === "") { skipped.push(line); continue; }
    parsed.push({ course, credits, s1, s2 });
  }
  return { parsed, skipped };
}

function renderTrStudent(body, main) {
  const T0 = trSettings();
  const grades = trHsGrades();
  const g = TR.grade || grades[0] || "";
  const list = rosterFor(g).sort((a, b) => (a.f.FullName || "").localeCompare(b.f.FullName || ""));
  if (!TR.studentId || !list.some((s) => s.f.Title === TR.studentId)) {
    TR.studentId = list[0]?.f.Title || "";
    TR.editKey = "";
  }
  const idx = list.findIndex((s) => s.f.Title === TR.studentId);
  const stItem = list[idx];
  const sid = stItem?.f.Title || "";
  const st = stItem?.f || {};

  if (!sid) {
    body.innerHTML = `<div class="card no-print"><p class="muted">No students found in ${esc(g || "High School")}.</p></div>`;
    return;
  }

  loadEditorRowsFor(sid, TR.editGrade, g);
  const info = trParseInfo(TR.infoBySid.get(sid));
  const activeOverrides = TR.pendingOv.has(sid) ? { ...TR.pendingOv.get(sid) } : { ...info.overrides };
  const rows = trStudentRows(sid);
  const tr = buildTranscriptStudio(rows, T0, activeOverrides);
  const grs = [9, 10, 11, 12].filter((n) => tr[n]);
  const one = (v) => (v === null || v === undefined ? "–" : v.toFixed(1));
  const two = (v) => (v === null || v === undefined ? "–" : v.toFixed(2));

  const warn = [];
  for (const n of grs) {
    if (tr[n].missing.length) {
      warn.push(`Grade ${n}: no credit value for <b>${tr[n].missing.map(esc).join(", ")}</b>. Pick a credit below under <i>Course credits & overrides</i> to include it in the average and GPA.`);
    } else if (tr[n].partial) {
      warn.push(`Grade ${n} (${esc(tr[n].year)}): only one semester has marks so far, so its GPA is provisional.`);
    }
  }
  if (!info.gender) warn.push("Gender is not set.");
  if (!info.grad) warn.push("Graduation date is not set.");

  const hasMissingCredit = grs.some((n) => tr[n].missing.length > 0);
  const liveInEditGrade = (TR.liveBySid.get(sid) || []).filter((r) => r.g === TR.editGrade);
  const histCountByGrade = (n) => {
    const courses = new Set(TR.historyItems.filter((r) => r.f.StudentID === sid && (trGradeNum(r.f.Grade) ?? Number(r.f.Grade)) === n).map((r) => lc(r.f.Course)));
    return courses.size;
  };

  const courseSuggestions = trCourseSuggestions();

  const renderCreditCell = (row, i) => {
    const auto = trAutoCredit(row.course, T0);
    const val = row.credits === "" ? "auto" : String(row.credits);
    const isPreset = val === "auto" || TR_CREDIT_PRESETS.map(String).includes(val);
    return `<div class="tr-cred-wrap">
      <select class="tr-cred-sel" data-ed-cr="${i}">
        <option value="auto" ${val === "auto" ? "selected" : ""}>Auto (${auto === null ? "?" : trFormatCredit(auto)})</option>
        ${TR_CREDIT_PRESETS.map((p) => `<option value="${p}" ${val === String(p) ? "selected" : ""}>${p}${p === 1 ? " (Major)" : ""}</option>`).join("")}
        <option value="custom" ${!isPreset ? "selected" : ""}>Custom…</option>
      </select>
      ${!isPreset ? `<input type="number" step="0.05" min="0.05" max="10" class="tr-cred-custom" data-ed-crc="${i}" value="${esc(row.credits)}">` : ""}
    </div>`;
  };

  // All courses across grades for quick credit override (including live Marks G... courses!)
  const allCoursesFlat = grs.flatMap((n) => tr[n].courses.map((c) => ({ g: n, c })));

  const block = (n) => {
    const b = tr[n];
    return `<div class="tr-blk"><div class="tr-gh"><b>Grade ${n}</b><span>Year ${esc(b.year || "")}</span></div>
      <table class="tr-t"><thead><tr><th>Subject</th><th>Credit</th><th>S1</th><th>S2</th></tr></thead><tbody>
      ${b.courses.map((c) => `<tr><td>${esc(c.label)}</td><td>${trFormatCredit(c.credit)}</td><td>${c.s1 === null ? "N/A" : Math.round(c.s1)}</td><td>${c.s2 === null ? "N/A" : Math.round(c.s2)}</td></tr>`).join("")}
      <tr><td colspan="4" class="tr-nf">xx nothing follows xx</td></tr>
      <tr class="tr-tot"><td colspan="2">Totals:</td><td>${one(b.avg[0])}</td><td>${one(b.avg[1])}</td></tr></tbody></table></div>`;
  };
  const att = (n, k) => esc(info.att[n]?.[k] ?? "");
  const dob = String(st.DOB || "").slice(0, 10).replace(/-/g, "/");
  const dateIso = /^\d{4}-\d{2}-\d{2}$/.test(TR.dateIssued || "") ? TR.dateIssued : trTodayIso();
  const datePrinted = trFormatIssueDate(dateIso);
  const activeCbNote = trResolveCambridgeNote(info.cbBasis, info.cbNote, T0);

  body.innerHTML = `
    <datalist id="trCourseList">${courseSuggestions.map((c) => `<option value="${esc(c)}"></option>`).join("")}</datalist>

    <div class="card no-print">
      <div class="row" style="align-items:flex-end">
        <label style="max-width:140px"><span>Grade</span>
          <select id="trStGrade">${grades.map((x) => `<option value="${esc(x)}" ${x === g ? "selected" : ""}>${esc(x)}</option>`).join("")}</select>
        </label>
        <label style="max-width:340px"><span>Bobae (${idx + 1} of ${list.length})</span>
          <select id="trStPick">${list.map((s) => `<option value="${esc(s.f.Title)}" ${s.f.Title === sid ? "selected" : ""}>${esc(s.f.FullName)} · ${esc(s.f.Title)}</option>`).join("")}</select>
        </label>
        <div class="tr-actions-bar">
          <button type="button" class="btn" id="trPrev" ${idx <= 0 ? "disabled" : ""}>← Prev</button>
          <button type="button" class="btn" id="trNext" ${idx >= list.length - 1 ? "disabled" : ""}>Next →</button>
        </div>
        <div style="margin-left:auto" class="tr-actions-bar">
          <button type="button" class="btn" id="trExportXlsx">Export Student (.xlsx)</button>
          <button type="button" class="btn primary" id="trPrintTop" ${hasMissingCredit ? "disabled" : ""}>Print A4 Transcript</button>
        </div>
      </div>
    </div>

    <div class="card no-print">
      <div class="tr-studio-head" style="margin-bottom:10px">
        <div>
          <h3 style="margin:0 0 2px">Past Years Marks (Transcript History)</h3>
          <p class="small muted" style="margin:0">Enter or paste historical report-card marks for <b>${esc(st.FullName)}</b>. Live Final marks from SharePoint merge automatically.</p>
        </div>
        <div class="flow-seg" role="tablist" aria-label="Historical grade">
          ${[9, 10, 11, 12].map((n) => {
            const cnt = histCountByGrade(n);
            return `<button type="button" role="tab" data-edg="${n}" aria-selected="${TR.editGrade === n}">Grade ${n}${cnt ? ` (${cnt})` : ""}</button>`;
          }).join("")}
        </div>
      </div>

      <div class="row" style="align-items:flex-end; margin-bottom:10px">
        <label style="max-width:170px"><span>Academic year (Grade ${TR.editGrade})</span>
          <input id="trEdYear" type="text" placeholder="e.g. 2024-25" value="${esc(TR.editYear)}">
        </label>
        <div class="tr-actions-bar" style="margin-left:auto">
          <button type="button" class="btn" id="trTogglePaste">${TR.pasteOpen ? "Hide Paste Box" : "Paste from Excel"}</button>
          <button type="button" class="btn" id="trAddRow">+ Add course</button>
          <button type="button" class="btn primary" id="trSaveHist" ${!S.lists[L.history] ? "disabled" : ""}>${TR.editDirty ? "Save Grade " + TR.editGrade + " *" : "Save Grade " + TR.editGrade}</button>
        </div>
      </div>

      ${liveInEditGrade.length ? notice("info", `Grade ${TR.editGrade} already has <b>${new Set(liveInEditGrade.map((r) => r.course)).size} live Final subject(s)</b> from SharePoint Marks lists. Only add rows here for courses not already in live marks.`) : ""}

      ${TR.pasteOpen ? `
        <div class="tr-paste-box">
          <p class="small" style="margin:0 0 6px"><b>Paste rows copied from Excel</b> — one course per line: <code>Course [Tab] S1 [Tab] S2</code> or <code>Course [Tab] Credit [Tab] S1 [Tab] S2</code>. Use <code>N/A</code> or leave blank for a semester without a mark.</p>
          <textarea id="trPasteArea" placeholder="IGCSE Mathematics\t88\t91&#10;AS Global Perspectives\t85\t87&#10;Art\t1\t92\t94">${esc(TR.pasteText)}</textarea>
          <div class="tr-actions-bar" style="margin-top:8px">
            <button type="button" class="btn primary" id="trApplyPaste">Apply pasted rows to Grade ${TR.editGrade}</button>
            <button type="button" class="btn" id="trClearPaste">Clear</button>
          </div>
          <div id="trPasteMsg" class="small muted" style="margin-top:6px"></div>
        </div>` : ""}

      <div class="table-wrap" style="margin-top:10px">
        <table class="tr-editor-grid">
          <thead>
            <tr>
              <th style="min-width:220px">Course / Subject</th>
              <th style="min-width:170px">Credit (Auto or Override)</th>
              <th class="tr-num">S1 (Fall)</th>
              <th class="tr-num">S2 (Spring)</th>
              <th style="width:44px"></th>
            </tr>
          </thead>
          <tbody>
            ${TR.editRows.length ? TR.editRows.map((row, i) => `
              <tr>
                <td><input type="text" list="trCourseList" data-ed-course="${i}" value="${esc(row.course)}" placeholder="e.g. IGCSE Physics"></td>
                <td>${renderCreditCell(row, i)}</td>
                <td class="tr-num"><input type="number" step="0.1" min="0" max="100" class="tr-mark-in" data-ed-s1="${i}" value="${esc(row.s1)}" placeholder="N/A"></td>
                <td class="tr-num"><input type="number" step="0.1" min="0" max="100" class="tr-mark-in" data-ed-s2="${i}" value="${esc(row.s2)}" placeholder="N/A"></td>
                <td><button type="button" class="btn" data-ed-del="${i}" title="Remove course" style="padding:4px 8px">×</button></td>
              </tr>`).join("") : `<tr><td colspan="5" class="muted small">No saved history rows for Grade ${TR.editGrade} yet. Click <b>+ Add course</b> or <b>Paste from Excel</b>.</td></tr>`}
          </tbody>
        </table>
      </div>
    </div>

    <div class="card no-print">
      <h3 style="margin-top:0">Transcript Details & Per-Course Credit Overrides</h3>
      <div class="tr-split">
        <div>
          <div class="row">
            <label style="max-width:140px"><span>Gender</span>
              <select id="trGender"><option value=""></option><option ${info.gender === "Male" ? "selected" : ""}>Male</option><option ${info.gender === "Female" ? "selected" : ""}>Female</option></select>
            </label>
            <label style="max-width:175px"><span>Graduation date</span><input id="trGrad" type="date" value="${esc(info.grad)}"></label>
            <label style="max-width:175px"><span>Date issued</span><input id="trDate" type="date" value="${esc(dateIso)}"></label>
          </div>
          <div class="table-wrap" style="margin-top:10px">
            <table>
              <thead><tr><th>Attendance</th>${[9, 10, 11, 12].map((n) => `<th>G${n}</th>`).join("")}</tr></thead>
              <tbody>
                ${[["p", "Present"], ["a", "Auth. absence"], ["x", "Absent"]].map(([k, l]) => `<tr><td>${l}</td>${[9, 10, 11, 12].map((n) => `<td><input class="trAtt tr-mark-in" data-n="${n}" data-k="${k}" inputmode="numeric" style="width:62px" value="${att(n, k)}"></td>`).join("")}</tr>`).join("")}
              </tbody>
            </table>
          </div>
          <div style="margin-top:10px">
            <label><span>IGCSE / AS / A-Level marks footnote</span>
              <select id="trCbBasis">
                <option value="" ${!info.cbBasis ? "selected" : ""}>School default (${esc(trCambridgeBasisLabel(T0.cambridgeBasis))})</option>
                <option value="school" ${info.cbBasis === "school" ? "selected" : ""}>School-based internal marks only</option>
                <option value="cambridge" ${info.cbBasis === "cambridge" ? "selected" : ""}>Includes official Cambridge exam results</option>
                <option value="custom" ${info.cbBasis === "custom" ? "selected" : ""}>Custom footnote for this bobae…</option>
                <option value="none" ${info.cbBasis === "none" ? "selected" : ""}>Hide footnote on this transcript</option>
              </select>
            </label>
            <div id="trCbCustomWrap" style="margin-top:6px" ${info.cbBasis === "custom" ? "" : "hidden"}>
              <textarea id="trCbCustom" rows="2" maxlength="400" placeholder="e.g. IGCSE grades include official Cambridge exam results; AS/A-Level grades reflect WZFS school-based marks.">${esc(info.cbNote)}</textarea>
            </div>
          </div>
        </div>

        <div>
          <p class="small muted" style="margin:0 0 6px"><b>Course credits & overrides</b> — auto-filled from Ryan's Criteria. Switch <b>Art / Music</b> to <b>1 (Major)</b> or assign credits to custom/live courses here.</p>
          ${allCoursesFlat.length ? `
            <div class="table-wrap" style="max-height:230px; overflow-y:auto">
              <table>
                <thead><tr><th>Gr</th><th>Course</th><th>Source</th><th>Credit</th></tr></thead>
                <tbody>
                  ${allCoursesFlat.map(({ g: gn, c }) => {
                    const k = trOverrideKey(gn, c.name);
                    const hasOv = activeOverrides[k] !== undefined;
                    const ovVal = hasOv ? String(activeOverrides[k]) : "auto";
                    const isPre = ovVal === "auto" || TR_CREDIT_PRESETS.map(String).includes(ovVal);
                    const autoLbl = c.historyCredit !== null ? `Hist (${trFormatCredit(c.historyCredit)})` : (c.autoCredit !== null ? `Auto (${trFormatCredit(c.autoCredit)})` : "Auto (?)");
                    return `<tr${c.credit === null ? ` style="background:rgba(179,38,30,.12)"` : ""}>
                      <td class="small">G${gn}</td>
                      <td class="small">${esc(c.name)}</td>
                      <td class="small muted">${c.hasLive ? "Live" : "History"}</td>
                      <td>
                        <div class="tr-cred-wrap">
                          <select class="tr-cred-sel" data-ov-key="${esc(k)}">
                            <option value="auto" ${ovVal === "auto" ? "selected" : ""}>${autoLbl}</option>
                            ${TR_CREDIT_PRESETS.map((p) => `<option value="${p}" ${ovVal === String(p) ? "selected" : ""}>${p}${p === 1 ? " (Major)" : ""}</option>`).join("")}
                            <option value="custom" ${!isPre ? "selected" : ""}>Custom…</option>
                          </select>
                          ${!isPre ? `<input type="number" step="0.05" min="0.05" max="10" class="tr-cred-custom" data-ov-custom="${esc(k)}" value="${esc(ovVal)}">` : ""}
                        </div>
                      </td>
                    </tr>`;
                  }).join("")}
                </tbody>
              </table>
            </div>` : `<p class="small muted">No Grade 9–12 courses loaded for this bobae yet.</p>`}
        </div>
      </div>

      <div class="tr-actions-bar" style="margin-top:12px">
        <button type="button" class="btn primary" id="trSaveDetails" ${!S.lists[L.transcriptInfo] ? "disabled" : ""}>Save details & overrides</button>
        <button type="button" class="btn" id="trPrintBtn" ${hasMissingCredit ? "disabled" : ""}>Print A4 transcript</button>
        <span class="small muted">GPA mode: <b>${T0.gpaMode === "banded" ? "Banded 4.0 Scale" : "Linear (Year Avg × 4 ÷ 100)"}</b> · Signatory: <b>${esc(T0.registrar.name)}</b></span>
      </div>
      ${warn.map((w) => notice("warn", w)).join("")}
    </div>

    ${grs.length ? "" : `<p class="muted no-print">No Grade 9–12 final marks found for this bobae yet. Add past marks above or import an Excel sheet.</p>`}
    <div class="tr-preview-scroll">
      <div class="tr-page">
        <div class="tr-head">
          <div class="tr-school">${esc(T0.school)}</div>
          <div class="tr-title">${esc(T0.title)}</div>
          <div class="tr-sm">${esc(T0.address)}</div>
          <div class="tr-sm">${esc(T0.contact)}</div>
          <div class="tr-sm">${esc(T0.web)}</div>
        </div>
        <h5>1. Student Information</h5>
        <table class="tr-info">
          <tr><th>Name</th><th>Gender</th><th>DOB</th></tr>
          <tr><td>${esc(st.FullName)}${st.CalledName ? ` (${esc(st.CalledName)})` : ""}</td><td id="trGenderCell">${esc(info.gender)}</td><td>${esc(dob)}</td></tr>
          <tr><th colspan="3">Graduation Date</th></tr>
          <tr><td colspan="3" id="trGradCell">${esc(info.grad)}</td></tr>
        </table>
        <h5>2. Student Academic History</h5>
        <div class="tr-grid">${grs.map(block).join("")}</div>
        <h5>3. Summary of Academic Record</h5>
        <div class="tr-sum">
          <table class="tr-t">
            <thead><tr><th>ATTENDANCE</th>${[9, 10, 11, 12].map((n) => `<th>${n}</th>`).join("")}</tr></thead>
            <tbody>
              ${[["p", "Present"], ["a", "Authorized Absence"], ["x", "Absent"]].map(([k, l]) => `<tr><td>${l}</td>${[9, 10, 11, 12].map((n) => `<td>${att(n, k)}</td>`).join("")}</tr>`).join("")}
            </tbody>
          </table>
          <table class="tr-t">
            <thead><tr><th>ACADEMIC RECORD</th>${[9, 10, 11, 12].map((n) => `<th>${n}</th>`).join("")}</tr></thead>
            <tbody>
              <tr><td>Average (Percent %)</td>${[9, 10, 11, 12].map((n) => `<td>${tr[n] && !tr[n].missing.length ? one(tr[n].yearAvg) : ""}</td>`).join("")}</tr>
              <tr><td>GPA (Scale 4.0)</td>${[9, 10, 11, 12].map((n) => `<td>${tr[n] && !tr[n].missing.length ? (T0.gpaMode === "banded" ? two(tr[n].gpa) : one(tr[n].gpa)) : ""}</td>`).join("")}</tr>
            </tbody>
          </table>
        </div>
        <h5>4. Grading Scale Conversion</h5>
        <table class="tr-t tr-scale">
          <thead><tr><th>Score</th><th>IGCSE Grade Equivalent</th><th>A Level Grade Equivalent</th><th>Comment</th></tr></thead>
          <tbody>
            ${(T0.scale || []).map((r) => `<tr><td>${esc(r[0])}</td><td>${esc(r[1])}</td><td>${esc(r[2])}</td><td>${esc(r[3])}</td></tr>`).join("")}
          </tbody>
        </table>
        <div class="tr-basis-note" id="trBasisNote" ${activeCbNote ? "" : "hidden"}>${esc(activeCbNote)}</div>
        <div class="tr-sign">
          ${T0.registrar.showSig && T0.registrar.sig ? `<img src="${esc(T0.registrar.sig)}" alt="">` : ""}
          <div><b>${esc(T0.registrar.name || "")}</b></div>
          <div>${esc(T0.registrar.title || "")}</div>
        </div>
        <div class="tr-date">${esc(datePrinted)}</div>
        <div class="tr-foot"><b>${esc(T0.school)}</b>${(T0.footer || []).map((f) => `<div>${esc(f)}</div>`).join("")}</div>
      </div>
    </div>`;

  // Wire navigation controls
  $("#trStGrade", body).onchange = (e) => { TR.grade = e.target.value; TR.studentId = ""; TR.editKey = ""; renderTrStudent(body, main); };
  $("#trStPick", body).onchange = (e) => { TR.studentId = e.target.value; TR.editKey = ""; renderTrStudent(body, main); };
  $("#trPrev", body).onclick = () => { if (idx > 0) { TR.studentId = list[idx - 1].f.Title; TR.editKey = ""; renderTrStudent(body, main); } };
  $("#trNext", body).onclick = () => { if (idx < list.length - 1) { TR.studentId = list[idx + 1].f.Title; TR.editKey = ""; renderTrStudent(body, main); } };
  $("#trPrintTop", body).onclick = () => window.print();
  $("#trPrintBtn", body).onclick = () => window.print();
  $("#trDate", body).oninput = $("#trDate", body).onchange = (e) => {
    TR.dateIssued = e.target.value;
    const el = $(".tr-date", body);
    if (el) el.textContent = trFormatIssueDate(e.target.value);
  };
  const syncCbPreview = () => {
    const bVal = $("#trCbBasis", body)?.value || "";
    const cWrap = $("#trCbCustomWrap", body);
    const cText = $("#trCbCustom", body)?.value || "";
    if (cWrap) cWrap.hidden = bVal !== "custom";
    const noteEl = $("#trBasisNote", body);
    if (noteEl) {
      const txt = trResolveCambridgeNote(bVal, cText, T0);
      noteEl.textContent = txt;
      noteEl.hidden = !txt;
    }
  };
  if ($("#trCbBasis", body)) $("#trCbBasis", body).onchange = syncCbPreview;
  if ($("#trCbCustom", body)) $("#trCbCustom", body).oninput = syncCbPreview;

  // Wire Past Marks editor
  $$("[data-edg]", body).forEach((b) => {
    b.onclick = () => {
      const nextG = Number(b.dataset.edg);
      if (nextG === TR.editGrade) return;
      if (TR.editDirty) flash("warn", `Switched to Grade ${nextG} (unsaved edits on Grade ${TR.editGrade} were not saved).`);
      TR.editGrade = nextG;
      TR.editKey = "";
      renderTrStudent(body, main);
    };
  });
  $("#trEdYear", body).oninput = (e) => { TR.editYear = e.target.value; TR.editDirty = true; };
  $("#trTogglePaste", body).onclick = () => { TR.pasteOpen = !TR.pasteOpen; renderTrStudent(body, main); };
  $("#trAddRow", body).onclick = () => {
    TR.editRows.push({ course: "", credits: "", s1: "", s2: "", id1: null, id2: null });
    TR.editDirty = true;
    renderTrStudent(body, main);
  };

  $$("[data-ed-course]", body).forEach((el) => {
    el.oninput = () => { TR.editRows[Number(el.dataset.edCourse)].course = el.value; TR.editDirty = true; };
    el.onchange = () => renderTrStudent(body, main);
  });
  $$("[data-ed-s1]", body).forEach((el) => {
    el.oninput = () => { TR.editRows[Number(el.dataset.edS1)].s1 = el.value; TR.editDirty = true; };
  });
  $$("[data-ed-s2]", body).forEach((el) => {
    el.oninput = () => { TR.editRows[Number(el.dataset.edS2)].s2 = el.value; TR.editDirty = true; };
  });
  $$("[data-ed-cr]", body).forEach((el) => {
    el.onchange = () => {
      const i = Number(el.dataset.edCr);
      if (el.value === "auto") TR.editRows[i].credits = "";
      else if (el.value === "custom") TR.editRows[i].credits = TR.editRows[i].credits || "1.5";
      else TR.editRows[i].credits = el.value;
      TR.editDirty = true;
      renderTrStudent(body, main);
    };
  });
  $$("[data-ed-crc]", body).forEach((el) => {
    el.oninput = () => { TR.editRows[Number(el.dataset.edCrc)].credits = el.value; TR.editDirty = true; };
  });
  $$("[data-ed-del]", body).forEach((el) => {
    el.onclick = () => {
      TR.editRows.splice(Number(el.dataset.edDel), 1);
      TR.editDirty = true;
      renderTrStudent(body, main);
    };
  });

  if (TR.pasteOpen) {
    $("#trPasteArea", body).oninput = (e) => { TR.pasteText = e.target.value; };
    $("#trClearPaste", body).onclick = () => { TR.pasteText = ""; renderTrStudent(body, main); };
    $("#trApplyPaste", body).onclick = () => {
      const { parsed, skipped } = trParseQuickPaste(TR.pasteText);
      if (!parsed.length) {
        const m = $("#trPasteMsg", body);
        if (m) m.innerHTML = `<span class="tr-status-bad">No valid rows recognized. Expected Course [Tab] S1 [Tab] S2 (marks 0–100).</span>`;
        return;
      }
      for (const p of parsed) {
        const existing = TR.editRows.find((r) => lc(r.course) === lc(p.course));
        if (existing) {
          if (p.credits !== "") existing.credits = p.credits;
          if (p.s1 !== "") existing.s1 = p.s1;
          if (p.s2 !== "") existing.s2 = p.s2;
        } else {
          TR.editRows.push({ course: p.course, credits: p.credits, s1: p.s1, s2: p.s2, id1: null, id2: null });
        }
      }
      TR.editDirty = true;
      TR.pasteOpen = false;
      TR.pasteText = "";
      flash("ok", `Added ${parsed.length} course(s) to Grade ${TR.editGrade}${skipped.length ? ` (${skipped.length} line(s) skipped)` : ""}. Click Save Grade ${TR.editGrade} to store in SharePoint.`);
      renderTrStudent(body, main);
    };
  }

  // Save Past Marks for this (student, grade) via Graph /$batch
  $("#trSaveHist", body).onclick = async () => {
    const btn = $("#trSaveHist", body);
    const year = TR.editYear.trim();
    const gStr = `G${TR.editGrade}`;
    const existing = TR.historyItems.filter((r) => r.f.StudentID === sid && (trGradeNum(r.f.Grade) ?? Number(r.f.Grade)) === TR.editGrade);
    const existingByKey = new Map();
    for (const it of existing) {
      const sem = trSem(it.f.Semester);
      if (sem) existingByKey.set(`${lc(it.f.Course)}|${sem}`, it);
    }
    const desiredKeys = new Set();
    const reqs = [];
    for (const row of TR.editRows) {
      const course = String(row.course || "").trim();
      if (!course) continue;
      const crNum = row.credits !== "" && Number.isFinite(Number(row.credits)) && Number(row.credits) > 0 ? Number(row.credits) : null;
      for (const [sem, semName, rawMark] of [[1, "Fall", row.s1], [2, "Spring", row.s2]]) {
        const str = String(rawMark ?? "").trim();
        if (str === "") continue;
        const mark = Number(str);
        if (!Number.isFinite(mark) || mark < 0 || mark > 100) {
          return flash("error", `Invalid mark "${str}" for ${course} (S${sem}). Marks must be between 0 and 100.`);
        }
        const key = `${lc(course)}|${sem}`;
        desiredKeys.add(key);
        const fields = {
          Title: `${sid} · ${gStr} · S${sem} · ${course}`,
          StudentID: sid,
          FullName: st.FullName || "",
          Grade: gStr,
          AcademicYear: year,
          Semester: semName,
          Course: course,
          Mark: mark,
          Source: "Manual",
        };
        const match = existingByKey.get(key);
        if (match) {
          if (crNum !== null) fields.Credits = crNum;
          else if (!blank(match.f.Credits)) fields.Credits = null;
          reqs.push({ method: "PATCH", url: `${itemsUrl(L.history)}/${match.id}/fields`, body: fields });
        } else {
          if (crNum !== null) fields.Credits = crNum;
          reqs.push({ method: "POST", url: itemsUrl(L.history), body: { fields } });
        }
      }
    }
    // Delete removed/cleared rows for this student & grade
    for (const [key, it] of existingByKey.entries()) {
      if (!desiredKeys.has(key)) {
        reqs.push({ method: "DELETE", url: `${itemsUrl(L.history)}/${it.id}` });
      }
    }
    if (!reqs.length) {
      TR.editDirty = false;
      return flash("ok", "Nothing to update.");
    }
    btn.disabled = true;
    btn.textContent = `Saving (${reqs.length})…`;
    try {
      const res = await batch(reqs);
      const bad = batchFailures(res);
      if (bad.length) throw new Error(`${bad.length} of ${reqs.length} row(s) failed to save. Check permissions or try again.`);
      // Refresh only Transcript History list to pick up new IDs
      TR.historyItems = await readList(L.history);
      TR.editKey = "";
      TR.editDirty = false;
      flash("ok", `Saved Grade ${TR.editGrade} past marks for ${st.FullName}.`);
      renderTrStudent(body, main);
    } catch (e) {
      flash("error", e.message || "Couldn't save past marks.");
      btn.disabled = false;
      btn.textContent = `Save Grade ${TR.editGrade} *`;
    }
  };

  // Wire per-course credit overrides (live update preview without mutating saved cache)
  const workingOverrides = { ...activeOverrides };
  $$("[data-ov-key]", body).forEach((el) => {
    el.onchange = () => {
      const k = el.dataset.ovKey;
      if (el.value === "auto") delete workingOverrides[k];
      else if (el.value === "custom") workingOverrides[k] = workingOverrides[k] || 1;
      else workingOverrides[k] = Number(el.value);
      TR.pendingOv.set(sid, { ...workingOverrides });
      renderTrStudent(body, main);
      flash("warn", "Credit override previewed — click Save details & overrides to store in SharePoint.");
    };
  });
  $$("[data-ov-custom]", body).forEach((el) => {
    el.onchange = () => {
      const k = el.dataset.ovCustom;
      const num = Number(el.value);
      if (Number.isFinite(num) && num > 0) workingOverrides[k] = num;
      TR.pendingOv.set(sid, { ...workingOverrides });
      renderTrStudent(body, main);
      flash("warn", "Credit override previewed — click Save details & overrides to store in SharePoint.");
    };
  });

  // Save Details + Attendance + Credit Overrides to Transcript Info
  $("#trSaveDetails", body).onclick = async () => {
    const btn = $("#trSaveDetails", body);
    const a = {};
    $$(".trAtt", body).forEach((i) => {
      const v = i.value.trim();
      if (v !== "") (a[i.dataset.n] = a[i.dataset.n] || {})[i.dataset.k] = Number(v);
    });
    const ov = {};
    $$("[data-ov-key]", body).forEach((sel) => {
      const k = sel.dataset.ovKey;
      if (sel.value === "auto") return;
      if (sel.value === "custom") {
        const cIn = body.querySelector(`[data-ov-custom="${CSS.escape(k)}"]`);
        const num = Number(cIn?.value);
        if (Number.isFinite(num) && num > 0) ov[k] = num;
      } else {
        const num = Number(sel.value);
        if (Number.isFinite(num) && num > 0) ov[k] = num;
      }
    });
    const genderVal = $("#trGender", body).value;
    const cbBasisVal = $("#trCbBasis", body)?.value || "";
    const cbNoteVal = $("#trCbCustom", body)?.value || "";
    const fields = {
      Title: sid,
      StudentID: sid,
      FullName: st.FullName || "",
      GraduationDate: $("#trGrad", body).value,
      Attendance: trSerializeInfoPayload(a, ov, cbBasisVal, cbNoteVal),
    };
    if (genderVal) fields.Gender = genderVal;
    btn.disabled = true;
    try {
      if (!S.lists[L.transcriptInfo]) throw new Error("The Transcript Info list doesn't exist yet. Ask ICT to run Setup → step 1.");
      const existingItem = TR.infoBySid.get(sid);
      if (existingItem && existingItem.id) {
        await graph("PATCH", `${itemsUrl(L.transcriptInfo)}/${existingItem.id}/fields`, fields);
        existingItem.f = { ...existingItem.f, ...fields };
      } else {
        const created = await graph("POST", itemsUrl(L.transcriptInfo), { fields });
        TR.infoBySid.set(sid, { id: created.id, f: { ...fields } });
      }
      TR.pendingOv.delete(sid);
      flash("ok", "Saved transcript details and credit overrides.");
      renderTrStudent(body, main);
    } catch (e) {
      flash("error", e.message || "Couldn't save details.");
      btn.disabled = false;
    }
  };

  // Single-student Excel export
  $("#trExportXlsx", body).onclick = async () => {
    try {
      await loadXlsx();
      const wb = XLSX.utils.book_new();
      const summaryRows = [
        { Field: "School", Value: T0.school },
        { Field: "Student Name", Value: st.FullName || "" },
        { Field: "Called Name", Value: st.CalledName || "" },
        { Field: "Student ID", Value: sid },
        { Field: "Current Grade", Value: g },
        { Field: "Gender", Value: info.gender || "" },
        { Field: "DOB", Value: dob },
        { Field: "Graduation Date", Value: info.grad || "" },
        { Field: "Date Issued", Value: datePrinted },
        { Field: "GPA Mode", Value: T0.gpaMode === "banded" ? "Banded 4.0" : "Linear (Year Avg x 4 / 100)" },
        { Field: "Cambridge Marks Footnote", Value: activeCbNote || "(None)" },
        { Field: "Signatory", Value: `${T0.registrar.name} (${T0.registrar.title})` },
      ];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summaryRows), "Student Info");

      const courseRows = [];
      const yearlyRows = [];
      for (const n of [9, 10, 11, 12]) {
        const b = tr[n];
        if (!b) continue;
        for (const c of b.courses) {
          courseRows.push({
            Grade: `G${n}`,
            AcademicYear: b.year || "",
            Subject: c.label,
            Credit: c.credit === null ? "" : c.credit,
            S1: c.s1 === null ? "N/A" : Math.round(c.s1),
            S2: c.s2 === null ? "N/A" : Math.round(c.s2),
            Source: c.hasLive ? "Live" : "History",
          });
        }
        yearlyRows.push({
          Grade: `G${n}`,
          AcademicYear: b.year || "",
          S1_Weighted_Avg: b.avg[0] !== null ? Number(b.avg[0].toFixed(1)) : "",
          S2_Weighted_Avg: b.avg[1] !== null ? Number(b.avg[1].toFixed(1)) : "",
          Year_Avg: b.yearAvg !== null ? Number(b.yearAvg.toFixed(1)) : "",
          GPA_4_0: b.gpa !== null ? Number(b.gpa.toFixed(2)) : "",
          Present: info.att[n]?.p ?? "",
          Authorized_Absence: info.att[n]?.a ?? "",
          Absent: info.att[n]?.x ?? "",
        });
      }
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(courseRows.length ? courseRows : [{ Note: "No courses yet" }]), "Courses");
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(yearlyRows.length ? yearlyRows : [{ Note: "No yearly summary yet" }]), "Yearly Summary");
      const safeName = (st.FullName || sid).replace(/[^a-z0-9]+/gi, "_");
      download(wb, `Transcript_${safeName}_${sid}.xlsx`);
      flash("ok", `Downloaded Excel transcript for ${st.FullName}.`);
    } catch (e) {
      flash("error", e.message || "Excel export failed.");
    }
  };
}

// ── Sub-tab 3: Bulk Excel Upload, Multi-Student Paste & Report Card PDF Extractor ──
function trNormPersonName(s) {
  return String(s || "")
    .replace(/\([^)]*\)/g, " ")
    .replace(/[_.,-]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function trResolveStudent(rawId, rawName) {
  const idClean = lc(rawId);
  const nameRaw = String(rawName || "").trim();
  const nameClean = lc(nameRaw);
  const all = S.students || [];
  if (idClean) {
    const byId = all.find((s) => lc(s.f.Title) === idClean);
    if (byId) return byId;
  }
  if (!nameClean) return null;

  // 1. Exact FullName or CertificateName match
  const exact = all.find((s) => lc(s.f.FullName) === nameClean || lc(s.f.CertificateName) === nameClean);
  if (exact) return exact;

  // 2. Normalized match (strips "(Nickname)", underscores, punctuation)
  const norm = trNormPersonName(nameRaw);
  if (!norm) return null;
  const byNorm = all.find((s) => trNormPersonName(s.f.FullName) === norm || trNormPersonName(s.f.CertificateName) === norm);
  if (byNorm) return byNorm;

  // 3. Reversed word order (e.g. "Lee Seoyeon" <-> "Seoyeon Lee")
  const tokens = norm.split(" ").filter(Boolean);
  if (tokens.length >= 2) {
    const rev = [...tokens].reverse().join(" ");
    const sorted = [...tokens].sort().join(" ");
    const byRev = all.find((s) => {
      const fn = trNormPersonName(s.f.FullName);
      if (fn === rev) return true;
      const ft = fn.split(" ").filter(Boolean);
      return ft.length === tokens.length && [...ft].sort().join(" ") === sorted;
    });
    if (byRev) return byRev;
  }

  // 4. Nickname in parentheses + surname (e.g. "Seoyeon Lee (Vivian)" or "Vivian Lee")
  const parenM = /\(([^)]+)\)/.exec(nameRaw);
  const nick = parenM ? trNormPersonName(parenM[1]) : "";
  const byNick = all.find((s) => {
    const called = trNormPersonName(s.f.CalledName);
    const fullTokens = trNormPersonName(s.f.FullName).split(" ").filter(Boolean);
    if (!called || !fullTokens.length) return false;
    if (nick && called === nick && tokens.some((t) => fullTokens.includes(t))) return true;
    return tokens.includes(called) && tokens.some((t) => t !== called && fullTokens.includes(t));
  });
  return byNick || null;
}

// ── Pure-JS Report Card PDF AcroForm Extractor (zero dependencies, 100% client-side) ──
async function trInflatePdfStream(bytes) {
  if (typeof DecompressionStream === "function") {
    const run = async (fmt) => {
      const ds = new DecompressionStream(fmt);
      const w = ds.writable.getWriter();
      w.write(bytes);
      w.close();
      const out = await new Response(ds.readable).arrayBuffer();
      return new Uint8Array(out);
    };
    try { return await run("deflate"); } catch (_) {}
    try { return await run("deflate-raw"); } catch (_) {}
  }
  // Fallback for Node test environments
  if (typeof require === "function") {
    try { return new Uint8Array(require("zlib").inflateSync(bytes)); } catch (_) {}
  }
  return null;
}

function trBytesToLatin1(bytes) {
  let out = "";
  const CHUNK = 32768;
  for (let i = 0; i < bytes.length; i += CHUNK) {
    out += String.fromCharCode.apply(null, bytes.subarray(i, Math.min(i + CHUNK, bytes.length)));
  }
  return out;
}

function trDecodePdfString(raw) {
  if (!raw) return "";
  let u = "";
  for (let i = 0; i < raw.length; i++) {
    if (raw[i] === "\\" && i + 1 < raw.length) {
      const n = raw[++i];
      if (n === "n") u += "\n";
      else if (n === "r") u += "\r";
      else if (n === "t") u += "\t";
      else if (n === "b") u += "\b";
      else if (n === "f") u += "\f";
      else if (n === "\r" || n === "\n") {
        if (n === "\r" && raw[i + 1] === "\n") i++;
      } else if (n >= "0" && n <= "7") {
        let oct = n;
        while (oct.length < 3 && i + 1 < raw.length && raw[i + 1] >= "0" && raw[i + 1] <= "7") oct += raw[++i];
        u += String.fromCharCode(parseInt(oct, 8));
      } else {
        u += n;
      }
    } else {
      u += raw[i];
    }
  }
  if (u.length >= 2 && u.charCodeAt(0) === 0xFE && u.charCodeAt(1) === 0xFF) {
    let dec = "";
    for (let i = 2; i + 1 < u.length; i += 2) dec += String.fromCharCode((u.charCodeAt(i) << 8) | u.charCodeAt(i + 1));
    return dec;
  }
  return u;
}

function trReadPdfDictString(dict, key) {
  const re = new RegExp(`/${key}\\s*(\\(|<)`);
  const m = re.exec(dict);
  if (!m) return null;
  let i = m.index + m[0].length - 1;
  if (dict[i] === "<") {
    const end = dict.indexOf(">", i + 1);
    if (end < 0) return "";
    const hex = dict.slice(i + 1, end).replace(/\s+/g, "");
    const bytes = new Uint8Array(Math.floor(hex.length / 2));
    for (let j = 0; j < bytes.length; j++) bytes[j] = parseInt(hex.slice(j * 2, j * 2 + 2), 16);
    if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
      let dec = "";
      for (let j = 2; j + 1 < bytes.length; j += 2) dec += String.fromCharCode((bytes[j] << 8) | bytes[j + 1]);
      return dec;
    }
    try { return new TextDecoder("utf-8").decode(bytes); } catch (_) { return trBytesToLatin1(bytes); }
  }
  let depth = 1;
  let raw = "";
  i++;
  while (i < dict.length && depth > 0) {
    if (dict[i] === "\\" && i + 1 < dict.length) {
      raw += dict[i] + dict[i + 1];
      i += 2;
      continue;
    }
    if (dict[i] === "(") depth++;
    else if (dict[i] === ")") {
      depth--;
      if (depth === 0) break;
    }
    raw += dict[i++];
  }
  return trDecodePdfString(raw);
}

function trNormAcademicYear(raw) {
  const s = String(raw || "").trim();
  const m = s.match(/(20\d{2})\s*[-–/]\s*(?:20)?(\d{2})/);
  return m ? `${m[1]}-${m[2]}` : s;
}

function trGuessNameFromFilename(fileName) {
  return String(fileName || "")
    .replace(/\.pdf$/i, "")
    .replace(/[_–—]+/g, " ")
    .replace(/\b20\d{2}\s*[-–]?\s*(?:20)?\d{2}\b/g, " ")
    .replace(/\b(report\s*card|wzfs|fall|spring|semester|sem\s*[12]|s[12]|final|midterm|g(?:rade)?\s*(?:9-?[12]|1[0-2]|[1-9]))\b/gi, " ")
    .replace(/[-]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

async function trExtractReportCardPdf(arrayBuffer, fileName) {
  const bytes = new Uint8Array(arrayBuffer);
  const str = trBytesToLatin1(bytes);
  const objs = new Map();

  // 1. Parse direct objects
  const directRe = /(\d+)\s+0\s+obj\b([\s\S]*?)endobj/g;
  let m;
  while ((m = directRe.exec(str)) !== null) {
    objs.set(Number(m[1]), { body: m[2], start: m.index });
  }

  // 2. Decompress PDF 1.5+ /ObjStm compressed object streams
  for (const [, entry] of [...objs.entries()]) {
    if (!/\/Type\s*\/ObjStm\b/.test(entry.body)) continue;
    const firstM = /\/First\s+(\d+)/.exec(entry.body);
    if (!firstM) continue;
    const sIdx = str.indexOf("stream", entry.start);
    if (sIdx < 0) continue;
    let absStart = sIdx + 6;
    if (bytes[absStart] === 13 && bytes[absStart + 1] === 10) absStart += 2;
    else if (bytes[absStart] === 10 || bytes[absStart] === 13) absStart += 1;
    const absEnd = str.indexOf("endstream", absStart);
    if (absEnd < 0) continue;
    const inflated = await trInflatePdfStream(bytes.subarray(absStart, absEnd));
    if (!inflated) continue;
    const out = trBytesToLatin1(inflated);
    const first = Number(firstM[1]);
    const header = out.slice(0, first).trim().split(/\s+/).map(Number);
    for (let i = 0; i + 1 < header.length; i += 2) {
      const oid = header[i];
      const off = header[i + 1];
      const nextOff = i + 3 < header.length ? header[i + 3] : (out.length - first);
      objs.set(oid, { body: out.slice(first + off, first + nextOff), start: -1 });
    }
  }

  // 3. Identify Page 1 and its MediaBox + Annots list
  let page1Id = null;
  for (const [, entry] of objs.entries()) {
    if (/\/Type\s*\/Pages\b/.test(entry.body)) {
      const km = /\/Kids\s*\[\s*(\d+)\s+0\s+R/.exec(entry.body);
      if (km) { page1Id = Number(km[1]); break; }
    }
  }
  let pageW = 540;
  let pageH = 780;
  let page1Annots = null;
  if (page1Id && objs.has(page1Id)) {
    const p1 = objs.get(page1Id).body;
    const mb = /\/MediaBox\s*\[\s*([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)\s*\]/.exec(p1);
    if (mb) {
      pageW = Math.max(100, Number(mb[3]) - Number(mb[1]));
      pageH = Math.max(100, Number(mb[4]) - Number(mb[2]));
    }
    const amInline = /\/Annots\s*\[([\s\S]*?)\]/.exec(p1);
    const amRef = /\/Annots\s+(\d+)\s+0\s+R/.exec(p1);
    const annotSrc = amInline ? amInline[1] : (amRef && objs.has(Number(amRef[1])) ? objs.get(Number(amRef[1])).body : "");
    if (annotSrc) {
      page1Annots = new Set([...annotSrc.matchAll(/(\d+)\s+0\s+R/g)].map((x) => Number(x[1])));
    }
  }

  // 4. Collect Page 1 AcroForm widgets with coordinates & values
  const widgets = [];
  for (const [id, entry] of objs.entries()) {
    if (page1Annots && !page1Annots.has(id)) continue;
    const b = entry.body;
    const rectM = /\/Rect\s*\[\s*([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)\s*\]/.exec(b);
    if (!rectM) continue;
    // Value may live on the widget itself or its /Parent field
    let val = trReadPdfDictString(b, "V");
    if (val === null) {
      const pm = /\/Parent\s+(\d+)\s+0\s+R/.exec(b);
      if (pm && objs.has(Number(pm[1]))) val = trReadPdfDictString(objs.get(Number(pm[1])).body, "V");
    }
    const cleanVal = String(val || "").replace(/[\r\n]+/g, " ").trim();
    const x1 = Number(rectM[1]);
    const y1 = Number(rectM[2]);
    const x2 = Number(rectM[3]);
    const y2 = Number(rectM[4]);
    const tName = trReadPdfDictString(b, "T") || "";
    widgets.push({
      id,
      t: tName,
      val: cleanVal,
      x: x1,
      y: (y1 + y2) / 2,
      nx: x1 / pageW,
      ny: ((y1 + y2) / 2) / pageH,
    });
  }

  const warnings = [];
  const flattened = !widgets.length;
  if (flattened) {
    warnings.push("Flattened or scanned PDF — copy its marks and paste them into the student's section.");
  }

  // 5. Extract Header fields (School Year, Student Name, Grade, Semester)
  let year = "";
  let rawName = "";
  let grade = "";
  let sem = null;

  for (const w of widgets) {
    if (!w.val) continue;
    if (!year && w.ny >= 0.84 && w.nx <= 0.4 && /20\d{2}\s*[-–/]\s*(?:20)?\d{2}/.test(w.val)) {
      year = trNormAcademicYear(w.val);
    } else if (!rawName && w.ny >= 0.80 && w.ny <= 0.86 && w.nx >= 0.18 && w.nx <= 0.55) {
      rawName = w.val;
    } else if (!grade && w.ny >= 0.80 && w.ny <= 0.86 && w.nx >= 0.60) {
      const gm = /\bG(?:rade\s*)?(9(?:-?[12])?|1[0-2]|[1-8])\b/i.exec(w.val);
      if (gm) grade = `G${gm[1].replace(/\s+/g, "")}`;
    } else if (!sem && w.ny >= 0.72 && w.ny <= 0.79 && w.nx >= 0.60) {
      if (/fall|s1|sem(?:ester)?\s*1/i.test(w.val)) sem = 1;
      else if (/spring|s2|sem(?:ester)?\s*2/i.test(w.val)) sem = 2;
    }
  }
  // Fallbacks across header area if coordinates shifted slightly
  if (!year) {
    const yw = widgets.find((w) => w.ny >= 0.75 && /20\d{2}\s*[-–/]\s*(?:20)?\d{2}/.test(w.val));
    if (yw) year = trNormAcademicYear(yw.val);
  }
  if (!sem) {
    const sw = widgets.find((w) => w.ny >= 0.70 && /(fall|spring)\s+semester/i.test(w.val));
    if (sw) sem = /spring/i.test(sw.val) ? 2 : 1;
  }
  if (!grade) {
    const gw = widgets.find((w) => w.ny >= 0.70 && /^G(?:rade\s*)?(9(?:-?[12])?|1[0-2])$/i.test(w.val));
    if (gw) grade = `G${gw.val.replace(/^G(?:rade\s*)?/i, "").trim()}`;
  }
  if (!rawName) {
    const guessed = trGuessNameFromFilename(fileName);
    if (guessed) rawName = guessed;
  }

  // 6. Extract Subject I & Subject II Course + Score rows by aligned Y coordinates
  const courseCols = widgets
    .filter((w) => w.ny >= 0.22 && w.ny <= 0.74 && w.nx < 0.36 && w.val && !/nothing\s+follows/i.test(w.val))
    .sort((a, b) => b.y - a.y);
  const scoreCols = widgets
    .filter((w) => w.ny >= 0.22 && w.ny <= 0.74 && w.nx >= 0.35 && w.nx <= 0.48 && w.val !== "");

  const courses = [];
  for (const cw of courseCols) {
    // Find score widget on the same row (within 8pt vertically)
    let best = null;
    let bestDy = 999;
    for (const sw of scoreCols) {
      const dy = Math.abs(sw.y - cw.y);
      if (dy <= 8 && dy < bestDy) {
        best = sw;
        bestDy = dy;
      }
    }
    if (!best) continue;
    const markNum = Number(String(best.val).replace(/%$/, "").trim());
    if (!Number.isFinite(markNum) || markNum < 0 || markNum > 100) continue;
    courses.push({ course: cw.val.replace(/\s+/g, " ").trim(), mark: markNum });
  }

  // 7. Extract Attendance box (right column, top to bottom: Total, Present, Auth, Unauth, Tardy)
  const attWidgets = widgets
    .filter((w) => w.ny >= 0.55 && w.ny <= 0.74 && w.nx >= 0.78 && /^\d+$/.test(w.val))
    .sort((a, b) => b.y - a.y);
  const attendance = attWidgets.length >= 4
    ? {
        total: Number(attWidgets[0].val),
        present: Number(attWidgets[1].val),
        auth: Number(attWidgets[2].val),
        unauth: Number(attWidgets[3].val),
        tardy: attWidgets[4] ? Number(attWidgets[4].val) : 0,
      }
    : null;

  // Match bobae against live roster (even without Student ID)
  const matched = trResolveStudent("", rawName);
  const gNum = trGradeNum(grade);
  if (!courses.length && widgets.length) {
    warnings.push("Form fields were found, but no numeric Subject I/II scores were filled in.");
  }
  if (!matched) {
    warnings.push(rawName ? `Name "${rawName}" didn't auto-match — pick the bobae from the dropdown.` : "Student name is blank in the PDF — pick the bobae from the dropdown.");
  }
  if (!gNum || gNum < 9 || gNum > 12) {
    warnings.push(`Grade "${grade || "blank"}" is outside High School (G9–G12) — adjust if needed.`);
  }

  return {
    fileName,
    rawName,
    sid: matched ? matched.f.Title : "",
    fullName: matched ? matched.f.FullName : "",
    grade: gNum >= 9 && gNum <= 12 ? `G${gNum}` : (grade || ""),
    year: year || (matched && gNum ? trSuggestYear(matched.f.Grade, gNum) : ""),
    sem: sem || 1,
    courses,
    attendance,
    flattened,
    warnings,
  };
}

function trValidateBulkRawRows(rawRows, sourceLabel) {
  const T0 = trSettings();
  const existingMap = new Map();
  for (const it of TR.historyItems) {
    const gNum = trGradeNum(it.f.Grade) ?? Number(it.f.Grade);
    const sem = trSem(it.f.Semester);
    if (it.f.StudentID && gNum && sem && it.f.Course) {
      existingMap.set(`${lc(it.f.StudentID)}|${gNum}|${sem}|${lc(it.f.Course)}`, it);
    }
  }
  const valid = [];
  const errors = [];
  const seenKeys = new Map();

  const pickCol = (obj, patterns) => {
    for (const [k, v] of Object.entries(obj)) {
      const kn = k.toLowerCase().replace(/[^a-z0-9]/g, "");
      if (patterns.some((p) => kn === p)) return v;
    }
    return "";
  };

  rawRows.forEach((raw, idx) => {
    const rowNo = idx + 2;
    const rawId = String(pickCol(raw, ["studentid", "id", "sid"]) || "").trim();
    const rawName = String(pickCol(raw, ["fullname", "studentname", "name", "bobae"]) || "").trim();
    const rawGrade = String(pickCol(raw, ["grade", "gr", "yearlevel"]) || "").trim();
    const rawYear = String(pickCol(raw, ["academicyear", "year", "schoolyear"]) || "").trim();
    const rawCourse = String(pickCol(raw, ["course", "subject", "classname"]) || "").trim();
    const rawCredits = String(pickCol(raw, ["credits", "credit", "creditpoint", "creditpoints"]) || "").trim();
    const rawSem = String(pickCol(raw, ["semester", "sem", "term"]) || "").trim();
    const rawMark = String(pickCol(raw, ["mark", "score", "final", "gradepercent"]) || "").trim();
    const rawS1 = String(pickCol(raw, ["s1", "sem1", "semester1", "fall"]) || "").trim();
    const rawS2 = String(pickCol(raw, ["s2", "sem2", "semester2", "spring"]) || "").trim();

    // Skip completely empty rows OR untouched preloaded Grade 12 template rows (StudentID/FullName only, no course/marks yet)
    if (!rawCourse && !rawMark && !rawS1 && !rawS2) return;

    const st = trResolveStudent(rawId, rawName);
    if (!st) { errors.push(`Row ${rowNo}: student "${rawId || rawName || "(blank)"}" not found in active roster.`); return; }
    const gNum = trGradeNum(rawGrade) ?? Number(rawGrade);
    if (!(gNum >= 9 && gNum <= 12)) { errors.push(`Row ${rowNo}: invalid Grade "${rawGrade}" (must be G9–G12 or 9–12).`); return; }
    if (!rawCourse) { errors.push(`Row ${rowNo}: Course/Subject is blank.`); return; }

    let crNum = null;
    if (rawCredits !== "") {
      const n = Number(rawCredits);
      if (!Number.isFinite(n) || n <= 0) { errors.push(`Row ${rowNo}: invalid Credits "${rawCredits}".`); return; }
      crNum = n;
    }
    const autoCr = trAutoCredit(rawCourse, T0);

    // Support both Wide format (S1 & S2 columns) and Long format (Semester + Mark)
    const entries = [];
    if (rawS1 !== "" || rawS2 !== "") {
      if (rawS1 !== "" && !/^(n\/a|na|-|–)$/i.test(rawS1)) entries.push([1, rawS1]);
      if (rawS2 !== "" && !/^(n\/a|na|-|–)$/i.test(rawS2)) entries.push([2, rawS2]);
    } else {
      const sem = trSem(rawSem);
      if (!sem) { errors.push(`Row ${rowNo}: invalid Semester "${rawSem}" (use S1, S2, Fall, Spring, 1, or 2).`); return; }
      if (rawMark === "" || /^(n\/a|na|-|–)$/i.test(rawMark)) return;
      entries.push([sem, rawMark]);
    }

    for (const [sem, markStr] of entries) {
      const mark = Number(String(markStr).replace(/%$/, ""));
      if (!Number.isFinite(mark) || mark < 0 || mark > 100) {
        errors.push(`Row ${rowNo}: invalid mark "${markStr}" for ${rawCourse} (S${sem}).`);
        continue;
      }
      const key = `${lc(st.f.Title)}|${gNum}|${sem}|${lc(rawCourse)}`;
      const existing = existingMap.get(key) || null;
      const item = {
        sid: st.f.Title,
        fullName: st.f.FullName || "",
        g: gNum,
        year: rawYear || trSuggestYear(st.f.Grade, gNum),
        sem,
        semName: sem === 1 ? "Fall" : "Spring",
        course: rawCourse,
        mark,
        credits: crNum,
        effectiveCredit: crNum ?? autoCr,
        action: existing ? "update" : "create",
        existingId: existing ? existing.id : null,
        source: sourceLabel,
      };
      if (seenKeys.has(key)) {
        // Later row in same file supersedes earlier duplicate
        valid[seenKeys.get(key)] = item;
      } else {
        seenKeys.set(key, valid.length);
        valid.push(item);
      }
    }
  });
  return { valid, errors };
}

function trParseBulkPasteText(text) {
  const lines = String(text || "").split(/\r?\n/).filter((l) => l.trim());
  if (!lines.length) return [];
  const splitLine = (l) => (l.includes("\t") ? l.split("\t") : l.split(",")).map((x) => x.trim());
  const first = splitLine(lines[0]);
  const hasHeader = first.some((c) => /^(studentid|student id|id|fullname|full name|course|subject|grade)$/i.test(c));
  const headers = hasHeader
    ? first
    : (first.length >= 8
        ? ["StudentID", "FullName", "Grade", "AcademicYear", "Semester", "Course", "Mark", "Credits"]
        : first.length === 7
          ? ["StudentID", "FullName", "Grade", "AcademicYear", "Course", "S1", "S2"]
          : ["StudentID", "Grade", "AcademicYear", "Course", "S1", "S2"]);
  const start = hasHeader ? 1 : 0;
  const rows = [];
  for (let i = start; i < lines.length; i++) {
    const cells = splitLine(lines[i]);
    const obj = {};
    headers.forEach((h, j) => { obj[h] = cells[j] ?? ""; });
    rows.push(obj);
  }
  return rows;
}

function renderTrImport(body, main) {
  const parsed = TR.bulkParsed;
  const newCnt = parsed ? parsed.valid.filter((x) => x.action === "create").length : 0;
  const updCnt = parsed ? parsed.valid.filter((x) => x.action === "update").length : 0;
  const errCnt = parsed ? parsed.errors.length : 0;
  const unrecCredit = parsed ? parsed.valid.filter((x) => x.effectiveCredit === null).length : 0;

  const hsRoster = (S.students || [])
    .filter((s) => s.f.Status !== "Withdrawn" && (trGradeNum(s.f.Grade) || 0) >= 9)
    .sort((a, b) => (trGradeNum(b.f.Grade) - trGradeNum(a.f.Grade)) || String(a.f.FullName || "").localeCompare(String(b.f.FullName || "")));
  const pdfDocs = TR.pdfDocs || [];
  const pdfReadyCount = pdfDocs.filter((d) => d.sid && d.courses.length && (trGradeNum(d.grade) || 0) >= 9).length;
  const pdfCourseTotal = pdfDocs.reduce((sum, d) => sum + d.courses.length, 0);

  body.innerHTML = `
    <div class="card no-print">
      <div class="tr-studio-head" style="margin-bottom:10px">
        <div>
          <h3 style="margin:0 0 2px">Bulk Import Past Marks (G9–G11)</h3>
          <p class="small muted" style="margin:0">Upload Report Card PDFs (files or a whole folder), upload an Excel/CSV sheet, or paste from Excel.</p>
        </div>
        <div class="tr-actions-bar">
          <div class="flow-seg">
            <button type="button" data-bmode="pdf" aria-selected="${TR.bulkMode === "pdf"}">Report Card PDFs</button>
            <button type="button" data-bmode="file" aria-selected="${TR.bulkMode === "file"}">Excel / CSV</button>
            <button type="button" data-bmode="paste" aria-selected="${TR.bulkMode === "paste"}">Paste</button>
          </div>
          <select id="trTplGrade" style="width:auto;min-width:86px" title="Grade to preload in Excel template">
            <option value="G12" ${TR.tplGrade === "G12" ? "selected" : ""}>G12</option>
            <option value="G11" ${TR.tplGrade === "G11" ? "selected" : ""}>G11</option>
            <option value="G10" ${TR.tplGrade === "G10" ? "selected" : ""}>G10</option>
            <option value="ALL" ${TR.tplGrade === "ALL" ? "selected" : ""}>All HS</option>
          </select>
          <button type="button" class="btn" id="trDlTemplate">Download Template (.xlsx)</button>
        </div>
      </div>

      ${TR.bulkMode === "pdf" ? `
        <div class="tr-drop" id="trPdfDrop">
          <p style="margin:0 0 6px"><b>Drop pre-2026 Report Card PDFs here</b>, or choose files / a whole folder.</p>
          <p class="small muted" style="margin:0 0 12px">Reads student name, grade, year, semester, marks, and attendance locally in your browser — then maps to WZFS Student IDs.</p>
          <div class="tr-actions-bar" style="justify-content:center">
            <button type="button" class="btn primary" id="trPdfPickBtn">Choose PDF Files</button>
            <button type="button" class="btn" id="trPdfDirBtn">Select Folder of PDFs</button>
          </div>
          <input type="file" id="trPdfIn" accept=".pdf,application/pdf" multiple hidden>
          <input type="file" id="trPdfDirIn" webkitdirectory directory multiple hidden>
          ${TR.pdfBusy ? `<p class="small" style="margin:8px 0 0">Reading PDFs…</p>` : ""}
        </div>

        ${pdfDocs.length ? `
          <div style="margin-top:14px">
            <div class="tr-actions-bar" style="justify-content:space-between;margin-bottom:10px">
              <span class="small muted">Extracted <b>${pdfCourseTotal}</b> subject mark(s) from <b>${pdfDocs.length}</b> PDF(s) · <b>${pdfReadyCount}</b> of ${pdfDocs.length} matched &amp; ready.</span>
              <div class="tr-actions-bar">
                <button type="button" class="btn primary" id="trPdfToPreview" ${pdfReadyCount ? "" : "disabled"}>Load into Import Preview (${pdfReadyCount} PDF${pdfReadyCount === 1 ? "" : "s"})</button>
                <button type="button" class="btn" id="trPdfDlXlsx" ${pdfCourseTotal ? "" : "disabled"}>Download Excel (.xlsx)</button>
                <button type="button" class="btn" id="trPdfDlCsv" ${pdfCourseTotal ? "" : "disabled"}>Download CSV (.csv)</button>
                <button type="button" class="btn" id="trPdfClear">Clear</button>
              </div>
            </div>
            <div class="table-wrap" style="max-height:420px;overflow-y:auto">
              <table>
                <thead>
                  <tr>
                    <th>PDF File</th>
                    <th>Matched Bobae (Student ID)</th>
                    <th style="width:86px">Grade</th>
                    <th style="width:110px">Year</th>
                    <th style="width:94px">Sem</th>
                    <th>Extracted Marks &amp; Attendance</th>
                  </tr>
                </thead>
                <tbody>
                  ${pdfDocs.map((d, i) => `
                    <tr>
                      <td class="small">
                        <div style="font-weight:600">${esc(d.fileName)}</div>
                        ${d.rawName ? `<div class="muted">PDF name: ${esc(d.rawName)}</div>` : `<div class="muted">Name blank in PDF</div>`}
                        ${d.warnings.length ? `<div class="tr-status-warn" style="margin-top:3px">${esc(d.warnings[0])}</div>` : ""}
                      </td>
                      <td class="small">
                        <select data-pdf-sid="${i}" style="min-width:190px">
                          <option value="">— Select bobae —</option>
                          ${hsRoster.map((s) => `<option value="${esc(s.f.Title)}" ${d.sid === s.f.Title ? "selected" : ""}>${esc(s.f.FullName)} (${esc(s.f.Grade)} · ${esc(s.f.Title)})</option>`).join("")}
                        </select>
                      </td>
                      <td>
                        <select data-pdf-grade="${i}" style="width:76px">
                          ${["", "G9", "G10", "G11", "G12"].map((g) => `<option value="${g}" ${d.grade === g ? "selected" : ""}>${g || "—"}</option>`).join("")}
                        </select>
                      </td>
                      <td><input data-pdf-year="${i}" value="${esc(d.year)}" placeholder="2024-25" style="width:98px"></td>
                      <td>
                        <select data-pdf-sem="${i}" style="width:86px">
                          <option value="1" ${d.sem === 1 ? "selected" : ""}>Fall (S1)</option>
                          <option value="2" ${d.sem === 2 ? "selected" : ""}>Spring (S2)</option>
                        </select>
                      </td>
                      <td class="small">
                        ${d.courses.length
                          ? `<div><b>${d.courses.length} subjects:</b> ${d.courses.map((c) => `${esc(c.course)} <b>${c.mark}</b>`).join(" · ")}</div>`
                          : `<div style="display:flex;flex-wrap:wrap;align-items:center;gap:6px">
                              <span class="tr-status-warn">${d.flattened ? "Flattened / scanned PDF" : "0 marks extracted"}</span>
                              <button type="button" class="btn" style="padding:3px 9px;font-size:12px" data-pdf-paste="${i}">
                                ${d.sid ? `Copy &amp; Paste into ${esc(d.fullName || d.sid)} (${esc(d.grade || "G9")}) →` : "Copy &amp; Paste manually →"}
                              </button>
                            </div>`}
                        ${d.attendance ? `<div class="muted" style="margin-top:2px">Attendance: ${d.attendance.present}/${d.attendance.total} present · ${d.attendance.auth} auth · ${d.attendance.unauth} absent (auto-saved on import)</div>` : ""}
                      </td>
                    </tr>
                  `).join("")}
                </tbody>
              </table>
            </div>
          </div>
        ` : ""}
      ` : TR.bulkMode === "file" ? `
        <div class="tr-drop" id="trDrop">
          <p style="margin:0 0 8px"><b>Drop an .xlsx or .csv file here</b>, or choose from your computer.</p>
          <p class="small muted" style="margin:0 0 12px">Supports either <code>StudentID, FullName, Grade, AcademicYear, Semester, Course, Mark, Credits</code> or wide <code>StudentID, FullName, Grade, AcademicYear, Course, S1, S2, Credits</code>. Preloaded blank G12 template rows are automatically skipped.</p>
          <input type="file" id="trFileIn" accept=".xlsx,.xls,.csv" style="max-width:300px">
          ${TR.bulkFileName ? `<p class="small" style="margin:8px 0 0">Loaded: <b>${esc(TR.bulkFileName)}</b></p>` : ""}
        </div>` : `
        <div class="tr-paste-box" style="margin-top:0">
          <p class="small" style="margin:0 0 6px"><b>Paste rows copied from Excel</b> (include the header row, or use <code>StudentID [Tab] Grade [Tab] AcademicYear [Tab] Course [Tab] S1 [Tab] S2</code> — Full Name works too if there is no Student ID).</p>
          <textarea id="trBulkPasteArea" placeholder="StudentID\tFullName\tGrade\tAcademicYear\tCourse\tS1\tS2\tCredits&#10;WZFS270101\tAlex Kim\tG10\t2024-25\tIGCSE Mathematics\t89\t92\t&#10;WZFS270101\tAlex Kim\tG10\t2024-25\tArt\t91\t93\t1">${esc(TR.bulkPaste)}</textarea>
          <div class="tr-actions-bar" style="margin-top:8px">
            <button type="button" class="btn primary" id="trParseBulkPaste">Validate pasted rows</button>
            <button type="button" class="btn" id="trClearBulk">Clear</button>
          </div>
        </div>`}
    </div>

    ${parsed ? `
      <div class="card no-print">
        <h3 style="margin-top:0">Validation Preview</h3>
        <div class="tr-kpi-grid" style="margin-bottom:12px">
          <div class="tr-kpi"><span class="k">New Rows to Create</span><span class="v c-ok">${newCnt}</span></div>
          <div class="tr-kpi"><span class="k">Existing Rows to Update</span><span class="v">${updCnt}</span></div>
          <div class="tr-kpi"><span class="k">Rows with Errors (Skipped)</span><span class="v ${errCnt ? "c-bad" : "c-ok"}">${errCnt}</span></div>
          <div class="tr-kpi"><span class="k">Unmatched Credits</span><span class="v ${unrecCredit ? "c-warn" : "c-ok"}">${unrecCredit}</span></div>
        </div>

        ${errorsListHtml(parsed.errors)}
        ${parsed.attendanceUpdates && parsed.attendanceUpdates.length ? notice("info", `Includes attendance from <b>${parsed.attendanceUpdates.length}</b> report card PDF(s) — Present, Authorized, and Absent days will auto-save into <b>Transcript Info</b> (Fall + Spring summed automatically).`) : ""}
        ${unrecCredit ? notice("warn", `${unrecCredit} row(s) have a course name not in Ryan's Credit Criteria and no explicit Credits column. You can still import them now and add a custom credit rule in Settings or override per student.`) : ""}

        ${parsed.valid.length || (parsed.attendanceUpdates && parsed.attendanceUpdates.length) ? `
          <div class="tr-actions-bar" style="margin:12px 0">
            <button type="button" class="btn primary" id="trCommitImport" ${TR.bulkBusy || !S.lists[L.history] ? "disabled" : ""}>Import ${parsed.valid.length} mark row(s)${parsed.attendanceUpdates?.length ? ` + ${parsed.attendanceUpdates.length} attendance` : ""} to SharePoint</button>
            <button type="button" class="btn" id="trDiscardImport" ${TR.bulkBusy ? "disabled" : ""}>Discard preview</button>
            <span id="trImpStat" class="small muted"></span>
          </div>
          <div id="trImpProgWrap" style="display:none"><div class="tr-progress"><i id="trImpBar" style="width:0%"></i></div></div>
          <div class="table-wrap" style="margin-top:10px; max-height:360px; overflow-y:auto">
            <table>
              <thead><tr><th>Action</th><th>Student</th><th>Gr</th><th>Year</th><th>Sem</th><th>Course</th><th class="tr-num">Mark</th><th class="tr-num">Credit</th></tr></thead>
              <tbody>
                ${parsed.valid.slice(0, 150).map((r) => `<tr>
                  <td class="small ${r.action === "create" ? "tr-status-ok" : "tr-status-warn"}">${r.action === "create" ? "New" : "Update"}</td>
                  <td class="small"><b>${esc(r.fullName)}</b> <span class="muted">${esc(r.sid)}</span></td>
                  <td class="small">G${r.g}</td>
                  <td class="small">${esc(r.year)}</td>
                  <td class="small">S${r.sem}</td>
                  <td class="small">${esc(r.course)}</td>
                  <td class="tr-num">${r.mark}</td>
                  <td class="tr-num">${r.effectiveCredit === null ? `<span class="tr-status-warn">?</span>` : trFormatCredit(r.effectiveCredit)}${r.credits !== null ? " *" : ""}</td>
                </tr>`).join("")}
                ${parsed.valid.length > 150 ? `<tr><td colspan="8" class="small muted">Showing first 150 of ${parsed.valid.length} validated rows…</td></tr>` : ""}
              </tbody>
            </table>
          </div>` : `<p class="muted">No valid rows to import yet.</p>`}
      </div>` : ""}`;

  $$("[data-bmode]", body).forEach((b) => {
    b.onclick = () => { TR.bulkMode = b.dataset.bmode; renderTrImport(body, main); };
  });

  const tplSel = $("#trTplGrade", body);
  if (tplSel) tplSel.onchange = (e) => { TR.tplGrade = e.target.value; };

  $("#trDlTemplate", body).onclick = async () => {
    try {
      await loadXlsx();
      const targetG = TR.tplGrade || "G12";
      const wantNum = targetG === "ALL" ? null : trGradeNum(targetG);
      const rosterList = (S.students || [])
        .filter((s) => {
          if (s.f.Status === "Withdrawn") return false;
          const gn = trGradeNum(s.f.Grade) || 0;
          return wantNum ? gn === wantNum : gn >= 9 && gn <= 12;
        })
        .sort((a, b) => (trGradeNum(b.f.Grade) - trGradeNum(a.f.Grade)) || String(a.f.FullName || "").localeCompare(String(b.f.FullName || "")));
      const wb = XLSX.utils.book_new();
      const pastRows = [
        ["StudentID", "FullName", "Grade", "AcademicYear", "Course", "S1", "S2", "Credits"],
        ...rosterList.map((s) => [s.f.Title || "", s.f.FullName || "", "", "", "", "", "", ""]),
      ];
      const sheet1 = XLSX.utils.aoa_to_sheet(pastRows);
      sheet1["!cols"] = [{ wch: 15 }, { wch: 24 }, { wch: 8 }, { wch: 14 }, { wch: 28 }, { wch: 8 }, { wch: 8 }, { wch: 10 }];
      XLSX.utils.book_append_sheet(wb, sheet1, "PastMarks");

      if (rosterList.length) {
        const rosterRows = rosterList.map((s) => {
          const curG = s.f.Grade || "G12";
          return {
            StudentID: s.f.Title || "",
            FullName: s.f.FullName || "",
            CurrentGrade: curG,
            CalledName: s.f.CalledName || "",
            DOB: s.f.DOB || "",
            G9_Year: trSuggestYear(curG, 9),
            G10_Year: trSuggestYear(curG, 10),
            G11_Year: trSuggestYear(curG, 11),
          };
        });
        const wsRoster = XLSX.utils.json_to_sheet(rosterRows);
        wsRoster["!cols"] = [{ wch: 15 }, { wch: 24 }, { wch: 12 }, { wch: 16 }, { wch: 13 }, { wch: 10 }, { wch: 10 }, { wch: 10 }];
        XLSX.utils.book_append_sheet(wb, wsRoster, `${targetG === "ALL" ? "HS" : targetG} Roster`);
      }

      const refRows = [
        { Subject_Category: "A Level subjects", Default_Credit: 2, Notes: "e.g. A Level Physics, A2 Mathematics" },
        { Subject_Category: "AS subjects", Default_Credit: 2, Notes: "e.g. AS Chemistry, AS Economics" },
        { Subject_Category: "IGCSE subjects", Default_Credit: 1, Notes: "e.g. IGCSE ICT, IGCSE Mathematics" },
        { Subject_Category: "Academic English", Default_Credit: 1, Notes: "" },
        { Subject_Category: "AS Global Perspectives", Default_Credit: 1, Notes: "1 credit (exception to AS = 2)" },
        { Subject_Category: "Chinese (4–5 classes/week)", Default_Credit: 1, Notes: "Chinese / HSK levels" },
        { Subject_Category: "PE", Default_Credit: 0.5, Notes: "Physical Education" },
        { Subject_Category: "Electives", Default_Credit: 0.25, Notes: "e.g. Elective (Photography)" },
        { Subject_Category: "PSME / PSHE / Wellbeing", Default_Credit: 0.25, Notes: "" },
        { Subject_Category: "Careers", Default_Credit: 0.25, Notes: "" },
        { Subject_Category: "Art and Music", Default_Credit: 0.25, Notes: "Leave Credits blank for 0.25, or enter 1 if major subject" },
      ];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(refRows), "Credit Criteria");
      const tag = targetG === "ALL" ? "HS" : targetG;
      download(wb, `WZFS_Transcript_Template_${tag}.xlsx`);
      flash("ok", rosterList.length ? `Downloaded ${tag} template with ${rosterList.length} bobaes preloaded.` : "Template downloaded.");
    } catch (e) {
      flash("error", e.message || "Couldn't generate template.");
    }
  };

  if (TR.bulkMode === "pdf") {
    const handlePdfs = async (fileList) => {
      const files = [...(fileList || [])].filter((f) => /\.pdf$/i.test(f.name) || f.type === "application/pdf");
      if (!files.length) return flash("warn", "No PDF files found in that selection.");
      TR.pdfBusy = true;
      renderTrImport(body, main);
      try {
        const extracted = [];
        for (const f of files) {
          const buf = await f.arrayBuffer();
          extracted.push(await trExtractReportCardPdf(buf, f.name));
        }
        TR.pdfDocs = [...(TR.pdfDocs || []), ...extracted];
        TR.pdfBusy = false;
        const totalMarks = extracted.reduce((s, d) => s + d.courses.length, 0);
        flash("ok", `Extracted ${totalMarks} mark(s) from ${extracted.length} report card PDF(s).`);
        renderTrImport(body, main);
      } catch (e) {
        TR.pdfBusy = false;
        flash("error", e.message || "Could not read PDF file(s).");
        renderTrImport(body, main);
      }
    };
    const pIn = $("#trPdfIn", body);
    const pDirIn = $("#trPdfDirIn", body);
    const pDrop = $("#trPdfDrop", body);
    $("#trPdfPickBtn", body).onclick = () => pIn.click();
    $("#trPdfDirBtn", body).onclick = () => pDirIn.click();
    pIn.onchange = (e) => { handlePdfs(e.target.files); e.target.value = ""; };
    pDirIn.onchange = (e) => { handlePdfs(e.target.files); e.target.value = ""; };
    pDrop.ondragover = (e) => { e.preventDefault(); pDrop.classList.add("over"); };
    pDrop.ondragleave = () => pDrop.classList.remove("over");
    pDrop.ondrop = (e) => { e.preventDefault(); pDrop.classList.remove("over"); handlePdfs(e.dataTransfer.files); };

    $$("[data-pdf-sid]", body).forEach((sel) => {
      sel.onchange = () => {
        const d = TR.pdfDocs[Number(sel.dataset.pdfSid)];
        if (!d) return;
        d.sid = sel.value;
        const st = S.students.find((s) => s.f.Title === sel.value);
        d.fullName = st ? st.f.FullName : "";
        if (st && d.grade && !d.year) d.year = trSuggestYear(st.f.Grade, trGradeNum(d.grade));
        d.warnings = d.warnings.filter((w) => !w.includes("dropdown"));
        renderTrImport(body, main);
      };
    });
    $$("[data-pdf-grade]", body).forEach((sel) => {
      sel.onchange = () => {
        const d = TR.pdfDocs[Number(sel.dataset.pdfGrade)];
        if (!d) return;
        d.grade = sel.value;
        const st = d.sid ? S.students.find((s) => s.f.Title === d.sid) : null;
        if (st && d.grade && !d.year) d.year = trSuggestYear(st.f.Grade, trGradeNum(d.grade));
        renderTrImport(body, main);
      };
    });
    $$("[data-pdf-year]", body).forEach((inp) => {
      inp.onchange = () => {
        const d = TR.pdfDocs[Number(inp.dataset.pdfYear)];
        if (d) d.year = trNormAcademicYear(inp.value);
      };
    });
    $$("[data-pdf-sem]", body).forEach((sel) => {
      sel.onchange = () => {
        const d = TR.pdfDocs[Number(sel.dataset.pdfSem)];
        if (d) d.sem = Number(sel.value) === 2 ? 2 : 1;
      };
    });

    const pdfToFlatRows = (includeAutoCredits) => {
      const T0 = trSettings();
      const rows = [];
      for (const d of TR.pdfDocs || []) {
        for (const c of d.courses) {
          const autoCr = includeAutoCredits ? trAutoCredit(c.course, T0) : null;
          rows.push({
            StudentID: d.sid || "",
            FullName: d.fullName || d.rawName || "",
            Grade: d.grade || "",
            AcademicYear: d.year || "",
            Semester: d.sem === 2 ? "Spring" : "Fall",
            Course: c.course,
            Mark: c.mark,
            Credits: autoCr !== null ? autoCr : "",
          });
        }
      }
      return rows;
    };

    $$("[data-pdf-paste]", body).forEach((btn) => {
      btn.onclick = () => {
        const d = TR.pdfDocs[Number(btn.dataset.pdfPaste)];
        if (!d) return;
        if (d.sid) {
          const st = S.students.find((s) => s.f.Title === d.sid);
          if (st && st.f.Grade) TR.grade = st.f.Grade;
          TR.studentId = d.sid;
          const gNum = trGradeNum(d.grade);
          TR.editGrade = gNum >= 9 && gNum <= 12 ? gNum : 9;
          TR.editKey = "";
          TR.editDirty = false;
          TR.pasteOpen = true;
          TR.subTab = "student";
          viewTranscriptStudio(main);
          flash("info", `Copy marks from "${d.fileName}" and paste them below for ${d.fullName || d.sid} (Grade ${TR.editGrade}).`);
        } else {
          TR.bulkMode = "paste";
          renderTrImport(body, main);
          flash("info", `Select the bobae in Report Card PDFs to jump straight to their section, or paste marks here for "${d.fileName}".`);
        }
      };
    });

    const btnPrev = $("#trPdfToPreview", body);
    if (btnPrev) btnPrev.onclick = () => {
      const raw = pdfToFlatRows(false).filter((r) => r.StudentID || r.FullName);
      const parsedPdf = trValidateBulkRawRows(raw, "Report Card PDF");
      const attUpdates = [];
      for (const d of TR.pdfDocs || []) {
        const gNum = trGradeNum(d.grade);
        if (d.sid && d.attendance && gNum >= 9 && gNum <= 12) {
          attUpdates.push({
            sid: d.sid,
            fullName: d.fullName || d.rawName || "",
            g: gNum,
            sem: d.sem === 2 ? 2 : 1,
            att: d.attendance,
          });
        }
      }
      parsedPdf.attendanceUpdates = attUpdates;
      TR.bulkParsed = parsedPdf;
      renderTrImport(body, main);
    };
    const btnXlsx = $("#trPdfDlXlsx", body);
    if (btnXlsx) btnXlsx.onclick = async () => {
      try {
        await loadXlsx();
        const rows = pdfToFlatRows(true);
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.json_to_sheet(rows);
        ws["!cols"] = [{ wch: 15 }, { wch: 24 }, { wch: 8 }, { wch: 12 }, { wch: 10 }, { wch: 30 }, { wch: 8 }, { wch: 9 }];
        XLSX.utils.book_append_sheet(wb, ws, "PastMarks");
        const attRows = (TR.pdfDocs || []).filter((d) => d.attendance).map((d) => ({
          StudentID: d.sid || "",
          FullName: d.fullName || d.rawName || "",
          Grade: d.grade || "",
          AcademicYear: d.year || "",
          Semester: d.sem === 2 ? "Spring" : "Fall",
          TotalDays: d.attendance.total,
          DaysPresent: d.attendance.present,
          AuthorizedAbsences: d.attendance.auth,
          UnauthorizedAbsences: d.attendance.unauth,
          DaysTardy: d.attendance.tardy,
        }));
        if (attRows.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(attRows), "Attendance");
        download(wb, `WZFS_Extracted_Report_Cards_${new Date().toISOString().slice(0, 10)}.xlsx`);
        flash("ok", `Downloaded Excel with ${rows.length} extracted mark(s).`);
      } catch (e) {
        flash("error", e.message || "Couldn't export Excel.");
      }
    };
    const btnCsv = $("#trPdfDlCsv", body);
    if (btnCsv) btnCsv.onclick = () => {
      const rows = pdfToFlatRows(true);
      const hdr = ["StudentID", "FullName", "Grade", "AcademicYear", "Semester", "Course", "Mark", "Credits"];
      const csvEsc = (v) => {
        const s = String(v ?? "");
        return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
      };
      const csv = "\uFEFF" + [hdr.join(","), ...rows.map((r) => hdr.map((k) => csvEsc(r[k])).join(","))].join("\r\n");
      const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = `WZFS_Extracted_Report_Cards_${new Date().toISOString().slice(0, 10)}.csv`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 1500);
      flash("ok", `Downloaded CSV with ${rows.length} extracted mark(s).`);
    };
    const btnClr = $("#trPdfClear", body);
    if (btnClr) btnClr.onclick = () => { TR.pdfDocs = []; TR.bulkParsed = null; renderTrImport(body, main); };
  } else if (TR.bulkMode === "file") {
    const handleFile = async (file) => {
      if (!file) return;
      try {
        const wb = await readSheet(file);
        const raw = rowsOf(wb, /past|mark|hist|transcript/i);
        TR.bulkFileName = file.name;
        TR.bulkParsed = trValidateBulkRawRows(raw, "Excel");
        renderTrImport(body, main);
      } catch (e) {
        flash("error", e.message || "Couldn't read spreadsheet.");
      }
    };
    const fIn = $("#trFileIn", body);
    const drop = $("#trDrop", body);
    fIn.onchange = (e) => handleFile(e.target.files[0]);
    drop.ondragover = (e) => { e.preventDefault(); drop.classList.add("over"); };
    drop.ondragleave = () => drop.classList.remove("over");
    drop.ondrop = (e) => { e.preventDefault(); drop.classList.remove("over"); handleFile(e.dataTransfer.files[0]); };
  } else {
    $("#trBulkPasteArea", body).oninput = (e) => { TR.bulkPaste = e.target.value; };
    $("#trParseBulkPaste", body).onclick = () => {
      const raw = trParseBulkPasteText(TR.bulkPaste);
      TR.bulkParsed = trValidateBulkRawRows(raw, "Paste");
      renderTrImport(body, main);
    };
    $("#trClearBulk", body).onclick = () => { TR.bulkPaste = ""; TR.bulkParsed = null; renderTrImport(body, main); };
  }

  if (parsed && (parsed.valid.length || (parsed.attendanceUpdates && parsed.attendanceUpdates.length))) {
    $("#trDiscardImport", body).onclick = () => { TR.bulkParsed = null; TR.bulkFileName = ""; renderTrImport(body, main); };
    $("#trCommitImport", body).onclick = async () => {
      if (!S.lists[L.history]) return flash("error", "Transcript History list doesn't exist yet.");
      const rows = parsed.valid || [];
      const attUpdates = parsed.attendanceUpdates || [];
      TR.bulkBusy = true;
      const btn = $("#trCommitImport", body);
      const stat = $("#trImpStat", body);
      const progWrap = $("#trImpProgWrap", body);
      const bar = $("#trImpBar", body);
      btn.disabled = true;
      progWrap.style.display = "block";
      try {
        let done = 0;
        let failed = 0;
        const CHUNK = 20;
        for (let i = 0; i < rows.length; i += CHUNK) {
          const slice = rows.slice(i, i + CHUNK);
          const reqs = slice.map((r) => {
            const fields = {
              Title: `${r.sid} · G${r.g} · S${r.sem} · ${r.course}`,
              StudentID: r.sid,
              FullName: r.fullName,
              Grade: `G${r.g}`,
              AcademicYear: r.year,
              Semester: r.semName,
              Course: r.course,
              Mark: r.mark,
              Source: r.source,
            };
            if (r.credits !== null) fields.Credits = r.credits;
            if (r.action === "update" && r.existingId) {
              return { method: "PATCH", url: `${itemsUrl(L.history)}/${r.existingId}/fields`, body: fields };
            }
            return { method: "POST", url: itemsUrl(L.history), body: { fields } };
          });
          const res = await batch(reqs);
          failed += batchFailures(res).length;
          done += slice.length;
          const pct = Math.round((done / Math.max(1, rows.length)) * 100);
          bar.style.width = `${pct}%`;
          stat.textContent = `Saved ${done} of ${rows.length} mark rows…`;
        }

        // Auto-save Attendance pulled from Report Card PDFs into Transcript Info
        let attSaved = 0;
        let attFailed = 0;
        if (attUpdates.length && S.lists[L.transcriptInfo]) {
          stat.textContent = "Saving attendance to Transcript Info…";
          const bySid = new Map();
          for (const u of attUpdates) {
            if (!bySid.has(u.sid)) bySid.set(u.sid, []);
            bySid.get(u.sid).push(u);
          }
          const attReqs = [];
          for (const [sid, list] of bySid.entries()) {
            const existingItem = TR.infoBySid.get(sid);
            const info = trParseInfo(existingItem);
            let mergedAtt = { ...info.att };
            for (const u of list) {
              mergedAtt = trMergePdfAttendance(mergedAtt, u.g, u.sem, u.att);
            }
            const st = S.students.find((s) => s.f.Title === sid);
            const fields = {
              Title: sid,
              StudentID: sid,
              FullName: (st && st.f.FullName) || list[0].fullName || "",
              Attendance: trSerializeInfoPayload(mergedAtt, info.overrides, info.cbBasis, info.cbNote),
            };
            if (existingItem && existingItem.id) {
              attReqs.push({ method: "PATCH", url: `${itemsUrl(L.transcriptInfo)}/${existingItem.id}/fields`, body: fields });
            } else {
              attReqs.push({ method: "POST", url: itemsUrl(L.transcriptInfo), body: { fields } });
            }
          }
          for (let i = 0; i < attReqs.length; i += CHUNK) {
            const slice = attReqs.slice(i, i + CHUNK);
            const res = await batch(slice);
            const bad = batchFailures(res).length;
            attFailed += bad;
            attSaved += slice.length - bad;
          }
          const infoItems = await readList(L.transcriptInfo);
          TR.infoBySid = new Map();
          for (const it of infoItems) {
            if (it.f.StudentID === TR_CONFIG_ID || it.f.Title === TR_CONFIG_ID) TR.configItem = it;
            else if (it.f.StudentID || it.f.Title) TR.infoBySid.set(it.f.StudentID || it.f.Title, it);
          }
        }

        TR.historyItems = await readList(L.history);
        TR.editKey = "";
        TR.bulkBusy = false;
        TR.bulkParsed = null;
        TR.bulkFileName = "";
        TR.bulkPaste = "";
        const attMsg = attSaved ? ` and attendance for ${attSaved} bobae(s)` : "";
        if (failed || attFailed) flash("warn", `Imported ${rows.length - failed} mark row(s)${attMsg} (${failed + attFailed} failed). Check Readiness to verify.`);
        else flash("ok", `Successfully imported ${rows.length} mark row(s)${attMsg} into SharePoint.`);
        renderTrImport(body, main);
      } catch (e) {
        TR.bulkBusy = false;
        flash("error", e.message || "Bulk import failed.");
        renderTrImport(body, main);
      }
    };
  }
}

function errorsListHtml(errors) {
  if (!errors || !errors.length) return "";
  return notice("error", `<b>${errors.length} row(s) skipped due to validation issues:</b><ul class="small" style="margin:6px 0 0; padding-left:18px">${errors.slice(0, 12).map((e) => `<li>${esc(e)}</li>`).join("")}${errors.length > 12 ? `<li>…and ${errors.length - 12} more</li>` : ""}</ul>`);
}

// ── Sub-tab 4: Transcript Settings (Signatory, GPA Scale, Credit Rules) ──
function renderTrSettings(body, main) {
  const T0 = trSettings();
  const working = {
    registrar: { ...T0.registrar },
    gpaMode: T0.gpaMode,
    scale: T0.scale.map((r) => [...r]),
    customCredits: T0.customCredits.map((r) => ({ ...r })),
    cambridgeBasis: T0.cambridgeBasis,
    cambridgeNotes: { ...T0.cambridgeNotes },
  };

  const paint = () => {
    body.innerHTML = `
      <div class="card no-print">
        <h3 style="margin-top:0">1 · Official Signatory</h3>
        <p class="small muted">Printed at the bottom right of every official A4 transcript and included in Excel exports. Saved in SharePoint so the whole Transcripts team shares it.</p>
        <div class="row">
          <label style="max-width:240px"><span>Registrar / Signatory name</span><input id="tsRegName" value="${esc(working.registrar.name)}"></label>
          <label style="max-width:220px"><span>Title</span><input id="tsRegTitle" value="${esc(working.registrar.title)}"></label>
          <label style="max-width:260px"><span>Signature image path</span><input id="tsRegSig" value="${esc(working.registrar.sig)}" placeholder="cert/sig-registrar.png"></label>
        </div>
        <label class="small" style="display:inline-flex; align-items:center; gap:8px; margin-top:8px; flex-direction:row">
          <input type="checkbox" id="tsShowSig" ${working.registrar.showSig ? "checked" : ""} style="width:auto"> Show signature image above signatory name
        </label>
      </div>

      <div class="card no-print">
        <h3 style="margin-top:0">2 · GPA Calculation & Grading Scale Conversion</h3>
        <div class="row" style="margin-bottom:12px">
          <label style="max-width:360px"><span>GPA Formula</span>
            <select id="tsGpaMode">
              <option value="linear" ${working.gpaMode === "linear" ? "selected" : ""}>Linear 4.0 Scale (Year Average × 4 ÷ 100 — current WZFS default)</option>
              <option value="banded" ${working.gpaMode === "banded" ? "selected" : ""}>Banded 4.0 Scale (uses the 4.0 GPA column in the table below)</option>
            </select>
          </label>
        </div>
        <div class="table-wrap">
          <table class="tr-editor-grid">
            <thead>
              <tr>
                <th>Score Range</th>
                <th>IGCSE Equivalent</th>
                <th>A Level Equivalent</th>
                <th>Comment</th>
                <th class="tr-num">Banded 4.0 GPA</th>
                <th style="width:40px"></th>
              </tr>
            </thead>
            <tbody>
              ${working.scale.map((r, i) => `
                <tr>
                  <td><input type="text" data-sc="${i}:0" value="${esc(r[0])}" style="width:110px"></td>
                  <td><input type="text" data-sc="${i}:1" value="${esc(r[1])}" style="width:80px"></td>
                  <td><input type="text" data-sc="${i}:2" value="${esc(r[2])}" style="width:80px"></td>
                  <td><input type="text" data-sc="${i}:3" value="${esc(r[3])}" style="min-width:160px"></td>
                  <td class="tr-num"><input type="number" step="0.1" min="0" max="4" class="tr-mark-in" data-sc="${i}:4" value="${esc(r[4])}"></td>
                  <td><button type="button" class="btn" data-sc-del="${i}" style="padding:4px 8px">×</button></td>
                </tr>`).join("")}
            </tbody>
          </table>
        </div>
        <p style="margin:10px 0 0"><button type="button" class="btn" id="tsAddBand">+ Add scale band</button></p>
      </div>

      <div class="card no-print">
        <h3 style="margin-top:0">3 · Credit Point Criteria (Ryan Park's Table + Custom Rules)</h3>
        <div class="tr-split">
          <div>
            <p class="small muted" style="margin:0 0 8px"><b>Built-in Criteria for Credit Point</b> (applied automatically when no override is set):</p>
            <div class="table-wrap">
              <table>
                <thead><tr><th>Subject Category</th><th class="tr-num">Credit Point</th></tr></thead>
                <tbody>
                  <tr><td>A Level / A2 subjects</td><td class="tr-num"><b>2</b></td></tr>
                  <tr><td>AS subjects</td><td class="tr-num"><b>2</b></td></tr>
                  <tr><td>AS Global Perspectives</td><td class="tr-num"><b>1</b></td></tr>
                  <tr><td>IGCSE subjects</td><td class="tr-num"><b>1</b></td></tr>
                  <tr><td>Academic English</td><td class="tr-num"><b>1</b></td></tr>
                  <tr><td>Chinese (4–5 classes/week)</td><td class="tr-num"><b>1</b></td></tr>
                  <tr><td>PE (Physical Education)</td><td class="tr-num"><b>0.5</b></td></tr>
                  <tr><td>Electives</td><td class="tr-num"><b>0.25</b></td></tr>
                  <tr><td>PSME / PSHE / Wellbeing</td><td class="tr-num"><b>0.25</b></td></tr>
                  <tr><td>Careers</td><td class="tr-num"><b>0.25</b></td></tr>
                  <tr><td>Art and Music <span class="muted">(1 if Major via override)</span></td><td class="tr-num"><b>0.25</b></td></tr>
                </tbody>
              </table>
            </div>
          </div>

          <div>
            <p class="small muted" style="margin:0 0 8px"><b>Custom Subject Rules</b> (checked first — add special courses like transfer credits or AP/IB classes):</p>
            <div class="table-wrap">
              <table class="tr-editor-grid">
                <thead><tr><th>Course name or keyword</th><th class="tr-num">Credit</th><th style="width:40px"></th></tr></thead>
                <tbody>
                  ${working.customCredits.length ? working.customCredits.map((r, i) => `
                    <tr>
                      <td><input type="text" data-cc-m="${i}" value="${esc(r.match)}" placeholder="e.g. AP Calculus"></td>
                      <td class="tr-num"><input type="number" step="0.05" min="0.05" max="10" class="tr-mark-in" data-cc-v="${i}" value="${esc(r.credit)}"></td>
                      <td><button type="button" class="btn" data-cc-del="${i}" style="padding:4px 8px">×</button></td>
                    </tr>`).join("") : `<tr><td colspan="3" class="small muted">No custom credit rules added yet.</td></tr>`}
                </tbody>
              </table>
            </div>
            <p style="margin:10px 0 0"><button type="button" class="btn" id="tsAddRule">+ Add custom rule</button></p>
          </div>
        </div>

        <p class="small muted" style="margin:12px 0 0">Edit the default wording below once finalized, or override per bobae in <b>Student &amp; Past Marks</b>.</p>
      </div>

      <div class="card no-print">
        <h3 style="margin-top:0">4 · Cambridge Marks Basis Footnote (IGCSE / AS / A-Level)</h3>
        <p class="small muted">Printed cleanly beneath Section 4 (Grading Scale Conversion) so universities and families know whether IGCSE, AS, and A-Level grades are purely school-based marks or include official Cambridge examination results.</p>
        <div class="row" style="margin-bottom:10px">
          <label style="max-width:380px"><span>Default basis for all transcripts</span>
            <select id="tsCbBasis">
              <option value="school" ${working.cambridgeBasis === "school" ? "selected" : ""}>School-based internal marks only (default)</option>
              <option value="cambridge" ${working.cambridgeBasis === "cambridge" ? "selected" : ""}>Includes official Cambridge exam results</option>
              <option value="none" ${working.cambridgeBasis === "none" ? "selected" : ""}>Do not print a footnote by default</option>
            </select>
          </label>
        </div>
        <div class="tr-split">
          <label><span>Footnote wording — School-based internal marks only</span>
            <textarea id="tsCbSchool" rows="3" maxlength="400">${esc(working.cambridgeNotes.school)}</textarea>
          </label>
          <label><span>Footnote wording — Includes official Cambridge exam results</span>
            <textarea id="tsCbCambridge" rows="3" maxlength="400">${esc(working.cambridgeNotes.cambridge)}</textarea>
          </label>
        </div>

        <div class="tr-actions-bar" style="margin-top:16px; padding-top:12px; border-top:1px solid var(--border)">
          <button type="button" class="btn primary" id="tsSave" ${!S.lists[L.transcriptInfo] ? "disabled" : ""}>Save Transcript Settings</button>
          <button type="button" class="btn" id="tsReset">${TR.resetArmed ? "Click again to confirm reset" : "Reset to school defaults"}</button>
        </div>
      </div>`;

    $("#tsRegName", body).oninput = (e) => { working.registrar.name = e.target.value; };
    $("#tsRegTitle", body).oninput = (e) => { working.registrar.title = e.target.value; };
    $("#tsRegSig", body).oninput = (e) => { working.registrar.sig = e.target.value; };
    $("#tsShowSig", body).onchange = (e) => { working.registrar.showSig = e.target.checked; };
    $("#tsGpaMode", body).onchange = (e) => { working.gpaMode = e.target.value; };
    $("#tsCbBasis", body).onchange = (e) => { working.cambridgeBasis = e.target.value; };
    $("#tsCbSchool", body).oninput = (e) => { working.cambridgeNotes.school = e.target.value; };
    $("#tsCbCambridge", body).oninput = (e) => { working.cambridgeNotes.cambridge = e.target.value; };

    $$("[data-sc]", body).forEach((el) => {
      el.oninput = () => {
        const [i, j] = el.dataset.sc.split(":").map(Number);
        working.scale[i][j] = el.value;
      };
    });
    $$("[data-sc-del]", body).forEach((el) => {
      el.onclick = () => { working.scale.splice(Number(el.dataset.scDel), 1); paint(); };
    });
    $("#tsAddBand", body).onclick = () => { working.scale.push(["", "", "", "", ""]); paint(); };

    $$("[data-cc-m]", body).forEach((el) => {
      el.oninput = () => { working.customCredits[Number(el.dataset.ccM)].match = el.value; };
    });
    $$("[data-cc-v]", body).forEach((el) => {
      el.oninput = () => { working.customCredits[Number(el.dataset.ccV)].credit = el.value; };
    });
    $$("[data-cc-del]", body).forEach((el) => {
      el.onclick = () => { working.customCredits.splice(Number(el.dataset.ccDel), 1); paint(); };
    });
    $("#tsAddRule", body).onclick = () => { working.customCredits.push({ match: "", credit: "1" }); paint(); };

    $("#tsReset", body).onclick = () => {
      if (!TR.resetArmed) {
        TR.resetArmed = true;
        paint();
        return;
      }
      TR.resetArmed = false;
      const d = trDefaults();
      working.registrar = { ...d.registrar };
      working.gpaMode = d.gpaMode;
      working.scale = d.scale.map((r) => [...r]);
      working.customCredits = [];
      working.cambridgeBasis = d.cambridgeBasis;
      working.cambridgeNotes = { ...d.cambridgeNotes };
      flash("warn", "Loaded school defaults into the form — click Save Transcript Settings to apply.");
      paint();
    };

    $("#tsSave", body).onclick = async () => {
      const btn = $("#tsSave", body);
      const cleanCustom = working.customCredits
        .map((r) => ({ match: String(r.match || "").trim(), credit: Number(r.credit) }))
        .filter((r) => r.match && Number.isFinite(r.credit) && r.credit > 0);
      const cleanScale = working.scale.filter((r) => String(r[0] || "").trim() !== "");
      const payload = {
        registrar: {
          name: String(working.registrar.name || "").trim(),
          title: String(working.registrar.title || "").trim(),
          sig: String(working.registrar.sig || "").trim(),
          showSig: Boolean(working.registrar.showSig),
        },
        gpaMode: working.gpaMode === "banded" ? "banded" : "linear",
        scale: cleanScale,
        customCredits: cleanCustom,
        cambridgeBasis: ["school", "cambridge", "none"].includes(working.cambridgeBasis) ? working.cambridgeBasis : "school",
        cambridgeNotes: {
          school: String(working.cambridgeNotes.school || "").trim(),
          cambridge: String(working.cambridgeNotes.cambridge || "").trim(),
        },
      };
      const fields = {
        Title: TR_CONFIG_ID,
        StudentID: TR_CONFIG_ID,
        FullName: "Transcript Studio Settings",
        Attendance: JSON.stringify(payload),
      };
      btn.disabled = true;
      try {
        if (!S.lists[L.transcriptInfo]) throw new Error("Transcript Info list doesn't exist yet.");
        if (TR.configItem && TR.configItem.id) {
          await graph("PATCH", `${itemsUrl(L.transcriptInfo)}/${TR.configItem.id}/fields`, fields);
          TR.configItem.f = { ...TR.configItem.f, ...fields };
        } else {
          const created = await graph("POST", itemsUrl(L.transcriptInfo), { fields });
          TR.configItem = { id: created.id, f: { ...fields } };
        }
        TR.savedCfg = payload;
        flash("ok", "Transcript settings saved for all Transcripts team members.");
        btn.disabled = false;
      } catch (e) {
        flash("error", e.message || "Couldn't save settings.");
        btn.disabled = false;
      }
    };
  };

  paint();
}

// ── Sub-tab 5: Short Transcript Quick Guide ──────────────────
const TR_GUIDE_TOPICS = [
  {
    id: "pdf_upload",
    label: "Bulk upload PDFs or Excel",
    short: "Upload a folder of old Report Card PDFs or a G12/G11 Excel sheet",
    title: "Upload past marks (PDFs or Excel)",
    steps: [
      "Open <b>Bulk Import</b>.",
      "<b>From old Report Card PDFs:</b> Click <b>Select Folder of PDFs</b> (or drop files). Check the auto-matched bobae, grade, year, and semester, then click <b>Load into Import Preview → Import</b>.",
      "<b>From Excel:</b> Pick <b>G12</b> or <b>G11</b> and click <b>Download Template (.xlsx)</b> (names &amp; IDs are preloaded), fill in marks, and upload it under <b>Excel / CSV</b>.",
    ],
    actions: [
      { label: "Open Bulk Import →", tab: "import", primary: true },
      { label: "Check Readiness →", tab: "readiness" },
    ],
  },
  {
    id: "missing_year",
    label: "1 student's past marks",
    short: "Add or fix G9, G10, or G11 for one student",
    title: "Edit or add past marks for one student",
    steps: [
      "Open <b>Readiness</b>, pick the grade, and click <b>Edit G9</b> (or G10 / G11) on the student's row.",
      "Add courses or click <b>Paste from Excel</b> (<code>Course [Tab] S1 [Tab] S2</code>), then click <b>Save Grade X</b>.",
      "Credits auto-fill from the official criteria. If Art or Music is a major subject, switch it to <b>1 (Major)</b> under <i>Course credits &amp; overrides</i>.",
    ],
    actions: [
      { label: "Open Readiness →", tab: "readiness", primary: true },
      { label: "Open Student & Past Marks →", tab: "student" },
    ],
  },
  {
    id: "print_a4",
    label: "Finish details & print A4",
    short: "Set Gender, Grad date, Attendance & print",
    title: "Finish and print an official A4 transcript",
    steps: [
      "Open <b>Readiness</b> and click <b>Transcript</b> on the student.",
      "Check <b>Gender</b>, <b>Graduation date</b>, <b>Date issued</b>, and <b>Attendance</b>, then click <b>Save details &amp; overrides</b>.",
      "Click <b>Print A4 Transcript</b>, then apply the school seal and WASC stamp.",
    ],
    actions: [
      { label: "Open Student & Past Marks →", tab: "student", primary: true },
      { label: "Open Settings →", tab: "settings" },
    ],
  },
];

function renderTrGuide(body, main) {
  const active = TR_GUIDE_TOPICS.find((t) => t.id === TR.guideTopic) || TR_GUIDE_TOPICS[0];

  body.innerHTML = `
    <div class="card no-print">
      <div class="tr-split">
        <div class="notice ok" style="margin:0">
          <b>Fall 2026 onward → Automatic</b><br>
          Final marks entered by teachers flow into transcripts on their own.
        </div>
        <div class="notice info" style="margin:0">
          <b>Before Fall 2026 (G9–G11) → Upload once</b><br>
          Drop past Report Card PDFs (or an Excel sheet) under <b>Bulk Import</b>.
        </div>
      </div>
    </div>

    <div class="card no-print">
      <h3 style="margin:0 0 10px">Quick Guide</h3>
      <div class="tr-guide-picks" role="group" aria-label="Transcript quick guide">
        ${TR_GUIDE_TOPICS.map((t) => `
          <button type="button" class="tr-guide-pick" data-gt="${t.id}" aria-pressed="${t.id === active.id}">
            <b>${esc(t.label)}</b>
            <span>${esc(t.short)}</span>
          </button>`).join("")}
      </div>

      <div style="padding:14px 16px; border-radius:10px; border:1px solid var(--border); background:var(--surface-2)">
        <h3 style="margin:0 0 8px">${esc(active.title)}</h3>
        <ol class="tr-guide-steps small" style="margin:0">
          ${active.steps.map((s) => `<li>${s}</li>`).join("")}
        </ol>
        <div class="tr-actions-bar" style="margin-top:12px">
          ${active.actions.map((a) => `<button type="button" class="btn ${a.primary ? "primary" : ""}" data-go-tr="${a.tab}">${esc(a.label)}</button>`).join("")}
        </div>
      </div>
    </div>`;

  $$("[data-gt]", body).forEach((btn) => {
    btn.onclick = () => {
      TR.guideTopic = btn.dataset.gt;
      renderTrGuide(body, main);
    };
  });
  $$("[data-go-tr]", body).forEach((btn) => {
    btn.onclick = () => {
      TR.subTab = btn.dataset.goTr;
      viewTranscriptStudio(main);
    };
  });
}

