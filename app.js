"use strict";
// ─────────────────────────────────────────────────────────────
//  WZFS Reporting Portal
//  Static front end. SharePoint lists are the database; Microsoft Graph is the API.
//  Privacy is enforced by SharePoint (item-level permissions), not by this page.
// ─────────────────────────────────────────────────────────────
const C = window.APP_CONFIG;
const L = C.lists;
const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = ["User.Read", "Sites.ReadWrite.All"];
const SETUP_SCOPES = ["User.Read", "Sites.ReadWrite.All", "Sites.Manage.All"];
const SP_SCOPES = [`https://${C.siteHostname}/AllSites.FullControl`];
const redirectUri = location.origin + location.pathname.replace(/index\.html$/, "");

const S = {
  me: "", meName: "", siteId: "", siteUrl: "", lists: {},
  students: [], subjects: [], catalogue: [], settingsItem: null, settings: {},
  marks: {}, midMarks: {}, comments: [], midComments: [], awards: [],
  carry: null, carryFor: "", carryDone: new Set(), carryShown: [],   // carry-over classes from the previous period (My classes)
  tab: "classes", cls: null, back: "classes",
  advGrade: "", advPeriod: "", advMidOpen: "", ptcStudent: "", awGrade: "", awForm: {}, awSel: new Set(), awSearch: "", awAll: false,
  flowTab: "report", flowPeriod: "", flowStep: "",
  loadErr: null,
};

// ── Small helpers ────────────────────────────────────────────
const $ = (sel, root = document) => root.querySelector(sel);
const $$ = (sel, root = document) => [...root.querySelectorAll(sel)];
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const lc = (s) => String(s || "").trim().toLowerCase();
const blank = (v) => v === null || v === undefined || v === "";
const P = () => ({ ...C, ...S.settings });               // config merged with saved Settings
const term = () => ({ Semester: P().semester, AcademicYear: P().academicYear });
const inTerm = (f) => f.Semester === P().semester && f.AcademicYear === P().academicYear;
// Marks and advisor comments also belong to a reporting period (Midterm / Final). Awards don't.
const termP = () => ({ ...term(), Period: P().period });
const inPeriod = (f) => inTerm(f) && (f.Period || "Final") === P().period;
const isMidterm = () => P().period === "Midterm";
const termLabel = () => `${P().semester} ${P().academicYear} · ${P().period}`;
// Where classes can be carried forward from: Final ← Midterm of the same semester;
// Spring Midterm ← Fall Final of the same school year. Fall Midterm starts fresh (new school year).
const sourcePeriod = () => {
  const p = P();
  if (p.period === "Final") return { Semester: p.semester, AcademicYear: p.academicYear, Period: "Midterm" };
  if (p.period === "Midterm" && p.semester === "Spring") return { Semester: "Fall", AcademicYear: p.academicYear, Period: "Final" };
  return null;
};
const marksListName = (g) => L.marksPrefix + g;
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
// SheetJS is large; fetch it only when a screen needs spreadsheets (retries once, for patchy connections).
let xlsxLoading = null;
function loadXlsx() {
  if (window.XLSX) return Promise.resolve();
  const once = () => new Promise((resolve, reject) => {
    const s = document.createElement("script"); s.src = "vendor/xlsx-0.18.5.full.min.js";
    s.onload = resolve; s.onerror = () => { s.remove(); reject(new Error("Couldn't load the spreadsheet tool. Check the connection and try again.")); };
    document.head.appendChild(s);
  });
  return (xlsxLoading = xlsxLoading || once().catch(() => once()).catch((e) => { xlsxLoading = null; throw e; }));
}
// Transcript Studio is only used by Admins / Admin team / Transcripts team; load on demand so teachers get a faster startup.
let trStudioLoading = null;
function loadTranscriptStudio() {
  if (typeof viewTranscriptStudio === "function") return Promise.resolve();
  const once = () => new Promise((resolve, reject) => {
    const s = document.createElement("script"); s.src = "transcript.js";
    s.onload = resolve; s.onerror = () => { s.remove(); reject(new Error("Couldn't load Transcript Studio. Check the connection and try again.")); };
    document.head.appendChild(s);
  });
  return (trStudioLoading = trStudioLoading || once().catch(() => once()).catch((e) => { trStudioLoading = null; throw e; }));
}
// Executive Leadership Pulse Dashboard is only loaded for Leadership, Principal, Division Heads, and Admins.
let execDashLoading = null;
function loadExecutiveDashboard() {
  if (typeof viewExecutiveDashboard === "function") return Promise.resolve();
  const once = () => new Promise((resolve, reject) => {
    const s = document.createElement("script"); s.src = "dashboard.js";
    s.onload = resolve; s.onerror = () => { s.remove(); reject(new Error("Couldn't load the Leadership Dashboard. Check the connection and try again.")); };
    document.head.appendChild(s);
  });
  return (execDashLoading = execDashLoading || once().catch(() => once()).catch((e) => { execDashLoading = null; throw e; }));
}
// Student Administration Studio is only loaded for Admins & Admin team (Glen, Keating, Ryan, Peter, Andy).
let studentAdminLoading = null;
function loadStudentAdmin() {
  if (typeof viewStudentAdmin === "function") return Promise.resolve();
  const once = () => new Promise((resolve, reject) => {
    const s = document.createElement("script"); s.src = "students.js";
    s.onload = resolve; s.onerror = () => { s.remove(); reject(new Error("Couldn't load Bobae Administration. Check the connection and try again.")); };
    document.head.appendChild(s);
  });
  return (studentAdminLoading = studentAdminLoading || once().catch(() => once()).catch((e) => { studentAdminLoading = null; throw e; }));
}
function notice(kind, html) { return `<div class="notice ${kind}">${html}</div>`; }
function flash(kind, msg) {
  const el = $("#flash"); if (!el) return;
  el.innerHTML = notice(kind, esc(msg));
  if (kind === "ok") setTimeout(() => { if (el.textContent.includes(msg)) el.innerHTML = ""; }, 4000);
}
function behLabel(v) { const b = P().behaviourScale.find((x) => x.value === Number(v)); return b ? `${b.value} – ${b.label}` : ""; }
function subjectDisplay(f) {
  const lvl = (f.ClassLevel || "").trim();
  if (!lvl) return f.Subject;
  return lc(lvl).includes(lc(f.Subject)) ? lvl : `${f.Subject} (${lvl})`;
}

// ── Auth + Graph ─────────────────────────────────────────────
const inIframe = (() => { try { return window.self !== window.top; } catch (_) { return true; } })();
let pca, account;
async function initAuth() {
  pca = new msal.PublicClientApplication({
    auth: { clientId: C.clientId, authority: `https://login.microsoftonline.com/${C.tenantId}`, redirectUri },
    cache: { cacheLocation: "localStorage" },
  });
  await pca.initialize();
  const res = await pca.handleRedirectPromise();
  account = (res && res.account) || pca.getAllAccounts()[0] || null;
  if (account) pca.setActiveAccount(account);
}
async function signInWithMsal() {
  if (!inIframe) return pca.loginRedirect({ scopes: SCOPES, prompt: "select_account" });
  const errBox = $("#authErr");
  if (errBox) errBox.innerHTML = "";
  try {
    const res = await pca.loginPopup({ scopes: SCOPES, prompt: "select_account" });
    account = (res && res.account) || pca.getAllAccounts()[0] || null;
    if (account) { pca.setActiveAccount(account); await start(); }
  } catch (e) {
    if (errBox) errBox.innerHTML = notice("error", esc(e.message || "Sign-in could not complete in this preview window."));
    else { S.loadErr = e; render(); }
  }
}
async function signOutWithMsal() {
  if (typeof TR === "object" && TR) { TR.loaded = false; TR.loading = null; TR.pendingOv?.clear(); }
  if (!inIframe) return pca.logoutRedirect({ account });
  try { await pca.logoutPopup({ account }); } catch (_) {}
  account = null; S.me = ""; S.realMe = ""; S.viewAs = ""; S.loadErr = null;
  render();
}
async function token(scopes = SCOPES) {
  try { return (await pca.acquireTokenSilent({ scopes, account })).accessToken; }
  catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError) {
      if (inIframe) return (await pca.acquireTokenPopup({ scopes, account })).accessToken;
      sessionStorage.setItem("rp_tab", S.tab);
      await pca.acquireTokenRedirect({ scopes, account });
      return new Promise(() => {});
    }
    throw e;
  }
}
async function graph(method, path, body, scopes) {
  if (S.viewAs && method !== "GET") throw new Error("Preview only: nothing is saved while you're viewing as someone else. Switch back to yourself to make changes.");
  // SharePoint answers 429/503/504 when busy (e.g. a whole class saving at once): wait and retry.
  // POST is not retried, so a create is never sent twice.
  let r;
  for (let attempt = 0; ; attempt++) {
    r = await fetch(path.startsWith("http") ? path : GRAPH + path, {
      method, headers: { Authorization: "Bearer " + await token(scopes), "Content-Type": "application/json" },
      body: body ? JSON.stringify(body) : undefined });
    if (![429, 503, 504].includes(r.status) || method === "POST" || attempt >= 3) break;
    await sleep((Number(r.headers.get("Retry-After")) || 1.5 * (attempt + 1)) * 1000);
  }
  if (!r.ok) { let m = r.statusText; try { m = (await r.json()).error.message || m; } catch (_) {} throw Object.assign(new Error(`${m} (HTTP ${r.status})`), { status: r.status }); }
  return r.status === 204 ? null : r.json();
}
async function graphAll(path) {
  let out = [], next = path;
  while (next) { const j = await graph("GET", next); out = out.concat(j.value || []); next = j["@odata.nextLink"]; }
  return out;
}
// Up to 20 requests per call; retries throttled ones. reqs: [{method, url, body}]
async function batch(reqs, scopes) {
  const out = new Array(reqs.length);
  let pending = reqs.map((r, i) => i);
  for (let attempt = 0; attempt < 4 && pending.length; attempt++) {
    if (attempt) await sleep(1500 * attempt);
    const retry = [];
    for (let i = 0; i < pending.length; i += 20) {
      const chunk = pending.slice(i, i + 20);
      const res = await graph("POST", "/$batch", { requests: chunk.map((k) => ({
        id: String(k), method: reqs[k].method, url: reqs[k].url,
        ...(reqs[k].body ? { headers: { "Content-Type": "application/json" }, body: reqs[k].body } : {}),
      })) }, scopes);
      for (const x of res.responses) {
        if ((x.status === 429 || x.status === 503) && attempt < 3) retry.push(+x.id); else out[+x.id] = x;
      }
    }
    pending = retry;
  }
  return out;
}
const batchFailures = (res) => res.filter((x) => !x || x.status >= 300);
const itemsUrl = (listName) => `/sites/${S.siteId}/lists/${S.lists[listName].id}/items`;

// SharePoint REST (only used by Setup → Permissions)
const sp = (method, path, body, headers) => spAt(S.siteUrl, method, path, body, headers);
async function spAt(siteUrl, method, path, body, headers = {}) {
  if (S.viewAs && method !== "GET") throw new Error("Preview only: nothing is saved while you're viewing as someone else.");
  const r = await fetch(`${siteUrl}/_api/${path}`, {
    method, headers: { Authorization: "Bearer " + await token(SP_SCOPES), Accept: "application/json;odata=nometadata",
      "Content-Type": "application/json;odata=verbose", ...headers },
    body: body ? JSON.stringify(body) : undefined });
  if (!r.ok) { let m = r.statusText; try { const j = await r.json(); m = (j["odata.error"] || j.error).message.value || m; } catch (_) {} throw Object.assign(new Error(`${m} (HTTP ${r.status})`), { status: r.status }); }
  const t = await r.text(); return t ? JSON.parse(t) : null;
}

// ── Data ─────────────────────────────────────────────────────
const norm = (it) => ({ id: it.id, f: it.fields || {}, by: lc(it.createdBy?.user?.email), byName: it.createdBy?.user?.displayName || "", modified: it.lastModifiedDateTime });
async function readList(name) {
  const l = S.lists[name]; if (!l) return [];
  return (await graphAll(`/sites/${S.siteId}/lists/${l.id}/items?$expand=fields&$top=500`)).map(norm);
}
const SP_META_KEY = "wzfs_sp_meta_v1:" + C.siteHostname + C.sitePath;
function clearSpMetaCache() { try { sessionStorage.removeItem(SP_META_KEY); } catch (_) {} }
function hydratePhotosInDom() {
  for (const el of $$(".ph-none[data-photo-id]")) {
    const url = S.photos && S.photos[el.dataset.photoId];
    if (!url) continue;
    const size = Number(el.dataset.photoSize) || 36;
    const img = document.createElement("img");
    img.className = "ph";
    img.src = url;
    img.width = size;
    img.height = Math.round(size * 1.25);
    img.loading = "lazy";
    img.alt = "";
    el.replaceWith(img);
  }
}
async function loadAll(forceFresh = false) {
  let usedCache = false;
  if (!forceFresh) {
    try {
      const cached = JSON.parse(sessionStorage.getItem(SP_META_KEY) || "null");
      if (cached && cached.siteId && cached.siteUrl && cached.lists && Object.keys(cached.lists).length) {
        S.siteId = cached.siteId; S.siteUrl = cached.siteUrl; S.lists = cached.lists;
        usedCache = true;
      }
    } catch (_) {}
  }
  S._spMetaCached = usedCache;
  if (!usedCache) {
    const site = await graph("GET", `/sites/${C.siteHostname}:${C.sitePath}?$select=id,webUrl`);
    S.siteId = site.id; S.siteUrl = site.webUrl;
    const lists = await graphAll(`/sites/${S.siteId}/lists?$select=id,displayName,webUrl`);
    S.lists = Object.fromEntries(lists.map((l) => [l.displayName, l]));
    try { sessionStorage.setItem(SP_META_KEY, JSON.stringify({ siteId: S.siteId, siteUrl: S.siteUrl, lists: S.lists })); } catch (_) {}
  }
  let settings, students, subjects, catalogue;
  try {
    [settings, students, subjects, catalogue] = await Promise.all([readList(L.settings), readList(L.students), readList(L.subjects), readList(L.catalogue)]);
  } catch (e) {
    if (usedCache && [400, 404].includes(e.status)) { clearSpMetaCache(); return loadAll(true); }
    throw e;
  }
  S.settingsItem = settings.find((x) => x.f.Title === "config") || null;
  try { S.settings = S.settingsItem ? JSON.parse(S.settingsItem.f.Json || "{}") : {}; } catch (_) { S.settings = {}; }
  S.approvalItem = settings.find((x) => x.f.Title === "approvals") || null;
  try { S.approvals = S.approvalItem ? JSON.parse(S.approvalItem.f.Json || "{}") : {}; } catch (_) { S.approvals = {}; }
  S.students = students.sort((a, b) => (a.f.FullName || "").localeCompare(b.f.FullName || ""));
  S.subjects = subjects.sort((a, b) => (a.f.SortOrder ?? 999) - (b.f.SortOrder ?? 999) || (a.f.Title || "").localeCompare(b.f.Title || ""));
  S.catalogueAll = catalogue.sort((a, b) => (a.f.SortOrder ?? 999) - (b.f.SortOrder ?? 999));
  // Teachers see active awards for this semester (Season blank or "Both" = all year).
  S.catalogue = teacherCatalogue();
  await Promise.all([loadMarks(), loadComments(), loadAwards()]);
  // Student thumbnails load in the background so login opens immediately; initials swap to photos in place.
  loadPhotos().then(() => { if (Object.keys(S.photos || {}).length) hydratePhotosInDom(); });
}
async function loadMarks(grade) {
  const grades = grade ? [grade] : P().grades;
  S.yearMarkCounts = S.yearMarkCounts || {};
  S.semMarkCounts = S.semMarkCounts || {};
  S.everMarkCounts = S.everMarkCounts || {};
  const yr = P().academicYear, sem = P().semester;
  await Promise.all(grades.map(async (g) => {
    const raw = await readList(marksListName(g));
    const mapRow = (x) => ({ ...x, f: { ...x.f, Score: roundScore(x.f.Score) }, list: g });
    S.marks[g] = raw.filter((x) => inPeriod(x.f)).map(mapRow);
    S.midMarks[g] = raw.filter((x) => inTerm(x.f) && (x.f.Period || "Final") === "Midterm").map(mapRow);
    // Track usage counts per (classGrade|subject) across whole year, current semester, and all time (zero extra API calls)
    const yMap = {}, sMap = {}, eMap = {};
    for (const x of raw) {
      const sub = lc(x.f.Subject); if (!sub) continue;
      const cg = x.f.ClassGrade || g;
      const k = `${cg}|${sub}`;
      eMap[k] = (eMap[k] || 0) + 1;
      if (x.f.AcademicYear === yr) {
        yMap[k] = (yMap[k] || 0) + 1;
        if (x.f.Semester === sem) sMap[k] = (sMap[k] || 0) + 1;
      }
    }
    S.yearMarkCounts[g] = yMap;
    S.semMarkCounts[g] = sMap;
    S.everMarkCounts[g] = eMap;
  }));
}
function subjectUsageCounts(grade, subject) {
  const k = `${grade}|${lc(subject)}`;
  let year = 0, sem = 0, ever = 0;
  for (const m of Object.values(S.yearMarkCounts || {})) year += m[k] || 0;
  for (const m of Object.values(S.semMarkCounts || {})) sem += m[k] || 0;
  for (const m of Object.values(S.everMarkCounts || {})) ever += m[k] || 0;
  const goals = ((S.pde && S.pde.goals) || []).filter((r) => r.f.Grade === grade && lc(r.f.Subject) === lc(subject)).length;
  return { year, sem, ever, goals };
}
// A mark row lives in the bobae's own grade list (r.list), so it reaches their report card and advisor.
// ClassGrade is the grade of the class they sit in, e.g. a G11 bobae in a G10 class. Blank = same as the list.
const allMarks = () => Object.values(S.marks).flat();
const allMidMarks = () => Object.values(S.midMarks || {}).flat();
const roundScore = (v) => { if (blank(v)) return v; const k = 10 ** (P().scoreDecimals ?? 0); return Math.round(Number(v) * k) / k; };
const classGradeOf = (r) => r.f.ClassGrade || r.list;
// Carry-over: the teacher's own rows from the source period. Teachers can only read and edit
// their own rows, so the teacher must make the copy — rows an admin created would belong to the admin.
async function loadCarry() {
  const src = sourcePeriod();
  S.carry = [];
  if (!src) return;
  const gs = P().grades.filter((g) => S.lists[marksListName(g)]);
  const rows = (await Promise.all(gs.map(async (g) => (await readList(marksListName(g))).map((x) => ({ ...x, list: g }))))).flat();
  S.carry = rows.filter((r) => r.by === S.me && r.f.Semester === src.Semester && r.f.AcademicYear === src.AcademicYear && (r.f.Period || "Final") === src.Period);
}
const carryClassesList = () => {
  const order = (g) => P().grades.indexOf(g);
  return groupClasses(S.carry || []).sort((a, b) => order(a.grade) - order(b.grade) || a.subject.localeCompare(b.subject));
};
// Student photos: one Graph call lists the library with ready-made thumbnail links (no file downloads).
async function loadPhotos() {
  S.photos = {};
  const l = S.lists[L.photos]; if (!l) return;
  try {
    const files = await graphAll(`/sites/${S.siteId}/lists/${l.id}/drive/root/children?$select=name,id&$expand=thumbnails($select=medium)&$top=999`);
    for (const f of files) { const t = f.thumbnails && f.thumbnails[0] && f.thumbnails[0].medium; if (t) S.photos[f.name.replace(/\.[^.]+$/, "")] = t.url; }
  } catch (_) { /* photos are optional; the app works without them */ }
}
// <img> for a bobae's photo, or an initial in a grey tile when there is none.
function photo(id, size = 36) {
  const st = studentById(id)?.f, url = S.photos && S.photos[id];
  const h = Math.round(size * 1.25);
  return url ? `<img class="ph" src="${esc(url)}" width="${size}" height="${h}" loading="lazy" alt="">`
    : `<span class="ph ph-none" data-photo-id="${esc(id)}" data-photo-size="${size}" style="width:${size}px;height:${h}px;font-size:${Math.round(size / 2.4)}px">${esc(((st && (st.CalledName || st.FullName)) || "?").slice(0, 1))}</span>`;
}
async function loadComments() {
  const raw = await readList(L.comments);
  S.comments = raw.filter((x) => inPeriod(x.f));
  S.midComments = raw.filter((x) => inTerm(x.f) && (x.f.Period || "Final") === "Midterm");
}
async function loadAwards() { S.awards = (await readList(L.awards)).filter((x) => inTerm(x.f)); }
const rosterFor = (g) => S.students.filter((s) => s.f.Grade === g && s.f.Status !== "Withdrawn");
const studentById = (id) => S.students.find((s) => s.f.Title === id);

// ── Roles (layout only — real access comes from SharePoint) ──
const isAdmin = () => P().admins.map(lc).includes(S.me);
// Principal & Section Heads (Division Heads): finalise grades (go-ahead for report cards). Admin/ICT never finalises.
const isPrincipal = () => (P().principals || []).map(lc).includes(S.me);
const canApprove = () => isPrincipal();
// Finalisation (go-ahead) for one grade: Principal for any grade, Section Head (division head) for their own grades.
const canApproveGrade = (g) => isPrincipal() || headGrades().includes(g);
const reviewGrades = () => P().grades.filter(canApproveGrade);
const isLibrarian = () => (P().librarians || []).map(lc).includes(S.me);
const isPrimary = (g) => ((P().primary || {}).grades || []).includes(g);
const isLeader = () => isAdmin() || isPrincipal() || P().leadership.map(lc).includes(S.me);
const emailsOf = (s) => String(s || "").split(/[\s,;]+/).map(lc).filter((e) => e.includes("@"));
const advisorEmails = (g) => emailsOf(P().advisors[g] && P().advisors[g].email);   // advisor + co-advisor
const advisorGrades = () => P().grades.filter((g) => advisorEmails(g).includes(S.me));
const canAdvise = (g) => isAdmin() || isPrincipal() || advisorGrades().includes(g) || isDivisionHeadOf(g);
// Admin team: the only people who generate report cards (Export).
const isReportTeam = () => isAdmin() || (P().reportTeam || []).map(lc).includes(S.me);
const canStudentAdminDirect = () => isReportTeam();
const canStudentAdmin = () => isReportTeam() || isLeader();
const canTranscript = () => isReportTeam() || (P().transcriptTeam || []).map(lc).includes(S.me);
const isAwardsOnly = () => (P().awardsOnly || []).map(lc).includes(S.me);
// Division heads (e.g. Head of Primary for G1–G5): full advisor-level access, awards, reports & certificates strictly for their assigned grades.
const headGrades = (who = S.me) => {
  const map = P().divisionHeads || {};
  const key = Object.keys(map).find((k) => lc(k) === lc(who));
  return key ? (map[key] || []) : [];
};
const isDivisionHeadOf = (g, who = S.me) => headGrades(who).includes(g);
// Department heads (config departmentHeads): read-only view of their subject across the upper school.
const deptCfg = () => (P().departmentHeads || {})[S.me];
// Certificate reps (config certificateReps): verify and print their department's certificates.
const certRep = () => (P().certificateReps || {})[lc(S.me)];
const CERT_DEPTS = ["English", "Science", "Maths", "Primary", "Humanities", "Chinese", "School"];
// Which department a category's certificates belong to: the Dept set on its catalogue rows (blank = School).
const deptOfCat = (cat) => { const rows = (S.catalogueAll || []).filter((c) => lc(c.f.Category) === lc(cat) && c.f.Dept); return rows[0]?.f.Dept || "School"; };
const isHodOnly = () => Boolean(deptCfg()) && (!realAdmin() || Boolean(S.viewAs));
const usePreviewMode = () => localStorage.getItem("pde_preview_as_student") === "true";
const deptMatch = (d, subject) => new RegExp(d.match, "i").test(subject || "");
// Award verification: strictly Teachers (own entries), HoDs (department awards), Class Advisors (their grade),
// Section Head (division head for their grades), and Principal. Admin/ICT and Librarian do NOT verify awards.
function canVerifyAward(a) {
  if (!a || !a.f) return false;
  if (a.f.Points || a.f.CertificateType === "Service Points") return false;
  const grade = a.f.Grade || studentById(a.f.StudentID)?.f.Grade || "";
  if (isPrincipal()) return true;
  if (grade && isDivisionHeadOf(grade)) return true;
  if (grade && advisorEmails(grade).includes(S.me)) return true;
  const dept = deptOfCat(a.f.Category);
  const rep = certRep();
  if (rep && dept === rep) return true;
  const d = deptCfg();
  if (d && (!grade || (d.grades || []).includes(grade))) {
    if (lc(dept) === lc(d.name) || deptMatch(d, `${a.f.AwardName || ""} ${a.f.Category || ""}`)) return true;
  }
  if (a.by && a.by === S.me) return true;
  return false;
}
const viewGrades = () => isLeader() ? P().grades : P().grades.filter((g) => advisorGrades().includes(g) || headGrades().includes(g));
// "View as" (admins only): preview the app as someone else. Read-only; graph() refuses writes.
const realAdmin = () => P().admins.map(lc).includes(S.realMe);
// Does a Teacher text (from the Subjects list) mean me? Matches my email, or my name in any order,
// ignoring titles ("Mrs. Xochitl Tobias" = "Tobias Xochitl"). Several teachers can be listed: "A, B / C".
const nameWords = (s) => lc(s).replace(/\b(mr|mrs|ms|miss|dr|principal)\b\.?/g, " ").split(/[^a-z\u00c0-\u00ff]+/).filter((w) => w.length > 1);
function isMyName(text) {
  if (!text) return true;
  if (emailsOf(text).includes(S.me)) return true;
  const mine = new Set([...nameWords(S.meName), ...nameWords(nameOf(S.me))]);
  return String(text).split(/[,;\/&]|\band\b/).some((part) => { const w = nameWords(part); return w.length > 0 && w.every((x) => mine.has(x)); });
}
const nameOf = (e) => (P().names || {})[e] || (Object.values(P().advisors || {}).find((a) => emailsOf(a.email)[0] === e)?.name) || e;
const advisorName = (g) => (P().advisors[g] && P().advisors[g].name) || "";

// ── Shell ────────────────────────────────────────────────────
function tabsFor() {
  if (S.viewAs === "parent") return [["parent", "Parent view"]];
  if (S.viewAs === "student" || (S.studentMode && !S.viewAs) || (isHodOnly() && usePreviewMode())) return [["mygoals", "My goals"]];
  // Teaching access: admins, Principal (e.g. Arsenio teaches G11 Economics), staff list, class advisors, or anyone with an existing class.
  const hasOwnClass = allMarks().some((r) => r.by === S.me) || S.subjects.some((s) => s.f.Teacher && isMyName(s.f.Teacher));
  const teaches = isAdmin() || isPrincipal() || (P().staff || []).map(lc).includes(S.me) || advisorGrades().length > 0 || hasOwnClass;
  const hasAdvisorScope = advisorGrades().length > 0 || headGrades().length > 0;
  if (isLibrarian() && !teaches && !isReportTeam()) return [["certs", "Certificates"], ["help", "Help"]];
  // Leadership who don't teach (Chairman, Vice President): executive dashboard, Bobaes (view/export + request), PDE.
  if (isLeader() && !teaches && !isPrincipal() && !isReportTeam() && !headGrades().length) {
    return [["review", "Dashboard"], ...(canTranscript() ? [["transcript", "Transcripts"]] : []), ["students", "Bobaes"], ["pde", "PDE"], ["help", "Help"]];
  }
  // Admin / report team members who don't teach (Ryan, Peter, Keating, Andy Kim):
  // If also Leadership (e.g. Andy Kim), show the Leadership Dashboard + PDE and omit Advisor view unless they actually advise a grade.
  if (isReportTeam() && !teaches) {
    const rt = [];
    if (isLeader()) rt.push(["review", "Dashboard"]);
    rt.push(["export", "Report cards"], ["transcript", "Transcripts"], ["certs", "Certificates"], ["students", "Bobaes"]);
    if (hasAdvisorScope) rt.push(["advisor", headGrades().length && !advisorGrades().length ? "Division view" : "Advisor view"]);
    if (isLeader()) rt.push(["pde", "PDE"]);
    rt.push(["help", "Help"]);
    return rt;
  }
  if (isAwardsOnly() && !isAdmin() && !advisorGrades().length && !isReportTeam() && !isLeader() && !headGrades().length && !deptCfg()) {
    const awTabs = [["awards", "Awards"]];
    if (isLibrarian() || certRep()) awTabs.push(["certs", "Certificates"]);
    if (canTranscript()) awTabs.push(["transcript", "Transcripts"]);
    awTabs.push(["help", "Help"]);
    return awTabs;
  }
  if (canTranscript() && !teaches) {
    return [["transcript", "Transcripts"], ...(hasAdvisorScope ? [["advisor", "Advisor view"]] : []), ["help", "Help"]];
  }
  const t = [["classes", "My classes"], ["awards", "Awards"]];
  if (reviewGrades().length) t.unshift(["review", canApprove() ? "Principal review" : `Review (${reviewGrades()[0]}–${reviewGrades().slice(-1)[0]})`]);
  else if (isLeader()) t.unshift(["review", "Dashboard"]);
  if (isLibrarian() || isAdmin() || isPrincipal() || certRep() || headGrades().length || deptCfg() || advisorGrades().length) t.push(["certs", "Certificates"]);
  if (viewGrades().length) t.push(["advisor", headGrades().length && !advisorGrades().length && !isLeader() ? "Division view" : "Advisor view"]);
  if (deptCfg()) t.push(["dept", `${deptCfg().name} department`]);
  if (isReportTeam()) t.push(["export", "Report cards"], ["transcript", "Transcripts"], ["students", "Bobaes"]);
  else {
    if (headGrades().length) t.push(["export", "Report cards"]);
    if (canTranscript()) t.push(["transcript", "Transcripts"]);
    if (canStudentAdmin()) t.push(["students", "Bobaes"]);
  }
  if (isAdmin()) t.push(["setup", "Setup"]);
  t.push(["pde", "PDE"], ["help", "Help"]);
  return t;
}
function renderShell() {
  $("#schoolName").textContent = C.schoolName;
  $("#appName").textContent = C.appName;
  $("#footer").textContent = `WZFS Reporting Portal ${C.version} · Built by Mr Glen Joshua · ${P().semester} ${P().academicYear.slice(0, 4)} · SharePoint`;
  if (!account) { $("#who").textContent = ""; $("#authBtn").innerHTML = ""; $("#tabs").innerHTML = ""; return; }
  $("#who").textContent = account.name || S.me;
  const hodToggleHtml = isHodOnly() && !S.loadErr ? previewAsStudentToggleHtml() : "";
  $("#authBtn").innerHTML = `${realAdmin() && !S.loadErr ? viewAsMenu() : ""}${hodToggleHtml}<button class="btn small" id="signOut">Sign out</button>`;
  bindPreviewAsStudentToggle();
  $("#signOut").onclick = () => signOutWithMsal();
  const va = $("#viewAs");
  if (va) va.onchange = () => {
    S.viewAs = va.value; S.me = ["parent", "student"].includes(va.value) ? va.value + "@preview" : (va.value || S.realMe);
    S.meName = { parent: "Parent (preview)", student: "a bobae (preview)" }[va.value] || nameOf(S.me);
    S.tab = tabsFor()[0][0]; S.awSel.clear(); render(); window.scrollTo(0, 0);
  };
  if (S.loadErr) { $("#tabs").innerHTML = ""; return; }
  const active = { newclass: "classes", entry: S.back, ptc: "advisor" }[S.tab] || S.tab;
  $("#tabs").innerHTML = tabsFor().map(([k, n]) => `<button data-tab="${k}" ${k === active ? 'aria-current="page"' : ""}>${n}</button>`).join("");
  $$("#tabs button").forEach((b) => (b.onclick = () => go(b.dataset.tab)));
}
function go(tab) { S.tab = tab; render(); window.scrollTo(0, 0); }
function previewAsStudentToggleHtml() {
  const active = usePreviewMode();
  return `<button class="btn small ${active ? "primary" : ""}" id="hodPreviewToggle" style="margin-right:6px" title="Preview as Bobae (My goals)">${active ? "Exit Bobae View" : "Preview as Bobae"}</button>`;
}
function bindPreviewAsStudentToggle() {
  const btn = $("#hodPreviewToggle");
  if (!btn) return;
  btn.onclick = () => {
    const next = !usePreviewMode();
    localStorage.setItem("pde_preview_as_student", String(next));
    window.dispatchEvent(new CustomEvent("previewModeChange", { detail: { isPreview: next } }));
    S.tab = tabsFor()[0][0];
    render();
  };
}
function viewAsMenu() {
  const p = P(), opt = (e, label) => `<option value="${esc(e)}" ${S.viewAs === e ? "selected" : ""}>${esc(label || nameOf(e))}</option>`;
  const advisorOpts = p.grades.flatMap((g) => advisorEmails(g).map((e, i) => opt(e, `${g} ${i ? "co-advisor" : "advisor"}: ${nameOf(e)}`)));
  const seen = new Set(p.grades.flatMap(advisorEmails));
  const reportSet = new Set((p.reportTeam || []).map(lc));
  const extraTr = (p.transcriptTeam || []).map(lc).filter((e) => !reportSet.has(e));
  const awardsOnlyList = [...new Set((p.awardsOnly || []).map(lc).filter(Boolean))].sort((a, b) => nameOf(a).localeCompare(nameOf(b)));
  const awardsOnlySet = new Set(awardsOnlyList);
  const certReps = Object.entries(p.certificateReps || {});
  const teachers = (p.staff || []).map(lc).filter((e) => e && !seen.has(e) && !awardsOnlySet.has(e)).sort((a, b) => nameOf(a).localeCompare(nameOf(b)));
  return `<select id="viewAs" class="btn small" style="max-width:230px;margin-right:6px" title="Preview the app as someone else (read-only)">
    <option value="">View as: myself</option>
    <optgroup label="Admin team (report cards &amp; transcripts)">${(p.reportTeam || []).map((e) => opt(e)).join("")}</optgroup>
    ${extraTr.length ? `<optgroup label="Transcripts team">${extraTr.map((e) => opt(e)).join("")}</optgroup>` : ""}
    <optgroup label="Division heads">${Object.entries(p.divisionHeads || {}).map(([e, gs]) => opt(e, `${nameOf(e)} (${gs[0]}–${gs[gs.length - 1]})`)).join("")}</optgroup>
    <optgroup label="Department heads">${Object.entries(p.departmentHeads || {}).map(([e, d]) => opt(e, `${nameOf(e)} (${d.name})`)).join("")}</optgroup>
    ${certReps.length ? `<optgroup label="Certificate reps">${certReps.map(([e, d]) => opt(e, `${nameOf(e)} (${d})`)).join("")}</optgroup>` : ""}
    ${awardsOnlyList.length ? `<optgroup label="Awards-only staff">${awardsOnlyList.map((e) => opt(e)).join("")}</optgroup>` : ""}
    <optgroup label="Leadership">${p.leadership.map((e) => opt(e)).join("")}</optgroup>
    ${(p.librarians || []).length ? `<optgroup label="Certificates (central)">${p.librarians.map((e) => opt(e)).join("")}</optgroup>` : ""}
    <optgroup label="Class advisors">${advisorOpts.join("")}</optgroup>
    <optgroup label="Subject teachers &amp; staff">${teachers.map((e) => opt(e)).join("")}</optgroup>
    <optgroup label="Parents and bobaes">${opt("parent", "A parent (what they receive)")}${opt("student", "A bobae (My goals)")}</optgroup>
  </select>`;
}
function render() {
  renderShell();
  const main = $("#main");
  if (!account) return signInScreen(main);
  if (S.loadErr) return errorScreen(main);
  const views = { review: viewReview, certs: viewCerts, classes: viewClasses, newclass: viewNewClass, entry: viewEntry, advisor: viewAdvisor, dept: viewDept, ptc: viewPtc, awards: viewAwards, export: viewExport, transcript: viewTranscript, students: viewStudents, setup: viewSetup, pde: viewPde, help: viewHelp, parent: viewParent, mygoals: viewMyGoals };
  if (!tabsFor().some(([k]) => k === ({ newclass: "classes", entry: S.back, ptc: "advisor" }[S.tab] || S.tab))) S.tab = tabsFor()[0][0];
  const hodPreviewActive = isHodOnly() && usePreviewMode();
  if (hodPreviewActive) {
    if (!S.viewAs) S.viewAs = "student";
    viewMyGoals(main);
    main.insertAdjacentHTML("afterbegin", notice("warn", `<b>Preview:</b> you are previewing as a bobae. <a href="#" id="endHodPreview">Exit preview</a>`));
    const ehp = $("#endHodPreview");
    if (ehp) ehp.onclick = (e) => {
      e.preventDefault();
      localStorage.setItem("pde_preview_as_student", "false");
      window.dispatchEvent(new CustomEvent("previewModeChange", { detail: { isPreview: false } }));
      if (S.viewAs === "student") S.viewAs = "";
      S.tab = tabsFor()[0][0];
      render();
    };
  } else {
    if (isHodOnly() && S.viewAs === "student") S.viewAs = "";
    (views[S.tab] || viewClasses)(main);
  }
  if (S.viewAs && !hodPreviewActive) main.insertAdjacentHTML("afterbegin", notice("warn", `<b>Preview:</b> you're seeing the app as <b>${esc(S.meName)}</b>. Read-only: nothing is saved. Their real access is set in SharePoint, so a few things may look slightly different for them. <a href="#" id="endPreview">Back to myself</a>`)
);
  const ep = $("#endPreview"); if (ep) ep.onclick = (e) => { e.preventDefault(); const v = $("#viewAs"); v.value = ""; v.onchange(); };
}

function signInScreen(main) {
  main.innerHTML = `
  <div class="center" style="max-width:560px;margin:0 auto">
    <img src="logo.png" alt="WZFS crest" width="96" height="96" style="border-radius:50%;background:#fff">
    <h1 style="margin-top:12px">${esc(C.appName)}</h1>
    <p class="lede">Enter marks, behaviour, remarks and awards for your own classes. Report cards are built from this.</p>
    <p><button class="btn primary" id="signIn">Sign in with your school Microsoft account</button></p>
    <div id="authErr"></div>
    <div class="card" style="text-align:left">
      <h3>How it works</h3>
      <ol class="steps small">
        <li><b>My classes</b>: add the grade and subject you teach. Your class list appears from the school roster.</li>
        <li>Type each bobae's <b>score</b> (Schoology score), pick a <b>behaviour</b> rating and add a short <b>remark</b>. It saves as you go.</li>
        <li>Press <b>Submit to advisor</b> when the class is complete.</li>
        <li><b>Awards</b>: tap bobaes' names, pick the award and save. No typing names.</li>
      </ol>
      <p class="small muted">Only you can see and change what you enter. Works on campus without a VPN.</p>
    </div>
  </div>`;
  $("#signIn").onclick = () => signInWithMsal();
}
function errorScreen(main) {
  const e = S.loadErr;
  const noAccess = [401, 403, 404].includes(e.status);
  main.innerHTML = `
    <h1>Can't open the reporting data</h1>
    ${notice("error", noAccess
      ? `Signed in as <b>${esc(S.me)}</b>, but this account doesn't have access to the WZFS Reporting site yet. Please ask the ICT coordinator to add you.`
      : esc(e.message))}
    <p><button class="btn" id="retry">Try again</button> <button class="btn" id="switch">Use a different account</button></p>`;
  $("#retry").onclick = () => start();
  $("#switch").onclick = () => signInWithMsal();
}

// ── My classes ───────────────────────────────────────────────
function groupClasses(rows) {
  const m = new Map();
  for (const r of rows) {
    const k = `${classGradeOf(r)}|${r.f.Subject}|${r.f.ClassLevel || ""}|${r.by}`;
    if (!m.has(k)) m.set(k, { grade: classGradeOf(r), subject: r.f.Subject, level: r.f.ClassLevel || "", by: r.by, byName: r.byName || r.f.TeacherName, rows: [] });
    m.get(k).rows.push(r);
  }
  return [...m.values()].map((c) => ({ ...c,
    total: c.rows.length,
    guests: c.rows.filter((r) => r.list !== c.grade).length,
    done: c.rows.filter((r) => !blank(r.f.Score) && !blank(r.f.Behaviour)).length,
    submitted: c.rows.length > 0 && c.rows.every((r) => r.f.Submitted === true),
  }));
}
function statusBadge(c) {
  if (c.submitted) return `<span class="badge ok">Submitted</span>`;
  if (c.done === 0) return `<span class="badge">Not started</span>`;
  return `<span class="badge warn">In progress · ${c.done} of ${c.total}</span>`;
}
function viewClasses(main) {
  const order = (g) => P().grades.indexOf(g);
  const mine = groupClasses(allMarks().filter((r) => r.by === S.me)).sort((a, b) => order(a.grade) - order(b.grade) || a.subject.localeCompare(b.subject));
  const hasLists = P().grades.some((g) => S.lists[marksListName(g)]);
  // A new period starts empty: offer to carry last period's classes over, once per period.
  const src = sourcePeriod();
  const carryKey = src ? `${S.me}|${src.AcademicYear}|${src.Semester}|${src.Period}` : "";
  if (src && hasLists && S.carryFor !== carryKey) {
    S.carryFor = carryKey; S.carry = null; S.carryDone = new Set();
    loadCarry().then(render).catch(() => { S.carry = []; render(); });
  }
  const carryHtml = src ? carryCard(src, mine) : "";
  main.innerHTML = `
    <h1>My classes</h1>
    <p class="lede"><span class="badge info">${esc(termLabel())}</span> Each class is one grade and one subject you teach.${isMidterm() ? " Mid-term marks go to your grade advisors for the parent-teacher conferences." : ""}</p>
    <div id="flash"></div>
    ${!hasLists ? notice("warn", isAdmin() ? `The SharePoint lists haven't been created yet. Go to <a href="#" id="toSetup">Setup</a>.` : "The reporting lists aren't set up yet. Please check with the ICT coordinator.") : ""}
    <div class="class-grid">
      ${mine.map((c, i) => `
        <button class="class-card" data-i="${i}">
          <div class="t">${esc(c.grade)} · ${esc(subjectDisplay({ Subject: c.subject, ClassLevel: c.level }))}</div>
          <div class="bar"><i style="width:${c.total ? Math.round((100 * c.done) / c.total) : 0}%"></i></div>
          <div class="small muted">${c.total} bobaes${c.guests ? ` (${c.guests} from other grades)` : ""} &nbsp; ${statusBadge(c)}</div>
        </button>`).join("")}
      ${hasLists ? `<button class="class-card" id="addClass" style="border-style:dashed;text-align:center"><div class="t">+ Add a class</div><div class="small muted">Pick a grade and subject</div></button>` : ""}
    </div>
    ${carryHtml}${mine.length === 0 && hasLists && !carryHtml ? `<p class="muted small" style="margin-top:14px">You haven't added any classes this semester yet.</p>` : ""}
    <div id="classesFlow"></div>`;
  $$(".class-card[data-i]").forEach((b) => (b.onclick = () => { const c = mine[+b.dataset.i]; openClass(c.grade, c.subject, c.level, c.by, "classes"); }));
  const add = $("#addClass"); if (add) add.onclick = () => go("newclass");
  const carryBtn = $("#carryGo"); if (carryBtn) carryBtn.onclick = () => doCarry(carryBtn);
  const ts = $("#toSetup"); if (ts) ts.onclick = (e) => { e.preventDefault(); go("setup"); };
  mountFlowGuide($("#classesFlow"), { collapsible: true });
}
const classKeyOf = (c) => [c.grade, c.subject, c.level || "", c.by].join("|");
// Source-period classes not yet in this period and not copied earlier this session.
const carryRemaining = (mine) => {
  const have = new Set(mine.map(classKeyOf));
  for (const k of S.carryDone || []) have.add(k);
  return carryClassesList().filter((c) => !have.has(classKeyOf(c)));
};
// The carry-over card on My classes: last period's classes, all ticked, one click to copy.
function carryCard(src, mine) {
  const label = `${src.Period} (${src.Semester} ${src.AcademicYear})`;
  if (!S.carry) return mine.length ? "" : notice("", `Looking for your classes from ${esc(label)}…`);
  const classes = carryRemaining(mine);
  S.carryShown = classes;
  if (!classes.length) return "";
  return `<div class="card" style="border:2px solid var(--accent)"><h3>Carry your classes over</h3>
    <p class="small">You have ${classes.length} ${classes.length > 1 ? "classes" : "class"} from ${esc(label)} ${mine.length ? "that you have not copied yet" : ""}. Untick any you no longer teach, then copy. Every bobae comes over with a blank mark row — no re-adding bobaes. Your ${esc(src.Period.toLowerCase())} marks stay saved and unchanged.</p>
    <div class="grid">${classes.map((c, i) => `<label class="stu-pick"><input type="checkbox" class="carryCls" value="${i}" checked><span><b>${esc(c.grade)} · ${esc(subjectDisplay({ Subject: c.subject, ClassLevel: c.level }))}</b><span class="muted small" style="display:block">${c.total} bobaes</span></span></label>`).join("")}</div>
    <p style="margin-top:10px"><button class="btn primary" id="carryGo">Copy selected classes to ${esc(P().period)}</button></p></div>`;
}
// Copy the ticked classes into the current period: one blank row per student, owned by the teacher.
async function doCarry(btn) {
  const picked = $$(".carryCls").filter((c) => c.checked).map((c) => +c.value);
  const classes = picked.map((i) => (S.carryShown || [])[i]).filter(Boolean);
  if (!classes.length) return;
  btn.disabled = true; btn.textContent = "Copying…";
  try {
    const existing = new Set(allMarks().filter((r) => r.by === S.me).map((r) => [r.f.StudentID, r.f.Subject, r.f.ClassLevel || "", classGradeOf(r)].join("|")));
    const reqs = [];
    let gone = 0;
    for (const r of classes.flatMap((c) => c.rows)) {
      const st = studentById(r.f.StudentID);
      if (!st || !S.lists[marksListName(st.f.Grade)]) { gone++; continue; }   // no longer on the roster
      const key = [r.f.StudentID, r.f.Subject, r.f.ClassLevel || "", r.f.ClassGrade || st.f.Grade].join("|");
      if (existing.has(key)) continue;   // already has a row this period
      existing.add(key);
      reqs.push({ method: "POST", url: itemsUrl(marksListName(st.f.Grade)), body: { fields: {
        Title: `${r.f.CalledName || r.f.FullName} – ${r.f.Subject}`, StudentID: r.f.StudentID, FullName: r.f.FullName || "", CalledName: r.f.CalledName || "",
        Subject: r.f.Subject, SubjectType: r.f.SubjectType || "I", ClassLevel: r.f.ClassLevel || null, ClassGrade: r.f.ClassGrade || null,
        ...termP(), Submitted: false, Concern: false, TeacherName: S.meName } } });
    }
    const res = reqs.length ? await batch(reqs) : [];
    const bad = batchFailures(res);
    for (const c of classes) S.carryDone.add(classKeyOf(c));   // don't re-offer copied classes this session
    await loadMarks();
    render();
    flash(bad.length ? "warn" : "ok", `Copied ${reqs.length - bad.length} bobaes in ${classes.length} ${classes.length > 1 ? "classes" : "class"} — marks are blank and ready to enter.${gone ? ` Skipped ${gone} ${gone > 1 ? "bobaes who are" : "bobae who is"} no longer on the roster.` : ""}${bad.length ? ` ${bad.length} rows failed (${bad[0]?.body?.error?.message || "unknown error"}) — click the copy button again to retry those.` : ""}`);
  } catch (e) { flash("error", e.message); btn.disabled = false; btn.textContent = `Copy selected classes to ${P().period}`; }
}
function openClass(grade, subject, level, by, back) { S.cls = { grade, subject, level, by }; S.back = back; go("entry"); }

// Pick bobaes from other grades into a class (e.g. Ryan and Blair, G11, sitting in a G10 class).
// `chosen` is a Set of Student IDs kept across grade switches; `exclude` are IDs already in the class.
function otherGradePicker(box, classGrade, exclude, chosen, onChange) {
  const others = P().grades.filter((g) => g !== classGrade && S.lists[marksListName(g)]);
  const near = others.filter((g) => Math.abs(P().grades.indexOf(g) - P().grades.indexOf(classGrade)) <= 2);
  let pick = box.dataset.pick && others.includes(box.dataset.pick) ? box.dataset.pick : (near[0] || others[0] || "");
  const draw = () => {
    box.dataset.pick = pick;
    const list = pick ? rosterFor(pick).filter((s) => !exclude.has(s.f.Title)) : [];
    const picked = [...chosen].map(studentById).filter(Boolean);
    box.innerHTML = `
      <p class="small muted" style="margin:0 0 8px">For bobaes who belong to another grade but sit in this ${esc(classGrade)} class. Their marks go on <b>their own</b> grade's report card and to their own advisor.</p>
      <div class="row" style="margin-bottom:8px"><label style="max-width:160px"><span>From grade</span><select class="ogGrade">${others.map((g) => `<option ${g === pick ? "selected" : ""}>${esc(g)}</option>`).join("")}</select></label></div>
      ${list.length ? `<div class="grid">${list.map((s) => `<label class="stu-pick"><input type="checkbox" class="ogStu" value="${esc(s.f.Title)}" ${chosen.has(s.f.Title) ? "checked" : ""}>${photo(s.f.Title, 32)}<span><b>${esc(s.f.CalledName || s.f.FullName)}</b><span class="muted small" style="display:block">${esc(s.f.FullName)}</span></span></label>`).join("")}</div>`
        : `<p class="small muted">Nobody to add from ${esc(pick || "other grades")}.</p>`}
      ${picked.length ? `<p class="small" style="margin-top:8px"><b>Added from other grades:</b> ${picked.map((s) => `${esc(s.f.CalledName || s.f.FullName)} <span class="badge">${esc(s.f.Grade)}</span>`).join(" ")}</p>` : ""}`;
    $(".ogGrade", box).onchange = (e) => { pick = e.target.value; draw(); };
    $$(".ogStu", box).forEach((c) => (c.onchange = () => { c.checked ? chosen.add(c.value) : chosen.delete(c.value); draw(); onChange(); }));
  };
  draw();
}
function viewNewClass(main) {
  const grades = P().grades.filter((g) => S.lists[marksListName(g)]);
  main.innerHTML = `
    <h1>Add a class</h1>
    <p class="lede">Choose the grade and subject. Then untick any bobaes who don't take it.</p>
    <div id="flash"></div>
    <div class="card"><div class="grid">
      <label><span>Grade</span><select id="ncGrade"><option value="">Choose…</option>${grades.map((g) => `<option>${esc(g)}</option>`).join("")}</select></label>
      <label><span>Subject</span><select id="ncSubject" disabled><option value="">Choose a grade first</option></select></label>
      <label class="wide" id="ncLevelPick" hidden><span>Class level (this subject is taught in groups; pick yours)</span><select id="ncLevelSel"></select></label>
      <label class="wide" id="ncLevelWrap"><span>Class level or set (optional). Use only when the grade is split into groups, e.g. <i>Chinese Intermediate A</i>. Leave blank if you teach the whole grade.</span><input id="ncLevel" maxlength="60"></label>
    </div></div>
    <div id="ncRoster"></div>
    <div class="sticky-actions">
      <button class="btn primary" id="ncCreate" disabled>Create class</button>
      <button class="btn" id="ncCancel">Cancel</button>
      <span class="small muted" id="ncCount"></span>
    </div>`;
  const gSel = $("#ncGrade"), sSel = $("#ncSubject");
  const guests = new Set();
  let updCreate = () => {};
  const refresh = () => {
    const g = gSel.value;
    const roster = g ? rosterFor(g) : [];
    for (const id of [...guests]) if (studentById(id)?.f.Grade === g) guests.delete(id);   // now part of the class grade itself
    $("#ncRoster").innerHTML = g ? `
      <div class="card">
        <div class="row" style="justify-content:space-between;align-items:center;margin-bottom:8px">
          <h3>Bobaes in ${esc(g)} (${roster.length})</h3>
          <span><button class="btn small" id="ncAll">Select all</button> <button class="btn small" id="ncNone">Select none</button></span>
        </div>
        ${roster.length ? `<div class="grid">${roster.map((s) => `
          <label class="stu-pick"><input type="checkbox" class="ncStu" value="${esc(s.f.Title)}" checked>${photo(s.f.Title, 32)}<span><b>${esc(s.f.CalledName || s.f.FullName)}</b><span class="muted small" style="display:block">${esc(s.f.FullName)}</span></span></label>`).join("")}</div>`
          : notice("warn", "No bobaes found for this grade in the roster.")}
      </div>
      <details class="card" ${guests.size ? "open" : ""}><summary>Add bobaes from other grades${guests.size ? ` (${guests.size} added)` : ""}</summary><div id="ncOther" style="margin-top:10px"></div></details>` : "";
    const upd = () => { const n = $$(".ncStu:checked").length + guests.size; $("#ncCount").textContent = g ? `${n} bobaes selected${guests.size ? `, ${guests.size} from other grades` : ""}` : "";
      const levelOk = $("#ncLevelPick").hidden || ($("#ncLevelSel").value && ($("#ncLevelSel").value !== "__other" || $("#ncLevel").value.trim()));
      $("#ncCreate").disabled = !(g && sSel.value && n && levelOk); };
    updCreate = upd;
    if (g) otherGradePicker($("#ncOther"), g, new Set(roster.map((s) => s.f.Title)), guests, upd);
    $$(".ncStu").forEach((c) => (c.onchange = upd));
    const a = $("#ncAll"), z = $("#ncNone");
    if (a) a.onclick = () => { $$(".ncStu").forEach((c) => (c.checked = true)); upd(); };
    if (z) z.onclick = () => { $$(".ncStu").forEach((c) => (c.checked = false)); upd(); };
    upd();
  };
  gSel.onchange = () => {
    const subs = S.subjects.filter((s) => s.f.Grade === gSel.value && s.f.PrintsOnCard !== false);
    sSel.disabled = !gSel.value;
    sSel.innerHTML = `<option value="">${subs.length ? "Choose…" : "No subjects set up for this grade"}</option>` + subs.map((s) => `<option value="${esc(s.f.Title)}">${esc(s.f.Title)}</option>`).join("");
    showLevels();
    refresh();
  };
  // Subjects taught in groups (config classLevels): offer the official level names, plus "Other…".
  const lvSel = $("#ncLevelSel"), lvIn = $("#ncLevel");
  const showLevels = () => {
    const groups = (C.classLevels?.[sSel.value] || []).filter((x) => x.grades.includes(gSel.value));
    $("#ncLevelPick").hidden = !groups.length;
    if (groups.length) {
      lvSel.innerHTML = `<option value="">Choose…</option>` + groups.map((x) => `<optgroup label="${esc(x.label)}">${x.levels.map((l) => `<option>${esc(l)}</option>`).join("")}</optgroup>`).join("")
        + `<option value="__other">Other… (type it)</option><option value="__none">Whole grade, no level</option>`;
      lvIn.value = "";
    }
    $("#ncLevelWrap").hidden = groups.length > 0;
  };
  lvSel.onchange = () => {
    const v = lvSel.value;
    $("#ncLevelWrap").hidden = v !== "__other";
    lvIn.value = v.startsWith("__") ? "" : v;
    if (v === "__other") lvIn.focus();
    updCreate();
  };
  lvIn.oninput = () => updCreate();
  sSel.onchange = () => { showLevels(); refresh(); };
  $("#ncCancel").onclick = () => go("classes");
  $("#ncCreate").onclick = async () => {
    const g = gSel.value, subject = sSel.value, level = $("#ncLevel").value.trim();
    const ids = [...$$(".ncStu:checked").map((c) => c.value), ...guests];
    const existing = allMarks().filter((r) => r.by === S.me && classGradeOf(r) === g && r.f.Subject === subject && (r.f.ClassLevel || "") === level);
    if (existing.length) { flash("warn", "You already have this class. Opening it."); return openClass(g, subject, level, S.me, "classes"); }
    const subj = S.subjects.find((s) => s.f.Grade === g && s.f.Title === subject);
    // Guard against picking someone else's subject by mistake (a second class would block the grade's report cards).
    const others = [...new Set(allMarks().filter((r) => r.by !== S.me && classGradeOf(r) === g && r.f.Subject === subject
      && (!level || !r.f.ClassLevel || lc(r.f.ClassLevel) === lc(level))).map((r) => r.byName || r.f.TeacherName))].filter(Boolean);
    // Levelled subjects (Chinese) are shared by several teachers, so the listed teacher only matters without a level.
    const listed = !level && subj && subj.f.Teacher && !isMyName(subj.f.Teacher) ? subj.f.Teacher : "";
    if ((others.length || listed) && !confirm(`${others.length ? `${others.join(", ")} already ${others.length > 1 ? "have" : "has"} a ${g} ${subject}${level ? ` (${level})` : ""} class.` : `The subject list says ${g} ${subject} is taught by ${listed}.`}\n\n`
      + `Continue only if you really teach this subject${level ? "" : " (or a separate group: then pick its class level first)"}. Otherwise press Cancel and choose your own subject.`)) return;
    $("#ncCreate").disabled = true; $("#ncCreate").textContent = "Creating…";
    try {
      await createRows(g, subject, subj ? subj.f.SubjectType : "I", level, ids);
      openClass(g, subject, level, S.me, "classes");
    } catch (e) { flash("error", e.message); $("#ncCreate").disabled = false; $("#ncCreate").textContent = "Create class"; }
  };
}
// g = the class grade. Each bobae's row is written to their OWN grade's list, tagged with ClassGrade = g.
async function createRows(g, subject, type, level, ids) {
  const lists = new Set();
  const reqs = ids.map((id) => {
    const s = studentById(id).f;
    if (!S.lists[marksListName(s.Grade)]) throw new Error(`There is no "${marksListName(s.Grade)}" list for ${s.FullName}. Ask ICT to create it on the Setup tab.`);
    lists.add(s.Grade);
    return { method: "POST", url: itemsUrl(marksListName(s.Grade)), body: { fields: {
      Title: `${s.CalledName || s.FullName} – ${subject}`, StudentID: id, FullName: s.FullName, CalledName: s.CalledName || "",
      Subject: subject, SubjectType: type || "I", ClassLevel: level, ClassGrade: g, ...termP(), Submitted: false, Concern: false, TeacherName: S.meName } } };
  });
  const res = await batch(reqs);
  const bad = batchFailures(res);
  await Promise.all([...lists].map((x) => loadMarks(x)));
  if (bad.length) throw new Error(`${bad.length} of ${reqs.length} bobaes could not be added (${bad[0]?.body?.error?.message || "unknown error"}). Open the class and use "Add bobaes" to retry.`);
}

// ── Marks entry ──────────────────────────────────────────────
function viewEntry(main) {
  const { grade, subject, level, by } = S.cls;   // grade = the class grade
  const rows = allMarks().filter((r) => r.by === by && classGradeOf(r) === grade && r.f.Subject === subject && (r.f.ClassLevel || "") === level)
    .sort((a, b) => (a.list !== grade) - (b.list !== grade) || (a.f.FullName || "").localeCompare(b.f.FullName || ""));
  const mine = by === S.me;
  const submitted = rows.length > 0 && rows.every((r) => r.f.Submitted === true);
  const advisesSome = rows.some((r) => canAdvise(r.list)) || canAdvise(grade);
  const supervisor = advisesSome && !mine;
  // Per row: the teacher (until submitted), an admin, or the advisor of that bobae's own grade can edit.
  const rowEditable = (r) => (mine && !submitted) || isAdmin() || (!mine && canAdvise(r.list));
  const editable = rows.some(rowEditable) || (mine && !submitted);
  const teacher = rows[0] ? (rows[0].byName || rows[0].f.TeacherName) : "";
  const scale = P().behaviourScale;
  const inClass = new Set(rows.map((r) => r.f.StudentID));
  const missingIds = rosterFor(grade).filter((s) => !inClass.has(s.f.Title));
  const listUrl = (r) => itemsUrl(marksListName(r.list));
  const showMidCol = !isMidterm();
  const dispSubj = subjectDisplay({ Subject: subject, ClassLevel: level });
  const isCamGrade = (g) => /^G1[0-2]\b/i.test(String(g || "").trim());
  const isCamSubject = /^(?:igcse|ig|as|a2|a[- ]?level)\b|\b(?:igcse|as|a2|a[- ]?level|pure\s+math|probability\s+and\s+statistics|cambridge)\b/i.test(dispSubj);
  const showNoExamCol = !isMidterm() && isCamSubject && (isCamGrade(grade) || rows.some((r) => isCamGrade(r.list)));
  const midByStudent = new Map();
  if (showMidCol) {
    const midCandidates = allMidMarks().filter((m) => m.f.Subject === subject);
    for (const r of rows) {
      const sid = r.f.StudentID;
      const matches = midCandidates.filter((m) => m.f.StudentID === sid);
      const best = matches.find((m) => m.by === by && (m.f.ClassLevel || "") === level)
        || matches.find((m) => (m.f.ClassLevel || "") === level)
        || matches[0] || null;
      if (best) midByStudent.set(sid, best);
    }
  }
  main.innerHTML = `
    <p><a href="#" id="back">← Back</a></p>
    <h1>${esc(grade)} · ${esc(dispSubj)}</h1>
    <p class="lede"><span class="badge info">${esc(termLabel())}</span> ${mine ? "Your class" : "Teacher: " + esc(teacher)} · ${rows.length} bobaes · ${submitted ? `<span class="badge ok">Submitted</span>` : `<span class="badge warn">Not submitted</span>`}</p>
    <div id="flash"></div>
    ${submitted && mine && !isAdmin() ? notice("ok", "Submitted to the advisor. To change something, ask your grade advisor to reopen it.") : ""}
    ${supervisor ? notice("warn", "You are editing another teacher's class as advisor. Changes are logged in SharePoint version history.") : ""}
    <div class="legend"><b>Behaviour:</b> ${scale.map((b) => `<span>${b.value} = ${esc(b.label)}</span>`).join("")}<span>· Score 60–100 — 60 is the pass mark</span><span>· ⚑ = ${isMidterm() ? "the advisor should raise this at the parent meeting" : "flag a concern for the advisor"}</span>${showNoExamCol ? `<span>· <b>No Exam¹</b> = completed Cambridge syllabus without sitting the external exam (adds superscript ¹ on Official Transcript)</span>` : ""}</div>
    <div class="table-wrap"><table class="entry">
      <thead><tr><th>#</th><th>Bobae</th>${showMidCol ? `<th class="num" title="Midterm score from ${esc(P().semester)} ${esc(P().academicYear)} (read-only)">Midterm</th>` : ""}<th class="num">Score <span class="small muted">(Schoology score)</span></th>${showMidCol ? `<th title="Midterm behaviour from ${esc(P().semester)} ${esc(P().academicYear)} (read-only)">Midterm beh.</th>` : ""}<th>Behaviour</th><th>Remark (optional, max ${P().remarkMaxLength})</th><th class="center" title="Flag a concern for the advisor">⚑ Flag</th>${showNoExamCol ? `<th class="center" title="Tick if bobae completed the Cambridge syllabus without sitting the external Cambridge exam (prints superscript ¹ on transcript)">No Exam¹</th>` : ""}<th></th>${editable && (mine || isAdmin()) ? "<th></th>" : ""}</tr></thead>
      <tbody>
      ${rows.map((r, i) => {
        const mid = showMidCol ? midByStudent.get(r.f.StudentID) : null;
        const midVal = mid && !blank(mid.f.Score) ? esc(mid.f.Score) : "–";
        const midBehVal = mid && !blank(mid.f.Behaviour) ? esc(behLabel(mid.f.Behaviour)) : "–";
        const midTip = mid
          ? `Midterm: ${blank(mid.f.Score) ? "blank" : mid.f.Score}${!blank(mid.f.Behaviour) ? ` · Behaviour ${behLabel(mid.f.Behaviour)}` : ""}${mid.f.Remark ? ` — ${mid.f.Remark}` : ""}`
          : "No Midterm mark recorded for this subject";
        const rowCanNoExam = showNoExamCol && isCamGrade(r.list);
        return `
        <tr data-i="${i}">
          <td class="muted">${i + 1}</td>
          <td><div class="who-cell">${photo(r.f.StudentID, 32)}<div><b>${esc(r.f.CalledName || r.f.FullName)}</b>${r.list !== grade ? ` <span class="badge info" title="Belongs to ${esc(r.list)}; this mark goes on their ${esc(r.list)} report card">${esc(r.list)}</span>` : ""}<div class="small muted">${esc(r.f.FullName)} · ${esc(r.f.StudentID)}</div></div></div></td>
          ${showMidCol ? `<td class="num muted" style="font-variant-numeric:tabular-nums" title="${esc(midTip)}">${midVal}${mid?.f.Concern ? ` <span style="color:var(--bad)" title="Midterm concern flagged">⚑</span>` : ""}</td>` : ""}
          <td class="num"><input class="score" inputmode="decimal" autocomplete="off" value="${blank(r.f.Score) ? "" : esc(r.f.Score)}" ${rowEditable(r) ? "" : "disabled"} aria-label="Score for ${esc(r.f.FullName)}"></td>
          ${showMidCol ? `<td class="small muted" style="white-space:nowrap;font-variant-numeric:tabular-nums" title="${esc(midTip)}">${midBehVal}</td>` : ""}
          <td><select class="beh" ${rowEditable(r) ? "" : "disabled"} aria-label="Behaviour for ${esc(r.f.FullName)}"><option value=""></option>${scale.map((b) => `<option value="${b.value}" ${Number(r.f.Behaviour) === b.value ? "selected" : ""}>${b.value} – ${esc(b.label)}</option>`).join("")}</select></td>
          <td><textarea class="remark" maxlength="${P().remarkMaxLength}" ${rowEditable(r) ? "" : "disabled"} aria-label="Remark for ${esc(r.f.FullName)}">${esc(r.f.Remark || "")}</textarea></td>
          <td class="center"><input type="checkbox" class="concern" ${r.f.Concern ? "checked" : ""} ${rowEditable(r) ? "" : "disabled"} aria-label="Flag a concern about ${esc(r.f.FullName)} for the advisor"></td>
          ${showNoExamCol ? `<td class="center">${rowCanNoExam ? `<input type="checkbox" class="noexam" ${r.f.NoCambridgeExam ? "checked" : ""} ${rowEditable(r) ? "" : "disabled"} aria-label="Did not sit external Cambridge exam for ${esc(r.f.FullName)}" title="Tick if bobae did not sit the external Cambridge exam (adds superscript ¹ on transcript)">` : `<span class="muted">–</span>`}</td>` : ""}
          <td class="rowstate"></td>
          ${editable && (mine || isAdmin()) ? `<td>${rowEditable(r) ? `<button class="btn small danger rm" title="Remove this bobae from the class">✕</button>` : ""}</td>` : ""}
        </tr>`;
      }).join("")}
      </tbody></table></div>
    ${editable && !mine && isAdmin() ? notice("", `To add a bobae, ask ${esc(rows[0]?.byName || rows[0]?.f.TeacherName || "the teacher")} to use <b>Add bobaes</b> on this page. A row belongs to whoever creates it, so one added by you would start a separate class under your name that the teacher can't edit.`) : ""}
    ${editable && mine ? `
      <details class="card"><summary>Add bobaes${missingIds.length ? ` (${missingIds.length} in ${esc(grade)} not in this class)` : ""}, or bobaes from other grades</summary>
        ${missingIds.length ? `<div class="grid" style="margin-top:10px">${missingIds.map((s) => `<label class="stu-pick"><input type="checkbox" class="addStu" value="${esc(s.f.Title)}">${photo(s.f.Title, 32)}<span><b>${esc(s.f.CalledName || s.f.FullName)}</b><span class="muted small" style="display:block">${esc(s.f.FullName)}</span></span></label>`).join("")}</div>` : ""}
        <h3 style="margin-top:14px">From other grades</h3><div id="addOther"></div>
        <p><button class="btn" id="addStudents">Add selected</button></p>
      </details>` : ""}
    <div class="sticky-actions">
      ${mine && !submitted ? `<button class="btn primary" id="submit">Submit to advisor</button>` : ""}
      ${submitted && advisesSome ? `<button class="btn" id="reopen">Reopen for the teacher</button>` : ""}
      ${rows.length && ((mine && !submitted) || isAdmin()) ? `<button class="btn danger" id="delClass" style="margin-left:auto">Delete this class</button>` : ""}
      <span class="small muted" id="progress"></span>
    </div>`;
  $("#back").onclick = (e) => { e.preventDefault(); go(S.back); };
  const progress = () => {
    const n = rows.filter((r) => !blank(r.f.Score) && !blank(r.f.Behaviour)).length;
    $("#progress").textContent = `${n} of ${rows.length} complete · saves automatically`;
  };
  progress();
  // Rows are matched by position, never by item id alone: guests' rows live in other grade lists, and item ids
  // repeat across lists (G3 #41 and G4 #41 are different bobaes).
  for (const tr of $$("tbody tr[data-i]", main)) {
    const r = rows[Number(tr.dataset.i)];
    const state = $(".rowstate", tr);
    // A change that failed is kept and sent again with the row's next save, so it's never silently lost.
    let unsaved = {};
    const save = async (fields) => {
      const send = { ...unsaved, ...fields };
      state.className = "rowstate"; state.textContent = "Saving…";
      try {
        await graph("PATCH", `${listUrl(r)}/${r.id}/fields`, send);
        Object.keys(send).forEach((k) => { if (unsaved[k] === send[k]) delete unsaved[k]; });
        Object.assign(r.f, send); progress();
        if (Object.keys(unsaved).length) { state.className = "rowstate err"; state.textContent = "Part not saved"; }
        else { state.textContent = "Saved ✓"; state.title = ""; }
      } catch (e) {
        const msg = String(e && e.message || "");
        if ("NoCambridgeExam" in fields && /NoCambridgeExam|not recognized|does not exist|invalidRequest/i.test(msg)) {
          delete unsaved.NoCambridgeExam;
          const cb = $(".noexam", tr);
          if (cb) cb.checked = !!r.f.NoCambridgeExam;
          state.className = "rowstate err"; state.textContent = "Column missing"; state.title = msg;
          flash("warn", `Couldn't save "No Exam¹" for ${r.f.FullName}: ask ICT to run Setup → Step 1 once to add the NoCambridgeExam column. Score, Behaviour, and Remarks still save normally.`);
          return;
        }
        Object.assign(unsaved, fields);
        state.className = "rowstate err"; state.textContent = "Not saved"; state.title = msg;
        flash("error", `Couldn't save ${r.f.FullName}: ${msg}. Change anything on the row to try again.`);
      }
    };
    const score = $(".score", tr), beh = $(".beh", tr), rem = $(".remark", tr);
    score.onchange = () => {
      const t = score.value.trim();
      if (t === "") { score.classList.remove("invalid"); return save({ Score: null }); }
      const n = Number(t);
      if (!Number.isFinite(n) || n < 60 || n > 100) { score.classList.add("invalid"); state.className = "rowstate err"; state.textContent = "60–100 (pass mark)"; return; }
      score.classList.remove("invalid"); score.value = roundScore(n); save({ Score: roundScore(n) });
    };
    score.onkeydown = (e) => {
      if (e.key === "Enter" || e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        const sib = e.key === "ArrowUp" ? tr.previousElementSibling : tr.nextElementSibling;
        if (sib) $(".score", sib).focus();
      }
    };
    beh.onchange = () => save({ Behaviour: beh.value ? Number(beh.value) : null });
    rem.onchange = () => save({ Remark: rem.value.trim() });
    const con = $(".concern", tr);
    con.onchange = () => save({ Concern: con.checked });
    const noEx = $(".noexam", tr);
    if (noEx) noEx.onchange = () => save({ NoCambridgeExam: noEx.checked });
    const rm = $(".rm", tr);
    if (rm) rm.onclick = async () => {
      if (!confirm(`Remove ${r.f.FullName} from this class? Their score and remark for this subject will be deleted.`)) return;
      try { await graph("DELETE", `${listUrl(r)}/${r.id}`); await loadMarks(r.list); render(); }
      catch (e) { flash("error", e.message); }
    };
  }
  const sub = $("#submit");
  if (sub) sub.onclick = async () => {
    const missing = rows.filter((r) => blank(r.f.Score) || blank(r.f.Behaviour));
    if (missing.length && !confirm(`${missing.length} bobae(s) still have no score or behaviour:\n${missing.slice(0, 8).map((r) => "• " + r.f.FullName).join("\n")}${missing.length > 8 ? "\n…" : ""}\n\nSubmit anyway?`)) return;
    if (!missing.length && !confirm("Submit this class to the advisor? You won't be able to edit it afterwards unless the advisor reopens it.")) return;
    await setSubmitted(rows, true);
  };
  const ro = $("#reopen");
  if (ro) ro.onclick = () => setSubmitted(rows.filter((r) => isAdmin() || canAdvise(r.list)), false);
  // Created by mistake: the teacher (before submitting) or an admin removes the whole class.
  // Deleted rows go to the SharePoint recycle bin, so ICT can restore them if needed.
  const dc = $("#delClass");
  if (dc) dc.onclick = async () => {
    const filled = rows.filter((r) => !blank(r.f.Score) || (r.f.Remark || "").trim()).length;
    if (!confirm(`Delete ${grade} ${subjectDisplay({ Subject: subject, ClassLevel: level })}${mine ? "" : ` (${teacher})`}?\n\nThis removes all ${rows.length} bobaes from the class${filled ? `, including ${filled} entered mark${filled > 1 ? "s" : ""} and remarks` : ""}. ICT can restore it from the SharePoint recycle bin if needed.`)) return;
    dc.disabled = true; dc.textContent = "Deleting…";
    const res = await batch(rows.map((r) => ({ method: "DELETE", url: `${listUrl(r)}/${r.id}` })));
    const bad = batchFailures(res);
    await Promise.all([...new Set(rows.map((r) => r.list))].map((x) => loadMarks(x)));
    if (bad.length) { render(); return flash("error", `${bad.length} of ${rows.length} rows could not be deleted: ${bad[0]?.body?.error?.message || ""}`); }
    go(S.back || "classes"); flash("ok", `Deleted ${grade} ${subject}.`);
  };
  const guests = new Set();
  const ao = $("#addOther"); if (ao) otherGradePicker(ao, grade, inClass, guests, () => {});
  const add = $("#addStudents");
  if (add) add.onclick = async () => {
    const ids = [...$$(".addStu:checked").map((c) => c.value), ...guests];
    if (!ids.length) return;
    const t = rows[0] ? rows[0].f.SubjectType : (S.subjects.find((s) => s.f.Grade === grade && s.f.Title === subject)?.f.SubjectType || "I");
    try { await createRows(grade, subject, t, level, ids); render(); } catch (e) { flash("error", e.message); }
  };
}
async function setSubmitted(rows, value) {
  const res = await batch(rows.map((r) => ({ method: "PATCH", url: `${itemsUrl(marksListName(r.list))}/${r.id}/fields`, body: { Submitted: value } })));
  const bad = batchFailures(res);
  await Promise.all([...new Set(rows.map((r) => r.list))].map((g) => loadMarks(g)));
  render();
  if (bad.length) flash("error", `${bad.length} rows could not be updated: ${bad[0]?.body?.error?.message || ""}`);
  else flash("ok", value ? "Submitted to the advisor." : "Reopened. The teacher can edit again.");
}

// ── Advisor view ─────────────────────────────────────────────
function viewDept(main) {
  const d = deptCfg();
  if (!d) return (main.innerHTML = `<p class="muted">Not available.</p>`);
  const grades = (d.grades || []).filter((g) => P().grades.includes(g));
  const sel = S.deptGrade && grades.includes(S.deptGrade) ? S.deptGrade : "";
  const gs = sel ? [sel] : grades;
  const bands = P().scoreBands || [], cut = (bands[bands.length - 2] || { min: 60 }).min, lowLabel = (bands[bands.length - 1] || {}).label || "Needs support";
  const order = (g) => P().grades.indexOf(g);
  const classes = groupClasses(allMarks().filter((r) => gs.includes(classGradeOf(r)) && deptMatch(d, r.f.Subject)))
    .sort((a, b) => order(a.grade) - order(b.grade) || a.subject.localeCompare(b.subject) || a.level.localeCompare(b.level));
  const notStarted = S.subjects.filter((s) => gs.includes(s.f.Grade) && s.f.PrintsOnCard !== false && deptMatch(d, s.f.Title) && !classes.some((c) => c.grade === s.f.Grade && c.subject === s.f.Title))
    .sort((a, b) => order(a.f.Grade) - order(b.f.Grade));
  const stat = (c) => { const v = c.rows.filter((r) => !blank(r.f.Score)).map((r) => Number(r.f.Score));
    return { n: v.length, avg: v.length ? Math.round(v.reduce((a, b) => a + b, 0) / v.length) : null, low: v.filter((x) => x < cut).length }; };
  main.innerHTML = `
    <h1>${esc(d.name)} department</h1>
    <p class="lede"><span class="badge info">${esc(termLabel())}</span> Every ${esc(d.name)} class in the upper school, read only. Open a class to see its marks and remarks.</p>
    <div class="row" style="margin-bottom:12px">
      <label style="max-width:200px"><span>Grade</span><select id="deptGrade"><option value="">All upper school</option>${grades.map((g) => `<option ${g === sel ? "selected" : ""}>${esc(g)}</option>`).join("")}</select></label>
    </div>
    <div class="stats">
      <div class="stat"><div class="k">Classes</div><div class="v">${classes.length}</div></div>
      <div class="stat"><div class="k">Submitted</div><div class="v">${classes.filter((c) => c.submitted).length} / ${classes.length}</div></div>
      <div class="stat"><div class="k">No class yet</div><div class="v">${notStarted.length}</div></div>
    </div>
    <div class="table-wrap"><table>
      <thead><tr><th>Grade</th><th>Subject</th><th>Teacher</th><th class="num">Bobaes</th><th>Progress</th><th class="num">Average</th><th class="num">${esc(lowLabel)}</th><th></th></tr></thead>
      <tbody>
        ${classes.map((c, i) => { const t = stat(c); return `<tr><td>${esc(c.grade)}</td><td>${esc(subjectDisplay({ Subject: c.subject, ClassLevel: c.level }))}</td><td>${esc(c.byName)}</td>
          <td class="num">${c.total}</td><td>${statusBadge(c)}</td><td class="num">${t.avg === null ? "–" : t.avg + "%"}</td><td class="num">${t.n ? t.low : "–"}</td>
          <td><button class="btn small" data-open="${i}">Open</button></td></tr>`; }).join("")}
        ${notStarted.map((s) => `<tr><td>${esc(s.f.Grade)}</td><td>${esc(s.f.Title)}</td><td class="muted">${esc(s.f.Teacher || "–")}</td><td></td><td><span class="badge bad">No class created</span></td><td></td><td></td><td></td></tr>`).join("")}
        ${!classes.length && !notStarted.length ? `<tr><td colspan="8" class="muted">No ${esc(d.name)} classes yet.</td></tr>` : ""}
      </tbody></table></div>`;
  $("#deptGrade").onchange = (e) => { S.deptGrade = e.target.value; render(); };
  $$("[data-open]").forEach((b) => (b.onclick = () => { const c = classes[Number(b.dataset.open)]; openClass(c.grade, c.subject, c.level, c.by, "dept"); }));
}
// ── Transcripts (lazy-loaded Transcript Studio) ──
const trGradeNum = (g) => { const m = /^G(\d+)/.exec(g || ""); return m ? Number(m[1]) : null; };
const trSem = (v) => (/^(s?1|fall)$/i.test(String(v).trim()) ? 1 : /^(s?2|spring)$/i.test(String(v).trim()) ? 2 : null);

function viewTranscript(main) {
  if (!canTranscript()) return (main.innerHTML = `<p class="muted">Not available.</p>`);
  if (typeof viewTranscriptStudio === "function") return viewTranscriptStudio(main);
  main.innerHTML = `<div class="center muted">Loading High School Transcripts…</div>`;
  loadTranscriptStudio()
    .then(() => { if (S.tab === "transcript") viewTranscriptStudio(main); })
    .catch((e) => { if (S.tab === "transcript") main.innerHTML = notice("error", esc(e.message || "Couldn't load Transcript Studio.")); });
}
function viewStudents(main) {
  if (!canStudentAdmin()) return (main.innerHTML = `<p class="muted">Not available.</p>`);
  if (typeof viewStudentAdmin === "function") return viewStudentAdmin(main);
  main.innerHTML = `<div class="center muted">Loading Bobae Administration…</div>`;
  loadStudentAdmin()
    .then(() => { if (S.tab === "students") viewStudentAdmin(main); })
    .catch((e) => { if (S.tab === "students") main.innerHTML = notice("error", esc(e.message || "Couldn't load Bobae Administration.")); });
}
function viewAdvisor(main) {
  const grades = viewGrades();
  if (!S.advGrade || !grades.includes(S.advGrade)) S.advGrade = grades[0] || "";
  const g = S.advGrade;
  const canToggleMid = !isMidterm();
  const viewingMid = canToggleMid && S.advPeriod === "Midterm";
  const rows = (viewingMid ? (S.midMarks || {})[g] : S.marks[g]) || [];
  const commentsPool = viewingMid ? (S.midComments || []) : S.comments;
  const classes = groupClasses(rows).sort((a, b) => a.subject.localeCompare(b.subject));
  const expected = S.subjects.filter((s) => s.f.Grade === g && s.f.PrintsOnCard !== false);
  const notStarted = expected.filter((s) => !classes.some((c) => c.subject === s.f.Title));
  const roster = rosterFor(g);
  const subjCols = [...new Set([...expected.map((s) => s.f.Title), ...classes.map((c) => c.subject)])];
  const commentFor = (id) => commentsPool.find((c) => c.f.StudentID === id && c.f.Grade === g);
  const canComment = !viewingMid && canAdvise(g);
  const onlyMine = rows.length > 0 && rows.every((r) => r.by === S.me) && !isAdmin();
  const openMidClass = viewingMid && S.advMidOpen ? classes.find((c) => `${c.grade}|${c.subject}|${c.level}|${c.by}` === S.advMidOpen) : null;
  const openMidRows = openMidClass
    ? rows.filter((r) => r.by === openMidClass.by && classGradeOf(r) === openMidClass.grade && r.f.Subject === openMidClass.subject && (r.f.ClassLevel || "") === openMidClass.level)
      .sort((a, b) => (a.f.FullName || "").localeCompare(b.f.FullName || ""))
    : [];
  const periodText = viewingMid ? `${P().semester} ${P().academicYear} · Midterm (read-only)` : termLabel();
  main.innerHTML = `
    <h1>Advisor view</h1>
    <div class="row" style="margin-bottom:12px; align-items:flex-end">
      <label style="max-width:180px"><span>Grade</span><select id="advGrade">${grades.map((x) => `<option ${x === g ? "selected" : ""}>${esc(x)}</option>`).join("")}</select></label>
      ${canToggleMid ? `<div style="padding-bottom:2px"><div class="flow-seg" role="tablist" aria-label="Reporting period">
        <button type="button" role="tab" data-advp="Final" aria-selected="${!viewingMid}">Final (current)</button>
        <button type="button" role="tab" data-advp="Midterm" aria-selected="${viewingMid}">Midterm (read-only)</button>
      </div></div>` : ""}
      <div class="muted small" style="padding-bottom:8px">Advisor: ${esc(advisorName(g) || "not set")} · <span class="badge ${viewingMid ? "warn" : "info"}">${esc(periodText)}</span></div>
      <button class="btn primary" id="toPtc" style="margin-left:auto">${viewingMid ? "Midterm PTC sheets for" : isMidterm() ? "PTC sheets for" : "Bobae summaries for"} ${esc(g)} →</button>
    </div>
    <div id="flash"></div>
    ${viewingMid ? notice("info", `Viewing <b>Midterm (read-only)</b> scores and notes for ${esc(P().semester)} ${esc(P().academicYear)}. Switch back to <b>Final (current)</b> to edit comments or open live classes.`) : ""}
    ${onlyMine ? notice("warn", "You can only see your own classes in this grade. Ask ICT to give you advisor access in Setup → Permissions.") : ""}
    <div class="stats">
      <div class="stat"><div class="k">Subjects submitted</div><div class="v">${classes.filter((c) => c.submitted).length} / ${Math.max(expected.length, classes.length)}</div></div>
      <div class="stat"><div class="k">Not started</div><div class="v">${notStarted.length}</div></div>
      <div class="stat"><div class="k">Bobaes</div><div class="v">${roster.length}</div></div>
      <div class="stat"><div class="k">⚑ Concerns flagged</div><div class="v">${rows.filter((r) => r.f.Concern).length}</div></div>
      <div class="stat"><div class="k">${isMidterm() || viewingMid ? "PTC notes written" : "Advisor comments written"}</div><div class="v">${roster.filter((s) => (commentFor(s.f.Title)?.f.Comment || "").trim()).length} / ${roster.length}</div></div>
    </div>
    <h2>Subjects${viewingMid ? " (Midterm)" : ""}</h2>
    <div class="table-wrap"><table>
      <thead><tr><th>Subject</th><th>Teacher</th><th>Progress</th><th></th></tr></thead>
      <tbody>
        ${classes.map((c, i) => {
          const ck = `${c.grade}|${c.subject}|${c.level}|${c.by}`;
          const isOpen = viewingMid && S.advMidOpen === ck;
          return `<tr><td>${esc(subjectDisplay({ Subject: c.subject, ClassLevel: c.level }))}${c.grade !== g ? ` <span class="badge info" title="These ${esc(g)} bobaes sit in a ${esc(c.grade)} class">in ${esc(c.grade)} class</span>` : ""}</td><td>${esc(c.byName)}</td><td>${statusBadge(c)}</td><td>${viewingMid
            ? `<button class="btn small" data-midview="${esc(ck)}">${isOpen ? "Hide marks" : "View marks"}</button>`
            : `<button class="btn small" data-open="${i}">Open</button>`}</td></tr>`;
        }).join("")}
        ${notStarted.map((s) => `<tr><td>${esc(s.f.Title)}</td><td class="muted">${esc(s.f.Teacher || "—")}</td><td><span class="badge bad">No class created</span></td><td></td></tr>`).join("")}
        ${!classes.length && !notStarted.length ? `<tr><td colspan="4" class="muted">No subjects yet.</td></tr>` : ""}
      </tbody></table></div>
    ${openMidClass ? `
      <div class="card" style="margin-top:12px">
        <div class="row" style="justify-content:space-between; align-items:center; margin-bottom:8px">
          <h3 style="margin:0">${esc(g)} · ${esc(subjectDisplay({ Subject: openMidClass.subject, ClassLevel: openMidClass.level }))} — Midterm scores <span class="small muted">(${esc(openMidClass.byName)}, read-only)</span></h3>
          <button type="button" class="btn small" id="closeMidView">Close</button>
        </div>
        <div class="table-wrap"><table>
          <thead><tr><th>#</th><th>Bobae</th><th class="num">Midterm Score</th><th>Behaviour</th><th>Remark</th><th class="center">⚑</th></tr></thead>
          <tbody>${openMidRows.map((r, i) => `<tr>
            <td class="muted">${i + 1}</td>
            <td><b>${esc(r.f.CalledName || r.f.FullName)}</b> <span class="small muted">${esc(r.f.FullName)}</span></td>
            <td class="num" style="font-variant-numeric:tabular-nums"><b>${blank(r.f.Score) ? "–" : esc(r.f.Score)}</b></td>
            <td class="small">${blank(r.f.Behaviour) ? "–" : esc(behLabel(r.f.Behaviour))}</td>
            <td class="small">${esc(r.f.Remark || "")}</td>
            <td class="center">${r.f.Concern ? `<span style="color:var(--bad)">⚑</span>` : ""}</td>
          </tr>`).join("")}</tbody>
        </table></div>
      </div>` : ""}
    <h2>Marks overview${viewingMid ? " (Midterm)" : ""}</h2>
    <p class="small muted">Score / behaviour. Highlighted cells are in a class but not yet filled in. Hover a cell to read the teacher's remark.</p>
    <div class="table-wrap"><table class="matrix">
      <thead><tr><th class="sticky">Bobae</th>${subjCols.map((s) => `<th class="subj">${esc(s)}</th>`).join("")}</tr></thead>
      <tbody>${roster.map((s) => `<tr><td class="sticky"><b>${esc(s.f.CalledName || s.f.FullName)}</b><div class="small muted">${esc(s.f.FullName)}</div></td>${subjCols.map((sub) => {
        const r = rows.find((x) => x.f.StudentID === s.f.Title && x.f.Subject === sub);
        if (!r) return `<td class="cell muted">·</td>`;
        const miss = blank(r.f.Score) || blank(r.f.Behaviour);
        return `<td class="cell ${miss ? "missing" : ""}" title="${esc(r.byName)}${r.f.Remark ? " — " + esc(r.f.Remark) : ""}">${blank(r.f.Score) ? "–" : esc(r.f.Score)} / ${blank(r.f.Behaviour) ? "–" : esc(r.f.Behaviour)}${r.f.Concern ? ` <span style="color:var(--bad)" title="Concern flagged">⚑</span>` : ""}</td>`;
      }).join("")}</tr>`).join("")}</tbody></table></div>
    <h2>${isMidterm() || viewingMid ? "PTC notes" : "Advisor comments"}${viewingMid ? " (Midterm, read-only)" : ""}</h2>
    <p class="small muted">${!canComment ? "Read only." : isMidterm()
      ? "Optional, one per bobae. It prints at the top of their PTC sheet, e.g. \"Promoted from ESL to regular classes this semester\". Saves when you leave the box."
      : "One comment per bobae. It prints in the teacher's comments box on page 1 of the report card. Saves when you leave the box."}</p>
    <div class="table-wrap"><table>
      <thead><tr><th style="width:220px">Bobae</th><th>Comment</th><th></th></tr></thead>
      <tbody>${roster.map((s) => { const c = commentFor(s.f.Title); return `
        <tr data-sid="${esc(s.f.Title)}"><td><div class="who-cell">${photo(s.f.Title, 40)}<div><b>${esc(s.f.CalledName || s.f.FullName)}</b><div class="small muted">${esc(s.f.FullName)}</div></div></div></td>
        <td><textarea class="cmt" rows="3" maxlength="1200" ${canComment ? "" : "disabled"}>${esc(c?.f.Comment || "")}</textarea></td>
        <td class="rowstate"></td></tr>`; }).join("")}</tbody></table></div>
    ${(() => {
      const gAw = S.awards.filter((a) => a.f.Grade === g && !a.f.Points && a.f.CertificateType !== "Service Points")
        .sort((a, b) => (a.f.FullName || "").localeCompare(b.f.FullName || "") || (a.f.AwardName || "").localeCompare(b.f.AwardName || ""));
      const canVerifyAny = gAw.some((a) => canVerifyAward(a) && !a.f.Verified);
      return `
        <div class="row" style="align-items:center;justify-content:space-between;margin-top:20px">
          <h2 style="margin:0">Grade ${esc(g)} awards &amp; verification <span class="small muted">(${gAw.length})</span></h2>
          ${canVerifyAny ? `<button type="button" class="btn small primary" id="advVerifyAll">Verify all unverified (${gAw.filter((a) => canVerifyAward(a) && !a.f.Verified).length})</button>` : ""}
        </div>
        <p class="small muted" style="margin-top:4px">Class advisors, HoDs, Section Heads, and the Principal verify awards here (Admin does not verify awards).</p>
        <div class="table-wrap"><table>
          <thead><tr><th class="center" style="width:76px">Verified</th><th>Bobae</th><th>Award</th><th>Certificate</th><th>Given by</th></tr></thead>
          <tbody>${gAw.map((a) => `<tr data-adv-aw="${esc(a.id)}">
            <td class="center">${canVerifyAward(a)
              ? `<input type="checkbox" class="advAwVer" ${a.f.Verified ? "checked" : ""} title="${a.f.Verified && a.f.VerifiedBy ? `Verified by ${esc(a.f.VerifiedBy)}` : "Tick to verify"}">`
              : a.f.Verified ? `<span class="badge ok" title="Verified by ${esc(a.f.VerifiedBy || "")}">✓</span>` : `<span class="small muted">Pending</span>`}</td>
            <td><b>${esc(a.f.CalledName || a.f.FullName)}</b> <span class="small muted">${esc(a.f.FullName)}</span></td>
            <td>${esc(a.f.AwardName)}${a.f.Detail ? `<div class="small muted">${esc(a.f.Detail)}</div>` : ""}<div class="small muted">${esc(a.f.Category || "")}</div></td>
            <td class="small">${esc(a.f.CertificateType || "")}</td>
            <td class="small">${esc(a.byName || a.f.AwardedBy || "")}</td>
          </tr>`).join("") || `<tr><td colspan="5" class="muted">No certificate awards entered for ${esc(g)} yet.</td></tr>`}</tbody>
        </table></div>`;
    })()}`;
  $("#advGrade").onchange = (e) => { S.advGrade = e.target.value; S.advMidOpen = ""; render(); };
  $$("[data-advp]", main).forEach((b) => (b.onclick = () => { S.advPeriod = b.dataset.advp === "Midterm" ? "Midterm" : ""; S.advMidOpen = ""; render(); }));
  const ptcBtn = $("#toPtc"); if (ptcBtn) ptcBtn.onclick = () => go("ptc");
  $$("[data-open]").forEach((b) => (b.onclick = () => { const c = classes[+b.dataset.open]; openClass(c.grade, c.subject, c.level, c.by, "advisor"); }));
  $$("[data-midview]").forEach((b) => (b.onclick = () => { S.advMidOpen = S.advMidOpen === b.dataset.midview ? "" : b.dataset.midview; render(); }));
  const closeMid = $("#closeMidView"); if (closeMid) closeMid.onclick = () => { S.advMidOpen = ""; render(); };
  const setAdvAwVer = async (ids, on) => {
    const res = await batch(ids.map((id) => ({ method: "PATCH", url: `${itemsUrl(L.awards)}/${id}/fields`, body: { Verified: on, VerifiedBy: on ? S.meName : "" } })));
    const bad = batchFailures(res);
    for (const id of ids) { const a = S.awards.find((x) => x.id === id); if (a) { a.f.Verified = on; a.f.VerifiedBy = on ? S.meName : ""; } }
    return bad.length;
  };
  $$(".advAwVer", main).forEach((cb) => (cb.onchange = async () => {
    const id = cb.closest("tr").dataset.advAw;
    try { const bad = await setAdvAwVer([id], cb.checked); if (bad) throw new Error("Not saved"); render(); }
    catch (e) { cb.checked = !cb.checked; flash("error", "Could not save verification — ask ICT to re-run Setup → 4 - Permissions."); }
  }));
  const advVerAll = $("#advVerifyAll");
  if (advVerAll) advVerAll.onclick = async () => {
    const ids = S.awards.filter((a) => a.f.Grade === g && !a.f.Points && a.f.CertificateType !== "Service Points" && canVerifyAward(a) && !a.f.Verified).map((a) => a.id);
    if (!ids.length || !confirm(`Verify ${ids.length} award${ids.length > 1 ? "s" : ""} for ${g}?`)) return;
    advVerAll.disabled = true; advVerAll.textContent = "Saving…";
    try { const bad = await setAdvAwVer(ids, true); render(); flash(bad ? "error" : "ok", bad ? `${bad} could not be saved.` : `Verified ${ids.length} award${ids.length > 1 ? "s" : ""} for ${g}.`); }
    catch (e) { flash("error", e.message); advVerAll.disabled = false; }
  };
  if (canComment) {
    for (const tr of $$("tr[data-sid]", main)) {
      const ta = $(".cmt", tr), state = $(".rowstate", tr), sid = tr.dataset.sid;
      ta.onchange = () => saveComment(g, sid, ta.value, state);
    }
  }
}
// Advisor comment for one bobae: update their row for this period, or create it. Shows progress in `state`.
async function saveComment(g, sid, value, state) {
  state.className = "rowstate"; state.textContent = "Saving…";
  try {
    const c = S.comments.find((x) => x.f.StudentID === sid && x.f.Grade === g), text = value.trim();
    if (c) { await graph("PATCH", `${itemsUrl(L.comments)}/${c.id}/fields`, { Comment: text }); c.f.Comment = text; c.modified = new Date().toISOString(); }
    else {
      const st = studentById(sid).f;
      const it = await graph("POST", itemsUrl(L.comments), { fields: { Title: `${st.FullName} (${g})`, StudentID: sid, Grade: g, ...termP(), Comment: text } });
      S.comments.push(norm(it));
    }
    state.textContent = "Saved ✓";
  } catch (e) { state.className = "rowstate err"; state.textContent = "Not saved"; flash("error", e.message); }
}

// ── Principal review: every grade at a glance, corrections, and the go-ahead for report cards ──
// Go-aheads live in the "approvals" item of Reporting Settings, keyed by year|semester|period, then grade.
const approvalKey = () => `${P().academicYear}|${P().semester}|${P().period}`;
const approvalFor = (g) => (S.approvals[approvalKey()] || {})[g] || null;
// Latest change to anything that prints on this grade's report cards (marks, comments, awards).
function lastChange(g) {
  const ids = new Set(rosterFor(g).map((s) => s.f.Title));
  const items = [...(S.marks[g] || []), ...S.comments.filter((c) => c.f.Grade === g), ...S.awards.filter((a) => ids.has(a.f.StudentID))];
  return items.reduce((m, x) => (x.modified && x.modified > m ? x.modified : m), "");
}
async function setApproval(g, on) {
  // Re-read first so two people approving different grades don't overwrite each other.
  const fresh = (await readList(L.settings)).find((x) => x.f.Title === "approvals");
  let all = {}; try { all = fresh ? JSON.parse(fresh.f.Json || "{}") : {}; } catch (_) { all = {}; }
  const k = approvalKey(); all[k] = all[k] || {};
  if (on) all[k][g] = { by: S.me, byName: S.meName, at: new Date().toISOString() }; else delete all[k][g];
  const Json = JSON.stringify(all);
  if (fresh) await graph("PATCH", `${itemsUrl(L.settings)}/${fresh.id}/fields`, { Json });
  else await graph("POST", itemsUrl(L.settings), { fields: { Title: "approvals", Json } });
  S.approvals = all;
}
function gradeSummary(g) {
  const c = gradeChecks(g), n = rosterFor(g).length, ids = new Set(rosterFor(g).map((s) => s.f.Title));
  const aw = S.awards.filter((a) => ids.has(a.f.StudentID));
  const ready = c.classes > 0 && !c.open.length && !c.missing && c.comments === n && !c.dupes.length;
  const ok = approvalFor(g);
  return { g, c, n, aw, ready, ok, changed: ok && lastChange(g) > ok.at, concerns: (S.marks[g] || []).filter((r) => r.f.Concern).length };
}
function approvalBadge(s) {
  if (!s.ok) return `<span class="badge">Not yet</span>`;
  return `<span class="badge ok">Go-ahead ✓</span><div class="small muted">${esc(s.ok.byName)}, ${esc(s.ok.at.slice(0, 10))}</div>${s.changed ? `<div><span class="badge warn">Changed since</span></div>` : ""}`;
}
function viewReview(main) {
  if (typeof viewExecutiveDashboard === "function") return viewExecutiveDashboard(main);
  if (!S._execDashFailed) {
    main.innerHTML = `<div class="center muted">Loading Executive Dashboard…</div>`;
    loadExecutiveDashboard()
      .then(() => { if (S.tab === "review") viewExecutiveDashboard(main); })
      .catch(() => { S._execDashFailed = true; if (S.tab === "review") viewReview(main); });
    return;
  }
  // Leaders without approval rights see the same page as a read-only dashboard of every grade.
  const dash = !reviewGrades().length && isLeader();
  const grades = (dash ? P().grades : reviewGrades()).filter((g) => rosterFor(g).length);
  const sums = grades.map(gradeSummary);
  const g = grades.includes(S.revGrade) ? S.revGrade : "";
  const scale = (v) => (blank(v) ? "–" : esc(v));
  main.innerHTML = `
    <h1>${dash ? "School dashboard" : canApprove() ? "Principal review" : `Review: ${esc(grades[0] || "")}–${esc(grades[grades.length - 1] || "")}`}</h1>
    <p class="lede"><span class="badge info">${esc(termLabel())}</span> ${dash ? "Every grade’s progress: subjects in, marks, comments, awards and concerns. Read only; click Review to see a grade’s bobaes."
      : `${canApprove() ? "Every grade’s" : "Your grades’"} marks, behaviour, comments and awards in one place. Check them, then give the go-ahead so the Admin team can generate the report cards.`}</p>
    <div id="flash"></div>
    ${isMidterm() ? notice("warn", "This is the <b>Midterm</b> period: progress only. Report cards are made at the <b>Final</b>, so the go-ahead opens then.") : ""}
    <div class="stats">
      <div class="stat"><div class="k">Grades complete</div><div class="v">${sums.filter((s) => s.ready).length} / ${sums.length}</div></div>
      <div class="stat"><div class="k">Go-ahead given</div><div class="v">${sums.filter((s) => s.ok).length} / ${sums.length}</div></div>
      <div class="stat"><div class="k">⚑ Concerns flagged</div><div class="v">${sums.reduce((t, s) => t + s.concerns, 0)}</div></div>
      <div class="stat"><div class="k">Awards given</div><div class="v">${S.awards.length}</div></div>
    </div>
    <div class="table-wrap"><table>
      <thead><tr><th>Grade</th><th class="num">Bobaes</th><th>Subjects</th><th class="num">Blank marks</th><th class="num">Comments</th><th class="num">Awards</th><th class="num">⚑</th><th>Go-ahead</th><th></th></tr></thead>
      <tbody>${sums.map((s) => `
        <tr ${s.g === g ? 'style="background:var(--panel-2,rgba(120,140,170,.12))"' : ""}><td><b>${esc(s.g)}</b><div class="small muted">${esc(advisorName(s.g))}</div></td><td class="num">${s.n}</td>
          <td class="small">${!s.c.classes ? `<span class="badge">None yet</span>` : s.c.open.length ? `<span class="badge warn">${s.c.classes - s.c.open.length} of ${s.c.classes} in</span>` : `<span class="badge ok">All ${s.c.classes} in</span>`}</td>
          <td class="num">${s.c.missing ? `<span class="badge warn">${s.c.missing}</span>` : "0"}</td>
          <td class="num">${s.c.comments === s.n ? `<span class="badge ok">${s.c.comments}/${s.n}</span>` : `${s.c.comments}/${s.n}`}</td>
          <td class="num">${s.aw.length}</td><td class="num">${s.concerns || ""}</td>
          <td>${approvalBadge(s)}</td>
          <td style="white-space:nowrap"><button class="btn small" data-rev="${esc(s.g)}">Review</button>
            ${canApproveGrade(s.g) && !isMidterm() ? (s.ok && !s.changed ? `<button class="btn small" data-undo="${esc(s.g)}">Withdraw</button>` : `<button class="btn small ${s.ready ? "primary" : ""}" data-ok="${esc(s.g)}">${s.ok ? "Give again" : "Give go-ahead"}</button>`) : ""}</td></tr>`).join("")}
      </tbody></table></div>
    ${(isLeader() || headGrades().length) ? `<div id="pdeLeaderMount"></div>` : ""}
    <div id="revDetail"></div>`;
  if ((isLeader() || headGrades().length) && typeof mountPdeAnalytics === "function") mountPdeAnalytics($("#pdeLeaderMount"), { context: "leader" });
  if (g) {
    const rows = S.marks[g] || [];
    const order = (r) => { const x = S.subjects.find((s) => s.f.Grade === g && s.f.Title === r.f.Subject); return x ? (x.f.SortOrder ?? 999) : 999; };
    $("#revDetail").innerHTML = `
      <div class="row" style="align-items:center;margin-top:18px"><h2 style="margin:0">${esc(g)} · ${esc(advisorName(g))}</h2>
        ${tabsFor().some(([k]) => k === "advisor") ? `<button class="btn small" id="revEdit" style="margin-left:auto">${canAdvise(g) ? "Correct marks in the Advisor view →" : "Open the Advisor view →"}</button>` : ""}</div>
      <p class="small muted">Score / behaviour for each subject (hover for the teacher’s remark).${canAdvise(g) ? " Comments save when you leave the box." : ""}</p>
      <div class="table-wrap"><table>
        <thead><tr><th style="width:200px">Bobae</th><th>Marks</th><th style="width:34%">Advisor comment</th><th>Awards</th><th></th></tr></thead>
        <tbody>${rosterFor(g).map((st) => { const id = st.f.Title;
          const mine = rows.filter((r) => r.f.StudentID === id).sort((a, b) => order(a) - order(b));
          const cm = S.comments.find((c) => c.f.StudentID === id && c.f.Grade === g);
          const aw = S.awards.filter((a) => a.f.StudentID === id);
          return `<tr data-sid="${esc(id)}"><td><div class="who-cell">${photo(id, 40)}<div><b>${esc(st.f.CalledName || st.f.FullName)}</b><div class="small muted">${esc(st.f.FullName)}</div></div></div></td>
            <td class="small">${mine.map((r) => `<span class="badge ${blank(r.f.Score) || blank(r.f.Behaviour) ? "warn" : ""}" title="${esc(r.byName)}${r.f.Remark ? " — " + esc(r.f.Remark) : ""}" style="margin:2px">${esc(subjectDisplay(r.f))} ${scale(r.f.Score)}/${scale(r.f.Behaviour)}${r.f.Concern ? " ⚑" : ""}</span>`).join("") || `<span class="muted">No marks yet</span>`}</td>
            <td><textarea class="cmt" rows="3" maxlength="1200" ${canAdvise(g) ? "" : "disabled"}>${esc(cm?.f.Comment || "")}</textarea></td>
            <td class="small">${aw.map((a) => esc(a.f.AwardName) + (a.f.Points ? ` (${esc(a.f.Points)})` : "")).join("<br>") || `<span class="muted">–</span>`}</td>
            <td class="rowstate"></td></tr>`; }).join("")}</tbody></table></div>`;
    const re = $("#revEdit"); if (re) re.onclick = () => { S.advGrade = g; go("advisor"); };
    for (const tr of $$("#revDetail tr[data-sid]")) { const ta = $(".cmt", tr); ta.onchange = () => saveComment(g, tr.dataset.sid, ta.value, $(".rowstate", tr)); }
  }
  $$("[data-rev]").forEach((b) => (b.onclick = () => { S.revGrade = S.revGrade === b.dataset.rev ? "" : b.dataset.rev; render(); if (S.revGrade) $("#revDetail").scrollIntoView({ behavior: "smooth" }); }));
  $$("[data-ok]").forEach((b) => (b.onclick = async () => {
    const s = sums.find((x) => x.g === b.dataset.ok);
    if (!s.ready && !confirm(`${s.g} isn’t complete yet (${s.c.open.length} subjects waiting, ${s.c.missing} blank marks, ${s.c.comments}/${s.n} comments). Give the go-ahead anyway?`)) return;
    b.disabled = true; b.textContent = "Saving…";
    try { await setApproval(s.g, true); render(); flash("ok", `Go-ahead given for ${s.g}. The Admin team can now generate its report cards.`); }
    catch (e) { flash("error", e.message); b.disabled = false; }
  }));
  $$("[data-undo]").forEach((b) => (b.onclick = async () => {
    if (!confirm(`Withdraw the go-ahead for ${b.dataset.undo}?`)) return;
    try { await setApproval(b.dataset.undo, false); render(); flash("ok", `Go-ahead withdrawn for ${b.dataset.undo}.`); } catch (e) { flash("error", e.message); }
  }));
}

// ── Certificates (Librarian): what to print, class by class, and what's done ──
// Every award this semester except service points. "Printed" is ticked here and kept in SharePoint.
// Department certificates print only after the department rep verifies them (Setup → step 3). Awards ticked
// "already prepared" at entry (DHSS, PTL — paper exists) never print but still count for the report card.
function viewCerts(main) {
  const order = P().grades;
  const meRep = certRep();
  const meHod = deptCfg();
  const myAdvGrades = advisorGrades();
  const fullCertView = isAdmin() || isPrincipal() || isLibrarian() || isReportTeam();
  const canPrintCerts = isLibrarian() || isReportTeam() || isAdmin() || isPrincipal() || !!meRep || headGrades().length > 0;
  const headScope = headGrades().length > 0 && !fullCertView;
  const inMyCertScope = (c) => {
    if (fullCertView) return true;
    if (meRep && c.dept === meRep) return true;
    if (headGrades().includes(c.grade)) return true;
    if (myAdvGrades.includes(c.grade)) return true;
    if (meHod && (!c.grade || (meHod.grades || []).includes(c.grade)) && (lc(c.dept) === lc(meHod.name) || deptMatch(meHod, `${c.a.f.AwardName || ""} ${c.a.f.Category || ""}`))) return true;
    return false;
  };
  const certs = S.awards.filter((a) => !a.f.Points && a.f.CertificateType !== "Service Points")
    .map((a) => { const st = studentById(a.f.StudentID)?.f || {}; return { a, dept: deptOfCat(a.f.Category), grade: a.f.Grade || st.Grade || "", name: st.CertificateName || a.f.FullName || "", called: st.CalledName || a.f.CalledName || "" }; })
    .filter(inMyCertScope)
    .sort((x, y) => order.indexOf(x.grade) - order.indexOf(y.grade) || x.name.localeCompare(y.name) || (x.a.f.AwardName || "").localeCompare(y.a.f.AwardName || ""));
  const F = S.certF = S.certF || { grade: "", cat: "", status: "todo" };
  const cats = [...new Set(certs.map((c) => c.a.f.Category).filter(Boolean))].sort();
  const shown = certs.filter((c) => (!F.grade || c.grade === F.grade) && (!F.cat || c.a.f.Category === F.cat)
    && (F.status === "all" ? true : F.status === "done" ? !!c.a.f.Printed : F.status === "prepared" ? !!c.a.f.NoPrint : !c.a.f.Printed && !c.a.f.NoPrint));
  // What may go to the printer: not "already prepared", and either a school certificate (the librarian's own)
  // or a department certificate verified by Teachers / HoDs / Class Advisors / Section Head / Principal.
  const printable = shown.filter((c) => !c.a.f.NoPrint && (c.dept === "School" || !!c.a.f.Verified));
  const waiting = shown.filter((c) => !c.a.f.NoPrint && !c.a.f.Printed && c.dept !== "School" && !c.a.f.Verified).length;
  const byGrade = order.map((g) => [g, shown.filter((c) => c.grade === g)]).filter(([, l]) => l.length);
  const done = certs.filter((c) => c.a.f.Printed).length;
  const prepared = certs.filter((c) => c.a.f.NoPrint).length;
  // Admin and Librarian NEVER verify awards; only Teachers (own), HoDs, Class Advisors, Section Head, and Principal verify.
  const canVerify = (c) => canVerifyAward(c.a);
  const sel = (id, opts, v) => `<select id="${id}">${opts.map(([k, t]) => `<option value="${esc(k)}" ${k === v ? "selected" : ""}>${esc(t)}</option>`).join("")}</select>`;
  main.innerHTML = `
    <div class="no-print">
      <h1>Certificates</h1>
      <p class="lede"><span class="badge info">${esc(P().semester)} ${esc(P().academicYear)}</span> ${meRep
        ? `Every <b>${esc(meRep)}</b> certificate this semester. Check each award, tick <b>Verified</b>, then print — only verified certificates print.`
        : headScope
          ? `Every certificate for <b>${esc(headGrades()[0])}–${esc(headGrades().slice(-1)[0])}</b> this semester. Check each award, tick <b>Verified</b>, print certificates, and tick them off when printed.`
          : !fullCertView
            ? `Certificates for your ${[meHod ? `${meHod.name} department` : "", myAdvGrades.length ? `homeroom (${myAdvGrades.join(", ")})` : ""].filter(Boolean).join(" & ")}. Check each award and tick <b>Verified</b> once confirmed.`
            : `Every certificate given this semester, class by class. Awards are verified by Teachers, HoDs, Class Advisors, Section Heads, or the Principal (Admin does not verify awards). Awards marked "already prepared" never print here.`}</p>
      <div id="flash"></div>
      <div class="stats">
        <div class="stat"><div class="k">Certificates</div><div class="v">${certs.length}</div></div>
        <div class="stat"><div class="k">To print</div><div class="v">${certs.filter((c) => !c.a.f.Printed && !c.a.f.NoPrint).length}</div></div>
        <div class="stat"><div class="k">Printed</div><div class="v">${done}</div></div>
        <div class="stat"><div class="k">Already prepared</div><div class="v">${prepared}</div></div>
      </div>
      <div class="row" style="margin-bottom:12px;align-items:flex-end">
        <label style="max-width:160px"><span>Class</span>${sel("cfGrade", [["", "All classes"], ...order.filter((g) => certs.some((c) => c.grade === g)).map((g) => [g, `${g} (${certs.filter((c) => c.grade === g).length})`])], F.grade)}</label>
        <label style="max-width:240px"><span>Award type</span>${sel("cfCat", [["", "All types"], ...cats.map((c) => [c, c])], F.cat)}</label>
        <label style="max-width:180px"><span>Show</span>${sel("cfStatus", [["todo", "Still to print"], ["done", "Printed"], ["prepared", "Already prepared"], ["all", "All"]], F.status)}</label>
        <button class="btn primary" id="cfPrint">🖨 Print this list</button>
        ${canPrintCerts && printable.length && F.status !== "done" ? `<button class="btn primary" id="cfCerts">🎓 Print certificates (${printable.length})</button>` : ""}
        <button class="btn" id="cfXlsx">Excel</button>
        ${canPrintCerts && F.status !== "done" && printable.length ? `<button class="btn" id="cfMark">Mark all shown as printed</button>` : ""}
        ${F.status !== "done" && shown.some((c) => canVerify(c) && !c.a.f.Verified) ? `<button class="btn" id="cfVerify">Verify all shown</button>` : ""}
        ${waiting ? `<span class="small muted">${waiting} waiting for academic verification</span>` : ""}
      </div>
    </div>
    <div class="cert-list">
      <h2 style="margin-top:0">Certificates to print · ${esc(P().semester)} ${esc(P().academicYear)}${F.grade ? ` · ${esc(F.grade)}` : ""}${F.cat ? ` · ${esc(F.cat)}` : ""}</h2>
      ${byGrade.map(([g, l]) => `<div class="cert-grade">
        <h3>${esc(g)} · ${esc(advisorName(g))} <span class="small muted">${l.length} certificate${l.length > 1 ? "s" : ""}</span></h3>
        <div class="table-wrap"><table><thead><tr><th style="width:40px;text-align:center">✓</th><th class="center">Verified</th><th>Name on certificate</th><th>Award</th><th>Certificate</th><th>Given by</th><th>Date</th></tr></thead><tbody>
          ${l.map((c) => `<tr data-aid="${esc(c.a.id)}"><td style="text-align:center"><input type="checkbox" class="cPrinted" ${c.a.f.Printed ? "checked" : ""} ${c.a.f.NoPrint || !canPrintCerts ? "disabled" : ""}></td>
            <td class="center">${canVerify(c) ? `<input type="checkbox" class="cVerified" ${c.a.f.Verified ? "checked" : ""} title="${c.a.f.Verified && c.a.f.VerifiedBy ? `Verified by ${esc(c.a.f.VerifiedBy)}` : "Tick to verify"}">` : c.a.f.Verified ? `<span class="badge ok" title="Verified by ${esc(c.a.f.VerifiedBy || "")}">✓</span>` : `<span class="small muted">${c.dept === "School" ? "school" : esc(c.dept)}</span>`}</td>
            <td><b>${esc(c.name)}</b>${c.called && !c.name.includes(c.called) ? ` <span class="small muted">(${esc(c.called)})</span>` : ""}</td>
            <td>${esc(c.a.f.AwardName)}${c.a.f.Detail ? `<div class="small muted">${esc(c.a.f.Detail)}</div>` : ""}${c.a.f.NoPrint ? `<div class="small muted">already prepared</div>` : ""}</td><td class="small">${esc(c.a.f.CertificateType || "")}</td><td class="small">${esc(c.a.byName || c.a.f.AwardedBy || "")}</td><td class="small">${esc((c.a.f.AwardDate || "").slice(0, 10))}</td></tr>`).join("")}
        </tbody></table></div></div>`).join("") || `<p class="muted">${certs.length ? "Nothing here with these filters." : "No certificates have been given this semester yet."}</p>`}
    </div>`;
  const setF = (k) => (e) => { F[k] = e.target.value; render(); };
  $("#cfGrade").onchange = setF("grade"); $("#cfCat").onchange = setF("cat"); $("#cfStatus").onchange = setF("status");
  $("#cfPrint").onclick = () => window.print();
  // The certificates open on their own page (certificates.html), one A4 page each, ready to print.
  const cc = $("#cfCerts"); if (cc) cc.onclick = () => {
    const C2 = P().certificates || {};
    // The "(Midterm)" tag the portal adds isn't printed; a catalogue name that says it (Honours (Midterm)) is kept.
    const printName = (n) => S.catalogue.some((x) => x.f.Title === n) ? n : String(n || "").replace(/\s*\(midterm\)\s*$/i, "");
    const custom = (a) => !S.catalogue.some((x) => x.f.Title === a.f.AwardName) && S.catalogue.some((x) => x.f.Category === a.f.Category && x.f.CustomTitle);
    const payload = { semester: P().semester, year: yearLong(), label: [F.grade, F.cat].filter(Boolean).join(" "), signatories: C2.signatories || [], templates: C2.templates || {},
      items: printable.map((c) => ({ id: c.a.id, name: c.name, award: printName(c.a.f.AwardName), type: c.a.f.CertificateType, category: c.a.f.Category, grade: c.grade, teacherAward: custom(c.a), detail: c.a.f.Detail || "" })) };
    try { localStorage.setItem("wzfs_cert_handoff_v1", JSON.stringify(payload)); } catch (e) { return flash("error", "Your browser blocked the hand-off (storage full or private mode)."); }
    if (!window.open("certificates.html", "_blank")) flash("warn", "Your browser blocked the new tab. Allow pop-ups for this site, then click again.");
    else flash("ok", `Opened ${shown.length} certificate${shown.length > 1 ? "s" : ""}. After printing, tick them off here (or “Mark all shown as printed”).`);
  };
  $("#cfXlsx").onclick = async () => { try { await loadXlsx(); download(sheetBook(shown.map((c) => ({ Class: c.grade, Name_on_certificate: c.name, Called_name: c.called, Student_ID: c.a.f.StudentID,
    Award: c.a.f.AwardName, Line_on_certificate: c.a.f.Detail || "", Certificate_type: c.a.f.CertificateType, Department: c.dept, Verified: c.a.f.Verified ? (c.a.f.VerifiedBy || "Yes") : "",
    Already_prepared: c.a.f.NoPrint ? "Yes" : "", Given_by: c.a.byName || c.a.f.AwardedBy, Date: (c.a.f.AwardDate || "").slice(0, 10), Printed: c.a.f.Printed ? "Yes" : "" })), "Certificates"),
    `Certificates_${P().semester}${P().academicYear.slice(0, 4)}${F.grade ? "_" + F.grade : ""}.xlsx`); } catch (e) { flash("error", e.message); } };
  const setPrinted = async (ids, on) => {
    const res = await batch(ids.map((id) => ({ method: "PATCH", url: `${itemsUrl(L.awards)}/${id}/fields`, body: { Printed: on } })));
    const bad = batchFailures(res);
    for (const id of ids) { const a = S.awards.find((x) => x.id === id); if (a) a.f.Printed = on; }
    return bad.length;
  };
  $$(".cPrinted").forEach((cb) => (cb.onchange = async () => {
    const id = cb.closest("tr").dataset.aid;
    try { const bad = await setPrinted([id], cb.checked); if (bad) throw new Error("Not saved"); render(); } catch (e) { cb.checked = !cb.checked; flash("error", e.message); }
  }));
  const setVerified = async (ids, on) => {
    const res = await batch(ids.map((id) => ({ method: "PATCH", url: `${itemsUrl(L.awards)}/${id}/fields`, body: { Verified: on, VerifiedBy: on ? S.meName : "" } })));
    const bad = batchFailures(res);
    for (const id of ids) { const a = S.awards.find((x) => x.id === id); if (a) { a.f.Verified = on; a.f.VerifiedBy = on ? S.meName : ""; } }
    return bad.length;
  };
  $$(".cVerified").forEach((cb) => (cb.onchange = async () => {
    const id = cb.closest("tr").dataset.aid;
    try { const bad = await setVerified([id], cb.checked); if (bad) throw new Error("Not saved"); render(); } catch (e) { cb.checked = !cb.checked; flash("error", "Could not save — ask ICT to re-run Permissions (step 4) so reps can verify."); }
  }));
  const vk = $("#cfVerify"); if (vk) vk.onclick = async () => {
    const ids = shown.filter((c) => canVerify(c) && !c.a.f.Verified).map((c) => c.a.id);
    if (!ids.length || !confirm(`Verify ${ids.length} certificate${ids.length > 1 ? "s" : ""}? Verify means: the award is checked and correct.`)) return;
    vk.disabled = true; vk.textContent = "Saving…";
    try { const bad = await setVerified(ids, true); render(); flash(bad ? "error" : "ok", bad ? `${bad} could not be saved.` : `${ids.length} verified.`); } catch (e) { flash("error", e.message); }
  };
  const mk = $("#cfMark"); if (mk) mk.onclick = async () => {
    const ids = printable.filter((c) => !c.a.f.Printed).map((c) => c.a.id);
    if (!ids.length || !confirm(`Mark ${ids.length} certificate${ids.length > 1 ? "s" : ""} as printed?`)) return;
    mk.disabled = true; mk.textContent = "Saving…";
    try { const bad = await setPrinted(ids, true); render(); flash(bad ? "error" : "ok", bad ? `${bad} could not be saved.` : `${ids.length} marked as printed.`); } catch (e) { flash("error", e.message); }
  };
}

// ── PTC sheets (advisor's parent-meeting helper, not an official report) ──
function ptcStudents(g, useMid = false) {
  const midMode = useMid || isMidterm();
  const rows = (useMid ? (S.midMarks || {})[g] : S.marks[g]) || [];
  const cmtPool = useMid ? (S.midComments || []) : S.comments;
  const order = (r) => { const s = S.subjects.find((x) => x.f.Grade === g && x.f.Title === r.f.Subject); return s ? (s.f.SortOrder ?? 999) : 999; };
  // Primary PTC sheets show only the core subjects (Chinese, English, Maths, Science, and Accelerated English where taught).
  const core = isPrimary(g) ? ((P().primary || {}).ptcSubjects || []).map(lc) : null;
  const opt = P().ptcOptionalSubjects;
  // Type II subjects (Careers, Wellbeing, PE, electives…) and the optional ones above stay off the midterm sheet unless something was entered.
  // A missing Type I subject is still listed under "Not yet entered".
  // Type comes from the Subjects list as well as the row: a class made before a type was corrected keeps the old one.
  const typeII = (r) => r.f.SubjectType === "II" || S.subjects.some((x) => x.f.Grade === g && x.f.Title === r.f.Subject && x.f.SubjectType === "II");
  const skip = (r) => midMode && (typeII(r) || (opt && opt.test(r.f.Subject || ""))) && blank(r.f.Score) && blank(r.f.Behaviour) && !(r.f.Remark || "").trim() && !r.f.Concern;
  return rosterFor(g).map((st) => {
    const id = st.f.Title;
    const subj = rows.filter((r) => r.f.StudentID === id && (!core || core.includes(lc(r.f.Subject))) && !skip(r))
      .sort((a, b) => (a.f.SubjectType || "I").localeCompare(b.f.SubjectType || "I") || order(a) - order(b));
    const scored = subj.filter((r) => !blank(r.f.Score));
    const avg = scored.length ? scored.reduce((a, r) => a + Number(r.f.Score), 0) / scored.length : null;
    const byScore = [...scored].sort((a, b) => Number(b.f.Score) - Number(a.f.Score));
    const concerns = subj.filter((r) => r.f.Concern || Number(r.f.Behaviour) >= 3);
    return { st: st.f, subj, avg, concerns,
      top: scored.length >= 4 ? byScore.slice(0, 2) : [],
      low: scored.length >= 4 ? byScore.slice(-2).reverse() : [],
      missing: subj.filter((r) => blank(r.f.Score) || blank(r.f.Behaviour)),
      remarks: subj.filter((r) => (r.f.Remark || "").trim() && !concerns.includes(r)),
      note: (cmtPool.find((c) => c.f.StudentID === id && c.f.Grade === g)?.f.Comment || "").trim() };
  });
}
function ptcPage(g, d, i, n, useMid = false) {
  const isMid = useMid || isMidterm();
  const periodName = useMid ? "Midterm" : P().period;
  const name = d.st.CalledName || d.st.FullName;
  // Bar colour = score band (s1 best … s4); behaviour is its own text column so a low mark never looks green.
  const bands = P().scoreBands || [];
  const scoreClass = (v) => { if (blank(v)) return ""; const k = bands.findIndex((b) => Number(v) >= b.min); return k < 0 ? "" : "s" + Math.min(k + 1, 4); };
  const short = (b) => (P().behaviourScale.find((x) => x.value === Number(b))?.label || "");
  const subjName = (r) => esc(subjectDisplay(r.f));
  const overall = d.avg === null ? `No marks have been entered for ${esc(name)} yet.`
    : `${esc(name)} is averaging <b>${d.avg.toFixed(1)}%</b> across ${d.subj.filter((r) => !blank(r.f.Score)).length} subjects at ${esc(periodName.toLowerCase())}.`
      + (d.top.length ? ` Strongest: ${d.top.map((r) => `${subjName(r)} (${r.f.Score}%)`).join(", ")}.` : "")
      + (d.low.length ? ` Most room to grow: ${d.low.map((r) => `${subjName(r)} (${r.f.Score}%)`).join(", ")}.` : "")
      + (d.concerns.length ? ` ${d.concerns.length} subject${d.concerns.length > 1 ? "s" : ""} raised a behaviour concern.` : "");
  return `
  <section class="ptc-page">
    <header class="ptc-head">
      <span>WZFS · ${esc(g)} – ${esc(advisorName(g))} · ${isMid ? "Parent-Teacher Conference" : "Advisor Summary"} · ${esc(periodName)} ${esc(P().semester)} ${esc(P().academicYear.slice(0, 4))}</span>
      <span>${d.avg === null ? "" : `Avg ${d.avg.toFixed(1)}%`}</span>
    </header>
    <div class="ptc-name">${S.photos && S.photos[d.st.Title] ? `<img class="ptc-photo" src="${esc(S.photos[d.st.Title])}" alt="">` : ""}<span>${esc(name)} <small>${esc(d.st.FullName)} · ${esc(d.st.Title)}</small></span></div>
    ${d.note ? `<div class="ptc-note">${esc(d.note)}</div>` : ""}
    <div class="ptc-body">
      <div class="ptc-main">
        <h4>Overall</h4><p>${overall}</p>
        ${d.missing.length ? `<p class="ptc-miss">Not yet entered: ${d.missing.map(subjName).join(", ")}</p>` : ""}
        <h4>Subject scores</h4>
        <table class="ptc-scores"><tr><th>Subject</th><th>Score</th><th></th><th>Behaviour</th></tr>${d.subj.map((r) => `
          <tr><td>${subjName(r)}</td>
            <td class="bar"><i class="${scoreClass(r.f.Score)}" style="width:${blank(r.f.Score) ? 0 : Math.max(2, Math.min(100, Number(r.f.Score)))}%"></i></td>
            <td class="num">${blank(r.f.Score) ? "–" : esc(r.f.Score) + "%"}</td>
            <td class="beh${Number(r.f.Behaviour) === 4 || r.f.Concern ? " warn" : ""}">${esc(short(r.f.Behaviour))}${r.f.Concern ? " ⚑" : ""}</td></tr>`).join("")}
        </table>
        <div class="ptc-key"><b>Score:</b>${bands.map((b, k) => `<span><i class="s${Math.min(k + 1, 4)}"></i>${esc(b.label)}</span>`).join("")}<span>⚑ teacher concern</span></div>
        ${d.remarks.length ? `<h4>What teachers are saying</h4>${d.remarks.map((r) => `<p class="ptc-q"><b>${subjName(r)}:</b> “${esc(r.f.Remark)}”</p>`).join("")}` : ""}
        ${d.concerns.length ? `<h4>Behaviour &amp; concerns</h4>${d.concerns.map((r) => `<p class="ptc-q concern"><b>${subjName(r)} [${[r.f.Concern ? "⚑ flagged by teacher" : "", Number(r.f.Behaviour) >= 3 ? esc(short(r.f.Behaviour)) : ""].filter(Boolean).join(" · ")}]</b>${r.f.Remark ? ` “${esc(r.f.Remark)}”` : ""}</p>`).join("")}` : ""}
      </div>
      <aside class="ptc-notes"><h4>Notes / action points</h4><div class="lines"></div></aside>
    </div>
    <footer class="ptc-foot"><span>CONFIDENTIAL · ${isMid ? "PTC use only" : "Advisor internal summary"} · WZFS ${esc(P().academicYear)} · ${esc(name)}</span><span>${i} / ${n}</span></footer>
  </section>`;
}
function viewPtc(main) {
  const grades = viewGrades();
  if (!S.advGrade || !grades.includes(S.advGrade)) S.advGrade = grades[0] || "";
  const g = S.advGrade;
  const canToggleMid = !isMidterm();
  const useMid = canToggleMid && S.advPeriod === "Midterm";
  const isMid = useMid || isMidterm();
  const all = ptcStudents(g, useMid);
  const pick = S.ptcStudent && all.some((d) => d.st.Title === S.ptcStudent) ? S.ptcStudent : "";
  const list = pick ? all.filter((d) => d.st.Title === pick) : all;
  const flagged = all.filter((d) => d.concerns.length).length;
  main.innerHTML = `
    <div class="no-print">
      <p><a href="#" id="back">← Advisor view</a></p>
      <h1>${useMid ? "Midterm PTC sheets" : isMidterm() ? "PTC sheets" : "Bobae summaries"}</h1>
      <p class="lede">${isMid
        ? `One page per bobae for parent meetings, built from what subject teachers entered. <b>Not an official report</b>: it's marked confidential and isn't sent home.`
        : `One page per bobae for advisor review, built from what subject teachers entered. <b>Not an official report</b>: it's an internal summary and isn't sent home.`}</p>
      <div class="row" style="margin-bottom:12px; align-items:flex-end">
        <label style="max-width:160px"><span>Grade</span><select id="ptcGrade">${grades.map((x) => `<option ${x === g ? "selected" : ""}>${esc(x)}</option>`).join("")}</select></label>
        ${canToggleMid ? `<div style="padding-bottom:2px"><div class="flow-seg" role="tablist" aria-label="Sheet period">
          <button type="button" role="tab" data-ptcp="Final" aria-selected="${!useMid}">Final summaries</button>
          <button type="button" role="tab" data-ptcp="Midterm" aria-selected="${useMid}">Midterm PTC sheets</button>
        </div></div>` : ""}
        <label style="max-width:280px"><span>Bobae</span><select id="ptcStu"><option value="">All (${all.length})</option>${all.map((d) => `<option value="${esc(d.st.Title)}" ${d.st.Title === pick ? "selected" : ""}>${esc(d.st.CalledName || d.st.FullName)}${d.concerns.length ? " ⚑" : ""}</option>`).join("")}</select></label>
        <button class="btn primary" id="ptcPrint">🖨 Print ${pick ? "this sheet" : `all ${list.length}`}</button>
        <span class="small muted" style="padding-bottom:8px">${flagged} with concerns · Print → "Save as PDF" for a file · A4 portrait</span>
      </div>
    </div>
    <div class="ptc-wrap">${list.map((d, i) => ptcPage(g, d, i + 1, list.length, useMid)).join("") || `<p class="muted">No bobaes in ${esc(g)}.</p>`}</div>`;
  $("#back").onclick = (e) => { e.preventDefault(); go("advisor"); };
  $("#ptcGrade").onchange = (e) => { S.advGrade = e.target.value; S.ptcStudent = ""; render(); };
  $$("[data-ptcp]", main).forEach((b) => (b.onclick = () => { S.advPeriod = b.dataset.ptcp === "Midterm" ? "Midterm" : ""; render(); }));
  $("#ptcStu").onchange = (e) => { S.ptcStudent = e.target.value; render(); };
  $("#ptcPrint").onclick = () => window.print();
}

// ── Parent view (preview only) ───────────────────────────────
// Parents don't sign in to this app yet (see PDE question 8). This shows admins what a parent is given.
function viewParent(main) {
  const all = P().grades.flatMap((g) => rosterFor(g));
  if (!S.parentStudent || !studentById(S.parentStudent)) S.parentStudent = all[0]?.f.Title || "";
  const st = studentById(S.parentStudent), g = st?.f.Grade;
  const d = st ? ptcStudents(g).find((x) => x.st.Title === st.f.Title) : null;
  const comment = st ? (S.comments.find((c) => c.f.StudentID === st.f.Title && c.f.Grade === g)?.f.Comment || "") : "";
  const awards = st ? S.awards.filter((a) => a.f.StudentID === st.f.Title) : [];
  main.innerHTML = `
    <div class="no-print">
      <h1>Parent view</h1>
      <p class="lede">Parents don't sign in to this app. ${isMidterm()
        ? "At mid-term they're given their child's <b>PTC sheet</b> at the parent-teacher conference; that's what this shows."
        : "At the end of the semester they receive the <b>report card</b>, printed by the Admin team. This is a summary of what will be on it."}</p>
      <label style="max-width:320px;margin-bottom:14px"><span>Bobae</span><select id="pvStu">${P().grades.map((gr) => { const r = rosterFor(gr); return r.length ? `<optgroup label="${esc(gr)}">${r.map((s) => `<option value="${esc(s.f.Title)}" ${s.f.Title === S.parentStudent ? "selected" : ""}>${esc(s.f.CalledName || s.f.FullName)} · ${esc(s.f.FullName)}</option>`).join("")}</optgroup>` : ""; }).join("")}</select></label>
    </div>
    ${!st ? `<p class="muted">No bobaes in the roster yet.</p>` : isMidterm() ? `<div class="ptc-wrap">${ptcPage(g, d, 1, 1)}</div>` : `
      <div class="card">
        <h2 style="margin-top:0">${esc(st.f.CalledName || st.f.FullName)} <span class="muted small">${esc(st.f.FullName)} · ${esc(g)} · ${esc(P().semester)} ${esc(P().academicYear)}</span></h2>
        <div class="table-wrap"><table><thead><tr><th>Subject</th><th class="num">Score</th><th>Behaviour</th><th>Teacher's remark</th></tr></thead><tbody>
          ${d.subj.map((r) => `<tr><td>${esc(subjectDisplay(r.f))}</td><td class="num">${blank(r.f.Score) ? "–" : esc(r.f.Score)}</td><td>${esc(behLabel(r.f.Behaviour))}</td><td class="small">${esc(r.f.Remark || "")}</td></tr>`).join("") || `<tr><td colspan="4" class="muted">No marks yet.</td></tr>`}
        </tbody></table></div>
        <h3>Advisor's comment</h3><p class="small">${comment ? esc(comment) : `<span class="muted">Not written yet.</span>`}</p>
        <h3>Awards and service points</h3><p class="small">${awards.length ? awards.map((a) => esc(a.f.AwardName) + (a.f.Points ? ` (${esc(a.f.Points)})` : "")).join(" · ") : `<span class="muted">None yet.</span>`}</p>
      </div>`}`;
  $("#pvStu").onchange = (e) => { S.parentStudent = e.target.value; render(); };
}

// ── Awards ───────────────────────────────────────────────────
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
// Teachers see every active award all year; each is labelled with the semester it is usually given in.
const teacherCatalogue = () => (S.catalogueAll || []).filter((x) => x.f.Active !== false);
const seasonLabel = (s) => (s === "Fall" || s === "Spring" ? s : "All year");
// Advisor-only awards (criteria document): only the bobae's grade advisor / co-advisor, or an admin, may give them.
const advisorOnly = (c) => c && c.f.GivenBy === "Advisors";
const mayGive = (c, grade) => !advisorOnly(c) || isAdmin() || isPrincipal() || advisorEmails(grade).includes(S.me) || isDivisionHeadOf(grade);
// Categories kept to named people (config awardCategoryGivers, e.g. PTL Awards). null = anyone may give.
const catGivers = (cat) => { const m = P().awardCategoryGivers || {}, k = Object.keys(m).find((x) => lc(x) === lc(cat)); return k ? m[k].map(lc) : null; };
const mayGiveCat = (cat, who = S.me) => { const g = catGivers(cat); return !g || g.includes(who) || P().admins.map(lc).includes(who); };
const SUBJECT_TEACHER_AWARDS = [
  { id: "__sta_best", prefix: "Best in", label: "Best in… (choose subject)", criteria: "Highest overall grade in your subject. Can be awarded per class and to multiple bobaes (e.g. ties or different class levels)." },
  { id: "__sta_improved", prefix: "Most Improved in", label: "Most Improved in… (choose subject)", criteria: "Most academic improvement in your subject. Can be awarded per class and to multiple bobaes (e.g. ties or different class levels)." },
  { id: "__sta_high", prefix: "High Achievement in", label: "High Achievement in… (choose subject)", criteria: "Highest Final Exam score in your subject. Can be awarded per class and to multiple bobaes (e.g. ties or different class levels)." },
];
const isSubjectTeacherCat = (cat) => /^subject\s+teacher\s+awards?$/i.test(String(cat || "").trim());
const isSportsCat = (cat) => /\bsports?\b|\bathletics?\b|\bpe\s+awards?\b|^pe$/i.test(String(cat || "").trim());
const isYoungLeadersCat = (cat) => /^young\s+leaders?(?:\s+(?:program|awards?))?$/i.test(String(cat || "").trim());
const SPORTS_PLACES = ["1st Place", "2nd Place", "3rd Place", "Champion", "Runner-Up", "MVP"];
const YOUNG_LEADERS_AWARDS = [
  // I. Highest Distinction
  { id: "__yl_01", title: "Exemplary Servant Leadership Award", group: "I. Highest Distinction", criteria: "Highest Distinction (YLP) — Reserved for one deserving Young Leader per academic year (min. 95/100 under Article XX) who consistently goes above and beyond assigned responsibilities and embodies all five S.E.R.V.E. principles through exceptional character, integrity, humility, discipline, initiative, holistic growth, and selfless service." },
  // II. S.E.R.V.E. Values Awards
  { id: "__yl_02", title: "Excellence in Self-Discipline Award", group: "II. S.E.R.V.E. Values", criteria: "S.E.R.V.E. Values — Demonstrates consistent self-control, punctuality, preparedness, responsibility, and accountability without constant supervision." },
  { id: "__yl_03", title: "Exemplary Order and Conduct Award", group: "II. S.E.R.V.E. Values", criteria: "S.E.R.V.E. Values — Promotes cleanliness, organization, safety, and order through personal example." },
  { id: "__yl_04", title: "Respect and Compassion Award", group: "II. S.E.R.V.E. Values", criteria: "S.E.R.V.E. Values — Treats everyone with dignity, fairness, empathy, kindness, and understanding." },
  { id: "__yl_05", title: "Outstanding Initiative in Service Award", group: "II. S.E.R.V.E. Values", criteria: "S.E.R.V.E. Values — Recognizes genuine needs and offers safe, appropriate assistance willingly without waiting for instructions or seeking recognition." },
  { id: "__yl_06", title: "Empowering Others Award", group: "II. S.E.R.V.E. Values", criteria: "S.E.R.V.E. Values — Encourages and supports fellow Bobaes in developing confidence, independence, and personal growth." },
  // III. Holistic Development Awards
  { id: "__yl_07", title: "Strength to Serve Award (Physical)", group: "III. Holistic Development", criteria: "Holistic Development — Demonstrates perseverance, preparedness, healthy habits, and responsible participation in safe, age-appropriate service." },
  { id: "__yl_08", title: "Wisdom in Action Award (Mental)", group: "III. Holistic Development", criteria: "Holistic Development — Demonstrates sound judgment, problem-solving, critical thinking, emotional regulation, and thoughtful decisions." },
  { id: "__yl_09", title: "Bridge Builder Award (Social)", group: "III. Holistic Development", criteria: "Holistic Development — Builds positive relationships, promotes unity and inclusion, and cooperates effectively with others." },
  { id: "__yl_10", title: "Heart of a Servant Award (Spiritual)", group: "III. Holistic Development", criteria: "Holistic Development — Demonstrates humility, gratitude, integrity, forgiveness, compassion, and sincerity through observable conduct, respecting freedom of conscience." },
  // IV. Special Recognition Awards
  { id: "__yl_11", title: "Unsung Hero Award", group: "IV. Special Recognition", criteria: "Special Recognition — Faithfully serves behind the scenes without seeking praise or attention." },
  { id: "__yl_12", title: "Pillar of Integrity Award", group: "IV. Special Recognition", criteria: "Special Recognition — Consistently chooses what is right, even when it is difficult or unnoticed." },
  { id: "__yl_13", title: "Dependable Leader Award", group: "IV. Special Recognition", criteria: "Special Recognition — Fulfills responsibilities consistently, independently, and with accountability." },
  { id: "__yl_14", title: "Courage of Character Award", group: "IV. Special Recognition", criteria: "Special Recognition — Shows moral courage and responds respectfully to challenges while standing for what is right." },
  { id: "__yl_15", title: "Spirit of Perseverance Award", group: "IV. Special Recognition", criteria: "Special Recognition — Demonstrates resilience, determination, and continued commitment despite setbacks." },
  { id: "__yl_16", title: "Most Transformative Growth Award", group: "IV. Special Recognition", criteria: "Special Recognition — Shows significant personal improvement in discipline, maturity, character, and servant leadership." },
  { id: "__yl_17", title: "Excellence in Teamwork Award", group: "IV. Special Recognition", criteria: "Special Recognition — Prioritizes collective success, cooperates responsibly, and supports fellow Young Leaders." },
  { id: "__yl_18", title: "Outstanding Community Impact Award", group: "IV. Special Recognition", criteria: "Special Recognition — Makes a meaningful, observable contribution to the welfare of the school or wider community." },
  { id: "__yl_19", title: "Faithful Service Award", group: "IV. Special Recognition", criteria: "Special Recognition — Demonstrates sustained dedication and consistency in ordinary and assigned service responsibilities." },
];
// Master canonical grouped categories — exact category names preserved for house-style certificate templates.
// PE / Sports stays on the External Tournament builder until finalized after Setup inspection.
const CANONICAL_AWARD_GROUPS = [
  {
    key: "young_leaders",
    category: "Young Leaders",
    match: isYoungLeadersCat,
    defaultType: "Certificate of Recognition",
    items: YOUNG_LEADERS_AWARDS,
  },
  {
    key: "honours",
    category: "Honours & High Honours",
    match: (cat) => /^honou?rs?\s*(?:&|and)\s*high\s+honou?rs?$/i.test(String(cat || "").trim()),
    defaultType: "Certificate of Achievement",
    items: [
      { id: "__can_hon_mid", title: "Honours (Midterm)", group: "Midterm", criteria: "All midterm subject scores above 85%.", type: "Certificate of Achievement" },
      { id: "__can_hhon_mid", title: "High Honours (Midterm)", group: "Midterm", criteria: "All midterm subject scores above 90%.", type: "Certificate of Achievement" },
      { id: "__can_hon_fin", title: "Honours (Finals)", group: "Finals", criteria: "All final subject scores above 85%.", type: "Certificate of Achievement" },
      { id: "__can_hhon_fin", title: "High Honours (Finals)", group: "Finals", criteria: "All final subject scores above 90%.", type: "Certificate of Achievement" },
    ],
  },
  {
    key: "top_students",
    category: "Top Students",
    match: (cat) => /^top\s+students?$/i.test(String(cat || "").trim()),
    defaultType: "Certificate of Distinction",
    items: [
      { id: "__can_top_1", title: "Top Student Award", group: "Academic Distinction", criteria: "Highest overall average in the class, above 90%.", type: "Certificate of Distinction" },
    ],
  },
  {
    key: "green_cards",
    category: "Green Cards",
    match: (cat) => /^green\s+cards?$/i.test(String(cat || "").trim()),
    defaultType: "Certificate of Recognition",
    items: [
      { id: "__can_gc_bronze", title: "Green Card Award (Bronze)", group: "Cumulative Green Merits", criteria: "25 Green Merits for excellent achievements in school work and behaviour." },
      { id: "__can_gc_silver", title: "Green Card Award (Silver)", group: "Cumulative Green Merits", criteria: "50 Green Merits for excellent achievements in school work and behaviour." },
      { id: "__can_gc_gold", title: "Green Card Award (Gold)", group: "Cumulative Green Merits", criteria: "75 Green Merits for excellent achievements in school work and behaviour." },
      { id: "__can_gc_plat", title: "Green Card Award (Platinum)", group: "Cumulative Green Merits", criteria: "150 Green Merits for excellent achievements in school work and behaviour." },
    ],
  },
  {
    key: "english_token",
    category: "English Token",
    match: (cat) => /^english\s+tokens?$/i.test(String(cat || "").trim()),
    defaultType: "Certificate of Recognition",
    items: [
      { id: "__can_et_gold", title: "English Token Award (Gold)", group: "English Token Tiers", criteria: "100% English token score." },
      { id: "__can_et_silver", title: "English Token Award (Silver)", group: "English Token Tiers", criteria: "English token score above 98%." },
      { id: "__can_et_bronze", title: "English Token Award (Bronze)", group: "English Token Tiers", criteria: "English token score above 95%." },
    ],
  },
  {
    key: "pde",
    category: "PDE",
    match: (cat) => /^pde$|^purpose[- ]driven\s+education$/i.test(String(cat || "").trim()),
    defaultType: "Certificate of Recognition",
    items: [
      { id: "__can_pde_gm", title: "Purpose-Driven Education Goal Master Award", group: "Purpose-Driven Education", criteria: "Consistently achieving personal and academic goals." },
      { id: "__can_pde_ex", title: "Purpose-Driven Education Excellence Award", group: "Purpose-Driven Education", criteria: "Exceptional progress towards personal and academic goals." },
      { id: "__can_pde_res", title: "Purpose-Driven Education Resilience Award", group: "Purpose-Driven Education", criteria: "Perseverance through repeated challenges." },
    ],
  },
  {
    key: "outstanding_student",
    category: "Outstanding Student",
    match: (cat) => /^outstanding\s+students?$/i.test(String(cat || "").trim()),
    defaultType: "Certificate of Recognition",
    items: [
      { id: "__can_os_gold", title: "Outstanding Student Award (Gold)", group: "Outstanding Student Tiers", criteria: "Gold tier recognition for all-round excellence in attitude, service, and academics." },
      { id: "__can_os_silver", title: "Outstanding Student Award (Silver)", group: "Outstanding Student Tiers", criteria: "Silver tier recognition for all-round excellence in attitude, service, and academics." },
      { id: "__can_os_bronze", title: "Outstanding Student Award (Bronze)", group: "Outstanding Student Tiers", criteria: "Bronze tier recognition for all-round excellence in attitude, service, and academics." },
    ],
  },
  {
    key: "excellent_behaviour",
    category: "Excellent Behaviour",
    match: (cat) => /^excellent\s+behaviou?r$/i.test(String(cat || "").trim()),
    defaultType: "Certificate of Recognition",
    items: [
      { id: "__can_eb_gold", title: "Excellent Behaviour Award (Gold)", group: "Behaviour Tiers", criteria: "Gold tier recognition for exemplary conduct and character throughout the semester." },
      { id: "__can_eb_silver", title: "Excellent Behaviour Award (Silver)", group: "Behaviour Tiers", criteria: "Silver tier recognition for consistently positive conduct throughout the semester." },
      { id: "__can_eb_bronze", title: "Excellent Behaviour Award (Bronze)", group: "Behaviour Tiers", criteria: "Bronze tier recognition for commendable behaviour throughout the semester." },
    ],
  },
];
const canonicalForCat = (cat) => CANONICAL_AWARD_GROUPS.find((g) => g.match(cat)) || null;
const findCanonicalAward = (id) => {
  for (const grp of CANONICAL_AWARD_GROUPS) {
    const hit = grp.items.find((a) => a.id === id);
    if (hit) return { grp, item: hit };
  }
  return null;
};
// Categories offered: every grade sees them all (teachers choose); at Midterm only the midterm ones
// (config midtermAwardCategories: Honours & High Honours). Restricted categories only for their givers.
function awardCategoriesFor() {
  const mid = isMidterm() ? (P().midtermAwardCategories || []).map(lc) : null;
  const cats = [...new Set(S.catalogue.map((c) => c.f.Category).filter(Boolean))];
  if (!mid && !cats.some(isSubjectTeacherCat)) {
    const existingStaCat = (S.catalogueAll || []).map((c) => c.f.Category).find(isSubjectTeacherCat);
    cats.push(existingStaCat || "Subject Teacher Award");
  }
  if (!mid && !cats.some(isYoungLeadersCat)) {
    const existingYlCat = (S.catalogueAll || []).map((c) => c.f.Category).find(isYoungLeadersCat);
    cats.push(existingYlCat || "Young Leaders");
  }
  return cats.filter((c) => (!mid || mid.includes(lc(c))) && mayGiveCat(c));
}
// Awards whose name already says "(Midterm)" or "(Finals)" only show in that period.
const periodTagged = (c) => /\((midterm|finals?)\)\s*$/i.test(c.f.Title || "");
// Catch-up (Setup): with the toggle on, midterm-tagged awards stay visible in the Final period for late entries.
const wrongPeriod = (c) => !P().awardCatchup && periodTagged(c) && /\(midterm\)\s*$/i.test(c.f.Title) !== isMidterm();
const isGeneralTA = (c) => Boolean(c && /^(?:subject\s+)?teach(?:er|ing)\s+assistant(?:\s*[-–:]\s*(?:all\s+subjects?|subject|general)|\s*\((?:all\s+subjects?|subject|general)\))?$/i.test(String(c.f.Title || "").trim()));
function awardOptions(cat, selectedId) {
  if (!cat) return `<option value="">Choose a category first</option>`;
  if (isSubjectTeacherCat(cat)) {
    return `<option value="">Choose…</option>` + SUBJECT_TEACHER_AWARDS.map((a) => `<option value="${esc(a.id)}" ${a.id === selectedId ? "selected" : ""}>${esc(a.label)} · All year</option>`).join("");
  }
  const can = canonicalForCat(cat);
  if (can) {
    const existing = S.catalogue.filter((c) => can.match(c.f.Category) && !wrongPeriod(c));
    const existingByTitle = new Map(existing.map((c) => [lc(c.f.Title), c]));
    const visibleCanonical = can.items.filter((a) => !wrongPeriod({ f: { Title: a.title } }));
    const groups = [...new Set(visibleCanonical.map((a) => a.group))];
    const usedIds = new Set();
    const groupedHtml = groups.map((grpName) => {
      const opts = visibleCanonical.filter((a) => a.group === grpName).map((a) => {
        const live = existingByTitle.get(lc(a.title));
        const val = live ? live.id : a.id;
        if (live) usedIds.add(live.id);
        return `<option value="${esc(val)}" ${val === selectedId ? "selected" : ""}>${esc(a.title)} · ${live ? seasonLabel(live.f.Season) : "All year"}${live && advisorOnly(live) ? " · advisors only" : ""}</option>`;
      }).join("");
      return opts ? `<optgroup label="${esc(grpName)}">${opts}</optgroup>` : "";
    }).join("");
    const extra = existing.filter((c) => !usedIds.has(c.id))
      .sort((a, b) => (a.f.Title || "").localeCompare(b.f.Title || ""))
      .map((c) => `<option value="${esc(c.id)}" ${c.id === selectedId ? "selected" : ""}>${esc(c.f.Title)} · ${seasonLabel(c.f.Season)}${advisorOnly(c) ? " · advisors only" : ""}</option>`).join("");
    return `<option value="">Choose…</option>${groupedHtml}${extra ? `<optgroup label="Other in ${esc(cat)}">${extra}</optgroup>` : ""}`;
  }
  const rank = (c) => (c.f.Season === P().semester ? 0 : !c.f.Season || c.f.Season === "Both" ? 1 : 2);   // this semester's first
  const list = S.catalogue.filter((c) => c.f.Category === cat && !wrongPeriod(c)).sort((a, b) => rank(a) - rank(b) || (a.f.Title || "").localeCompare(b.f.Title || ""));
  const sportsOpt = isSportsCat(cat)
    ? `<option value="__sports_tournament" ${selectedId === "__sports_tournament" ? "selected" : ""}>External Tournament Award (tournament + place / sportsmanship) · All year</option>`
    : "";
  return `<option value="">Choose…</option>${sportsOpt}` + list.map((c) => `<option value="${esc(c.id)}" ${c.id === selectedId ? "selected" : ""}>${esc(c.f.Title)}${isGeneralTA(c) ? " (choose subject)" : ""} · ${seasonLabel(c.f.Season)}${advisorOnly(c) ? " · advisors only" : ""}</option>`).join("");
}
function viewAwards(main) {
  const F = S.awForm;
  const grades = P().grades;
  if (!S.awGrade) S.awGrade = advisorGrades()[0] || grades[0];
  const g = S.awGrade;
  const q = lc(S.awSearch);
  const roster = rosterFor(g).filter((s) => !q || lc(`${s.f.FullName} ${s.f.CalledName} ${s.f.Title}`).includes(q));
  // Everyone sees every award given this semester (who gave it, too), so teachers can check before giving one.
  const visible = S.awards.filter((a) => S.awAll || a.f.Grade === g);
  const countFor = (id) => S.awards.filter((a) => a.f.StudentID === id).length;
  const cats = awardCategoriesFor();
  if (F.cat && !cats.includes(F.cat)) Object.assign(F, { cat: "", id: "" });
  const today = new Date().toISOString().slice(0, 10);
  main.innerHTML = `
    <h1>Awards</h1>
    <p class="lede">Tap one or more bobaes, choose the award, then save. Each award is stored with the bobae's ID, so it always lands on the right report card.</p>
    <div id="flash"></div>
    ${!S.lists[L.awards] ? notice("warn", "The Awards list isn't set up yet.") : ""}
    ${!S.catalogue.length ? notice("warn", "The award catalogue is empty. ICT needs to import it on the Setup tab.") : ""}
    <div class="two-col">
      <div>
        <div class="row" style="margin-bottom:12px">
          <label style="max-width:160px"><span>Grade</span><select id="awGrade">${grades.map((x) => `<option ${x === g ? "selected" : ""}>${esc(x)}</option>`).join("")}</select></label>
          <label style="flex:1;min-width:180px"><span>Find a bobae</span><input id="awSearch" placeholder="Name or ID" value="${esc(S.awSearch)}"></label>
          <button class="btn small" id="awAllBtn">Select all shown</button>
          <button class="btn small" id="awClear">Clear</button>
        </div>
        <div class="student-grid">
          ${roster.map((s) => { const n = countFor(s.f.Title); const on = S.awSel.has(s.f.Title); return `
            <button class="stu" data-sid="${esc(s.f.Title)}" aria-pressed="${on}">
              ${n ? `<span class="badge info count" title="Awards this semester">${n}</span>` : ""}
              <div class="stu-photo">${photo(s.f.Title, 56)}</div>
              <div class="called">${esc(s.f.CalledName || s.f.FullName)}</div>
              <div class="full">${esc(s.f.FullName)}</div>
              <div class="id">${esc(s.f.Title)}</div>
              ${on ? `<span class="tick">✓</span>` : ""}
            </button>`; }).join("")}
          ${!roster.length ? `<p class="muted">No bobaes match.</p>` : ""}
        </div>
      </div>
      <div class="card award-panel">
        <h3>Give an award or service points</h3>
        <p class="small muted" id="awSelText"></p>
        <label><span>Category</span><select id="awCat"><option value="">Choose…</option>${cats.map((c) => `<option ${c === F.cat ? "selected" : ""}>${esc(c)}</option>`).join("")}</select></label>
        <label style="margin-top:8px"><span>Award <span class="muted">(labelled Fall, Spring or All year)</span></span><select id="awName" ${F.cat ? "" : "disabled"}>${awardOptions(F.cat, F.id)}</select></label>
        <div id="awCriteria" class="small" style="margin-top:6px"></div>
        <label style="margin-top:8px" id="awTitleWrap" hidden><span id="awTitleLabel">Award title for your subject, in your own words (e.g. ICT: Coding Champion)</span><input id="awTitle" maxlength="120" value="${esc(F.title || "")}"></label>
        <div id="awSportsWrap" hidden style="margin-top:8px;padding:10px;border:1px solid var(--border);border-radius:8px;background:var(--surface-2)">
          <label><span>External tournament name</span><select id="awTourney"></select></label>
          <label id="awTourneyNewWrap" hidden style="margin-top:6px"><span>Add new tournament name</span><input id="awTourneyNew" maxlength="100" placeholder="e.g. QISN Basketball Tournament, Qingdao Volleyball Cup" value="${esc(F.tourneyNew || "")}"></label>
          <label style="margin-top:8px"><span>Place / result <span class="muted">(optional — can be changed anytime)</span></span><select id="awPlace">
            <option value="" ${!F.place ? "selected" : ""}>No place (tournament title only)</option>
            ${SPORTS_PLACES.map((pl) => `<option value="${esc(pl)}" ${F.place === pl ? "selected" : ""}>${esc(pl)}</option>`).join("")}
            <option value="__other__" ${F.place === "__other__" ? "selected" : ""}>Other place / distinction (type below)…</option>
          </select></label>
          <label id="awPlaceOtherWrap" hidden style="margin-top:6px"><span>Type place or distinction</span><input id="awPlaceOther" maxlength="40" placeholder="e.g. 4th Place, Best Defender, Finalist" value="${esc(F.placeOther || "")}"></label>
          <label class="small" style="margin-top:8px"><input type="checkbox" id="awSportsmanship" ${F.sportsmanship ? "checked" : ""}> Add <b>Sportsmanship Award</b> for this tournament</label>
          <p class="small muted" id="awSportsPreview" style="margin:6px 0 0"></p>
        </div>
        <div id="awSubjWrap" hidden style="margin-top:8px">
          <label><span id="awSubjLabel">Subject / area</span><select id="awSubj"></select></label>
          <label id="awSubjOtherWrap" hidden style="margin-top:6px"><span>Type subject or area</span><input id="awSubjOther" maxlength="60" placeholder="e.g. Art, Chinese, Robotics" value="${esc(F.subjOther || "")}"></label>
          <p class="small muted" id="awSubjPreview" style="margin:4px 0 0"></p>
        </div>
        <label style="margin-top:8px" id="awMonthWrap" hidden><span>Month</span><select id="awMonth">${MONTHS.map((m) => `<option ${m === (F.month || MONTHS[new Date().getMonth()]) ? "selected" : ""}>${m}</option>`).join("")}</select></label>
        <label style="margin-top:8px"><span>Certificate type</span><select id="awType">${P().certificateTypes.map((t) => `<option ${t === F.type ? "selected" : ""}>${esc(t)}</option>`).join("")}</select></label>
        <label style="margin-top:8px"><span id="awPointsLabel">Service points (optional). A number like 16, or Gold / Silver / Bronze. Leave blank for a certificate.</span><input id="awPoints" maxlength="20" value="${esc(F.points || "")}"></label>
        <label style="margin-top:8px"><span>One line for the certificate (optional), for example: Project Name: True Frame</span><input id="awDetail" maxlength="120" value="${esc(F.detail || "")}"></label>
        <label class="small" style="margin-top:8px"><input type="checkbox" id="awNoPrint" ${F.noPrint ? "checked" : ""}> Already prepared — the paper certificate exists (for example DHSS or PTL). It is not printed here, but the award still goes on the report card.</label>
        <label style="margin-top:8px"><span>Date</span><input id="awDate" type="date" value="${esc(F.date || today)}"></label>
        <p style="margin-top:12px"><button class="btn primary" id="awSave" disabled>Save award</button></p>
      </div>
    </div>
    <h2>Awards this semester</h2>
    <label class="small"><input type="checkbox" id="awAllGrades" ${S.awAll ? "checked" : ""}> Show all grades</label>
    <div class="table-wrap" style="margin-top:8px"><table>
      <thead><tr><th>Bobae</th><th>ID</th><th>Grade</th><th>Award</th><th>Type</th><th>Points</th><th class="center">Verified</th><th>Date</th><th>Given by</th><th></th></tr></thead>
      <tbody>${visible.sort((a, b) => (b.f.AwardDate || "").localeCompare(a.f.AwardDate || "")).map((a) => `
        <tr><td>${esc(a.f.FullName)}</td><td class="small">${esc(a.f.StudentID)}</td><td>${esc(a.f.Grade)}</td><td data-aw-cell="${a.id}">${esc(a.f.AwardName)}${a.f.Detail ? `<div class="small muted">${esc(a.f.Detail)}</div>` : ""}<div class="small muted">${esc(a.f.Category)}${a.f.NoPrint ? " · already prepared" : ""}</div></td>
        <td class="small">${esc(a.f.CertificateType)}</td><td>${esc(a.f.Points || "")}</td>
        <td class="center">${(a.f.Points || a.f.CertificateType === "Service Points") ? `<span class="small muted">—</span>` : canVerifyAward(a) ? `<input type="checkbox" class="awTblVer" data-ver-aw="${a.id}" ${a.f.Verified ? "checked" : ""} title="${a.f.Verified && a.f.VerifiedBy ? `Verified by ${esc(a.f.VerifiedBy)}` : "Tick to verify"}">` : a.f.Verified ? `<span class="badge ok" title="Verified by ${esc(a.f.VerifiedBy || "")}">✓</span>` : `<span class="small muted">Pending</span>`}</td>
        <td class="small">${esc((a.f.AwardDate || "").slice(0, 10))}</td>
        <td class="small">${a.by === S.me ? "You" : esc(a.byName || a.f.AwardedBy || "")}</td>
        <td class="nowrap">${a.by === S.me || isAdmin() ? `${isSportsCat(a.f.Category) ? `<button class="btn small" data-edit-aw="${a.id}" style="margin-right:4px">Edit</button>` : ""}<button class="btn small danger" data-del="${a.id}">Delete</button>` : ""}</td></tr>`).join("")}
        ${!visible.length ? `<tr><td colspan="10" class="muted">None yet.</td></tr>` : ""}
      </tbody></table></div>`;
  const current = () => {
    const val = $("#awName").value;
    const sta = SUBJECT_TEACHER_AWARDS.find((a) => a.id === val);
    if (sta) {
      return {
        id: sta.id,
        _sta: sta,
        f: {
          Title: sta.prefix,
          Category: $("#awCat").value || "Subject Teacher Award",
          CertificateType: "Teacher Award",
          Season: "Both",
          Criteria: sta.criteria,
          Active: true,
        },
      };
    }
    if (val === "__sports_tournament") {
      return {
        id: "__sports_tournament",
        _sports: true,
        f: {
          Title: "External Tournament Award",
          Category: $("#awCat").value || "Sports",
          CertificateType: "Certificate of Recognition",
          Season: "Both",
          Criteria: "For external sports tournaments outside school. Pick an existing tournament or add a new tournament name, select the place (or leave blank), and optionally add the Sportsmanship Award.",
          CustomTitle: false,
          Active: true,
        },
      };
    }
    const canHit = findCanonicalAward(val);
    if (canHit) {
      return {
        id: canHit.item.id,
        _canonical: canHit,
        f: {
          Title: canHit.item.title,
          Category: $("#awCat").value || canHit.grp.category,
          CertificateType: canHit.item.type || canHit.grp.defaultType || "Certificate of Recognition",
          Season: canHit.item.season || "Both",
          Criteria: canHit.item.criteria,
          Active: true,
        },
      };
    }
    return S.catalogue.find((x) => x.id === val);
  };
  const askSubject = (c) => Boolean(c && (c._sta || isGeneralTA(c)));
  const subjectGroups = (() => {
    const base = ["Art", "Biology", "Business", "Chemistry", "Chinese", "Computer Science", "Drama", "Economics", "English", "Geography", "History", "ICT", "Library", "Mathematics", "Music", "PE", "Physics", "Science", "Social Studies"];
    const activeSubs = (S.subjects || []).filter((s) => s.f.PrintsOnCard !== false && s.f.Title);
    const gradeSubs = [];
    const seen = new Set();
    for (const s of activeSubs.filter((x) => x.f.Grade === g)) {
      const t = String(s.f.Title).trim();
      if (t && !seen.has(lc(t))) { seen.add(lc(t)); gradeSubs.push(t); }
    }
    const otherSubs = [];
    const addOther = (t) => {
      const clean = String(t || "").trim();
      if (clean && !seen.has(lc(clean))) { seen.add(lc(clean)); otherSubs.push(clean); }
    };
    for (const s of activeSubs) {
      const t = String(s.f.Title).trim();
      addOther(t);
      const stripped = t.replace(/^(IGCSE|AS|A2|A[- ]?Level)\s+/i, "").trim();
      if (stripped && stripped !== t) addOther(stripped);
    }
    base.forEach(addOther);
    otherSubs.sort((a, b) => a.localeCompare(b));
    return { gradeSubs, otherSubs };
  })();
  const subjSel = $("#awSubj");
  const renderSubjOptions = (selVal) => {
    const opt = (s) => `<option value="${esc(s)}" ${s === selVal ? "selected" : ""}>${esc(s)}</option>`;
    const gHtml = subjectGroups.gradeSubs.length
      ? `<optgroup label="Subjects in ${esc(g)}">${subjectGroups.gradeSubs.map(opt).join("")}</optgroup>`
      : "";
    const oHtml = subjectGroups.otherSubs.length
      ? `<optgroup label="All school subjects">${subjectGroups.otherSubs.map(opt).join("")}</optgroup>`
      : "";
    subjSel.innerHTML = `<option value="">Choose subject…</option>${gHtml}${oHtml}<option value="__other__" ${selVal === "__other__" ? "selected" : ""}>Other (type below)…</option>`;
  };
  renderSubjOptions(F.subj || "");
  const pickedSubj = () => (subjSel.value === "__other__" ? $("#awSubjOther").value.replace(/\s+/g, " ").trim() : subjSel.value);
  // Collect known external tournament names from existing Sports catalogue items + Sports awards already saved this semester.
  const cleanTourneyBase = (raw) => String(raw || "")
    .replace(/\s*\((?:midterm|finals?|1st\s*place|2nd\s*place|3rd\s*place|champion|runner[- ]?up|mvp|sportsmanship(?:\s+award)?)\)\s*$/ig, "")
    .replace(/\s*[–—-]\s*(?:1st\s*place|2nd\s*place|3rd\s*place|\d+(?:st|nd|rd|th)\s*place|champion|runner[- ]?up|mvp|sportsmanship(?:\s+award)?)\s*$/ig, "")
    .replace(/\s+/g, " ").trim();
  const knownTournaments = (() => {
    const map = new Map();
    const addT = (s) => {
      const clean = cleanTourneyBase(s);
      if (!clean || /^sportsmanship(?:\s+award)?$/i.test(clean) || /^external\s+tournament/i.test(clean)) return;
      if (!map.has(lc(clean))) map.set(lc(clean), clean);
    };
    (S.catalogue || []).filter((c) => isSportsCat(c.f.Category)).forEach((c) => addT(c.f.Title));
    (S.awards || []).filter((a) => isSportsCat(a.f.Category)).forEach((a) => addT(a.f.AwardName));
    return [...map.values()].sort((a, b) => a.localeCompare(b));
  })();
  const tourneySel = $("#awTourney");
  const initTourney = F.tourney && (F.tourney === "__new__" || knownTournaments.includes(F.tourney))
    ? F.tourney
    : (knownTournaments.length ? "" : "__new__");
  tourneySel.innerHTML = `<option value="">Choose tournament…</option>${knownTournaments.map((t) => `<option value="${esc(t)}" ${t === initTourney ? "selected" : ""}>${esc(t)}</option>`).join("")}<option value="__new__" ${initTourney === "__new__" ? "selected" : ""}>+ Add new tournament…</option>`;
  const pickedTourney = () => (tourneySel.value === "__new__" ? $("#awTourneyNew").value.replace(/\s+/g, " ").trim() : tourneySel.value);
  const pickedPlace = () => ($("#awPlace").value === "__other__" ? $("#awPlaceOther").value.replace(/\s+/g, " ").trim() : $("#awPlace").value);
  const buildSportsAwardNames = () => {
    const t = pickedTourney();
    if (!t) return [];
    const pl = pickedPlace();
    const sp = Boolean($("#awSportsmanship").checked);
    const out = [];
    if (pl) out.push(`${t} – ${pl}`);
    if (sp) out.push(`${t} – Sportsmanship Award`);
    if (!out.length) out.push(t);
    return out;
  };
  // Subject Teacher Awards (Best in / Most Improved / High Achievement) have no per-teacher cap:
  // teachers can award all three per class/grade and to multiple bobaes (e.g. ties or class levels).
  // Only the personal custom-title Teacher Award (CustomTitle = Yes, e.g. Good Samaritan) is 1 per semester per teacher.
  const isCustomTeacherAward = (c) => Boolean(c && !c._sta && !c._sports && !isSportsCat(c.f.Category) && c.f.CustomTitle && c.f.CertificateType !== "Service Points");
  const myCustomTeacherAwards = () => S.awards.filter((a) => {
    if (a.by !== S.me || a.f.CertificateType === "Service Points") return false;
    if (isSubjectTeacherCat(a.f.Category) || isSportsCat(a.f.Category) || /^(?:best\s+in|most\s+improved|high\s+achiev(?:e)?ment)\b/i.test(a.f.AwardName || "")) return false;
    const catMatch = S.catalogue.some((x) => x.f.Category === a.f.Category && x.f.CustomTitle && x.f.CertificateType !== "Service Points");
    return catMatch && !S.catalogue.some((x) => x.f.Title === a.f.AwardName && !x.f.CustomTitle);
  });
  const updSel = () => {
    const n = S.awSel.size, c = current();
    const names = [...S.awSel].map((id) => studentById(id)?.f.CalledName || id);
    $("#awSelText").textContent = n ? `${n} selected: ${names.slice(0, 6).join(", ")}${n > 6 ? "…" : ""}` : "No bobaes selected yet.";
    $("#awTitleWrap").hidden = !(c && c.f.CustomTitle);
    const tl = $("#awTitleLabel");
    if (tl) tl.textContent = "Award title for your subject, in your own words (e.g. ICT: Coding Champion)";
    const ti = $("#awTitle");
    if (ti) ti.placeholder = "";
    const isSportsBuilder = Boolean(c && c._sports);
    $("#awSportsWrap").hidden = !isSportsBuilder;
    $("#awTourneyNewWrap").hidden = !(isSportsBuilder && tourneySel.value === "__new__");
    $("#awPlaceOtherWrap").hidden = !(isSportsBuilder && $("#awPlace").value === "__other__");
    const spv = $("#awSportsPreview");
    if (spv) {
      if (!isSportsBuilder) spv.textContent = "";
      else {
        const spNames = buildSportsAwardNames();
        spv.textContent = !spNames.length
          ? "Pick a tournament above or choose “+ Add new tournament…”."
          : spNames.length === 1
            ? `Prints on report card & certificate as: ${spNames[0]}`
            : `Will save 2 awards per bobae: (1) ${spNames[0]}  &  (2) ${spNames[1]}`;
      }
    }
    const needSubj = askSubject(c);
    $("#awSubjWrap").hidden = !needSubj;
    const sl = $("#awSubjLabel");
    if (sl) sl.textContent = c && c._sta ? `Subject (${g} subjects listed first)` : "Subject / area (for Teacher Assistant)";
    $("#awSubjOtherWrap").hidden = !(needSubj && subjSel.value === "__other__");
    const pv = $("#awSubjPreview");
    if (pv) {
      if (!needSubj) pv.textContent = "";
      else if (c && c._sta) pv.textContent = pickedSubj() ? `Prints on report card & certificate as: ${c._sta.prefix} ${pickedSubj()}` : `Pick a subject above (e.g. ${c._sta.prefix} English).`;
      else pv.textContent = pickedSubj() ? `Prints on report card as: Teacher Assistant – ${pickedSubj()}` : "Pick a subject above (e.g. Art, Chinese, ICT, Library).";
    }
    $("#awMonthWrap").hidden = !(c && c.f.AskMonth);
    const isPoints = c && c.f.CertificateType === "Service Points";
    $("#awPointsLabel").textContent = isPoints ? "Service points (required): a number like 16, or Gold / Silver / Bronze." : "Service points (optional). A number like 16, or Gold / Silver / Bronze. Leave blank for a certificate.";
    const blocked = c ? [...new Set([...S.awSel].map((id) => studentById(id)?.f.Grade).filter((g) => !mayGive(c, g)))] : [];
    const isCTA = isCustomTeacherAward(c);
    const myCTA = isCTA ? myCustomTeacherAwards() : [];
    const ctaBlocked = isCTA && !isAdmin() && !isPrincipal() && (myCTA.length >= 1 || n > 1);
    const ctaWarn = ctaBlocked
      ? (myCTA.length >= 1
        ? notice("warn", `<b>Limit reached (1 per semester).</b> You have already given your personal Teacher Award this semester to <b>${esc(myCTA[0].f.FullName || myCTA[0].f.StudentID)}</b> (${esc(myCTA[0].f.AwardName)}). Delete that row in the table below first if you want to change your choice.`)
        : notice("warn", `<b>Select 1 bobae only.</b> Each teacher may give <b>one</b> personal Teacher Award (custom title) per semester.`))
      : (isCTA ? `<p class="small muted">Limit: 1 personal Teacher Award (custom title) per semester per teacher${myCTA.length ? ` (you have given ${myCTA.length})` : ""}.</p>` : "");
    $("#awCriteria").innerHTML = (c && c.f.Criteria ? notice("", `<b>Criteria:</b> ${esc(c.f.Criteria)}`) : "")
      + (blocked.length ? notice("warn", `<b>Advisors only.</b> Only the ${blocked.map(esc).join(" / ")} advisor or co-advisor can give this award. Please pass the name to them.`)
        : advisorOnly(c) ? `<p class="small muted">Advisors only: you're the advisor for this grade.</p>` : "")
      + ctaWarn;
    const sportsReady = !isSportsBuilder || (pickedTourney() && ($("#awPlace").value !== "__other__" || pickedPlace()));
    const ready = n && c && !blocked.length && !ctaBlocked && sportsReady && (!c.f.CustomTitle || $("#awTitle").value.trim()) && (!needSubj || pickedSubj()) && (!isPoints || $("#awPoints").value.trim());
    $("#awSave").disabled = !ready;
  };
  const remember = () => Object.assign(S.awForm, { cat: $("#awCat").value, id: $("#awName").value, type: $("#awType").value, points: $("#awPoints").value,
    date: $("#awDate").value, month: $("#awMonth").value, title: $("#awTitle").value, subj: $("#awSubj").value, subjOther: $("#awSubjOther").value,
    tourney: $("#awTourney").value, tourneyNew: $("#awTourneyNew").value, place: $("#awPlace").value, placeOther: $("#awPlaceOther").value, sportsmanship: $("#awSportsmanship").checked,
    detail: $("#awDetail").value, noPrint: $("#awNoPrint").checked });
  ["#awType", "#awPoints", "#awDate", "#awMonth", "#awTitle", "#awSubj", "#awSubjOther", "#awTourney", "#awTourneyNew", "#awPlace", "#awPlaceOther", "#awSportsmanship", "#awDetail", "#awNoPrint"].forEach((s) => ($(s).oninput = $(s).onchange = () => { remember(); updSel(); }));
  $("#awGrade").onchange = (e) => { S.awGrade = e.target.value; S.awSel.clear(); render(); };
  const search = $("#awSearch");
  search.oninput = () => { S.awSearch = search.value; const pos = search.selectionStart; render(); const s2 = $("#awSearch"); s2.focus(); s2.setSelectionRange(pos, pos); };
  $("#awAllBtn").onclick = () => { roster.forEach((s) => S.awSel.add(s.f.Title)); render(); };
  $("#awClear").onclick = () => { S.awSel.clear(); render(); };
  $("#awAllGrades").onchange = (e) => { S.awAll = e.target.checked; render(); };
  $$(".stu").forEach((b) => (b.onclick = () => { const id = b.dataset.sid; S.awSel.has(id) ? S.awSel.delete(id) : S.awSel.add(id); render(); }));
  const cat = $("#awCat"), nm = $("#awName"), ty = $("#awType");
  cat.onchange = () => {
    nm.disabled = !cat.value;
    const defaultId = isSportsCat(cat.value) ? "__sports_tournament" : "";
    nm.innerHTML = awardOptions(cat.value, defaultId);
    if (defaultId) nm.value = defaultId;
    const can = canonicalForCat(cat.value);
    if (isSubjectTeacherCat(cat.value) && P().certificateTypes.includes("Teacher Award")) ty.value = "Teacher Award";
    else if (can && P().certificateTypes.includes(can.defaultType)) ty.value = can.defaultType;
    else if (isSportsCat(cat.value) && P().certificateTypes.includes("Certificate of Recognition")) ty.value = "Certificate of Recognition";
    remember(); updSel();
  };
  nm.onchange = () => {
    const c = current();
    if (c && P().certificateTypes.includes(c.f.CertificateType)) ty.value = c.f.CertificateType;
    if (askSubject(c) && !subjSel.value && !c._sta && /library/i.test(c.f.Category || "")) subjSel.value = "Library";
    remember(); updSel();
  };
  $("#awSave").onclick = async () => {
    const c = current(); if (!c) return;
    if ([...S.awSel].some((id) => !mayGive(c, studentById(id)?.f.Grade))) return flash("warn", "This award can only be given by the bobae's advisor, co-advisor, or division head.");
    if (!mayGiveCat(c.f.Category)) return flash("warn", `${c.f.Category} can only be given by ${catGivers(c.f.Category).map(nameOf).join(", ")}.`);
    // What prints on the report card: sports tournament (+ place / sportsmanship), "Best in / Most Improved in / High Achievement in Subject", teacher's own title, "Teacher Assistant – Subject", "Award – Month", or the catalogue name.
    // Midterm awards are marked "(Midterm)" so they're told apart from the Final ones (unless the name already says so).
    const cleanBaseTitle = String(c.f.Title || "").replace(/\s*\((?:subject|general|all subjects?)\)\s*$/i, "").trim();
    const midSuffix = isMidterm() && !periodTagged(c) ? " (Midterm)" : "";
    const awardNames = c._sports
      ? buildSportsAwardNames().map((n) => n + midSuffix)
      : [(c._sta
        ? `${c._sta.prefix} ${pickedSubj()}`
        : c.f.CustomTitle
          ? $("#awTitle").value.replace(/\s+/g, " ").trim()
          : askSubject(c)
            ? `${cleanBaseTitle} – ${pickedSubj()}`
            : c.f.AskMonth ? `${c.f.Title} – ${$("#awMonth").value}` : c.f.Title) + midSuffix];
    if (!awardNames.length) return;
    const awardName = awardNames.join(" & ");
    const ids = [...S.awSel];
    // Duplicate check across all teachers: same bobae, same award this semester (ignoring the "(Midterm)" tag).
    const base = (n) => lc(n).replace(/\s*\(midterm\)\s*$/, "");
    const dupes = [];
    for (const id of ids) {
      for (const aw of awardNames) {
        const hit = S.awards.find((a) => a.f.StudentID === id && base(a.f.AwardName) === base(aw));
        if (hit) dupes.push([id, hit]);
      }
    }
    if (dupes.length && !confirm(`Already given this semester:\n${dupes.slice(0, 8).map(([id, a]) => `• ${studentById(id)?.f.CalledName || id}: "${a.f.AwardName}" by ${a.by === S.me ? "you" : a.byName || a.f.AwardedBy}`).join("\n")}${dupes.length > 8 ? "\n…" : ""}\n\nGive it again anyway?`)) return;
    if (isCustomTeacherAward(c)) {
      const mine = myCustomTeacherAwards();
      if (mine.length + ids.length > 1) {
        if (!isAdmin() && !isPrincipal()) {
          return flash("warn", mine.length
            ? `Only 1 personal Teacher Award (custom title) is allowed per semester per teacher. You already gave "${mine[0].f.AwardName}" to ${mine[0].f.FullName || mine[0].f.StudentID} — delete it below first to change your choice.`
            : "Only 1 personal Teacher Award (custom title) is allowed per semester per teacher. Please select 1 bobae only.");
        }
        if (!confirm(`Each teacher gives only ONE personal Teacher Award (custom title) per semester. You have already given ${mine.length} this semester. Save anyway (admin override)?`)) return;
      }
    }
    $("#awSave").disabled = true; $("#awSave").textContent = "Saving…";
    try {
      const url = itemsUrl(L.awards), points = $("#awPoints").value.trim(), date = $("#awDate").value;
      const validIds = ids.filter((id) => studentById(id));
      const savedTourney = c._sports ? pickedTourney() : "";
      const requests = [];
      for (const id of validIds) {
        const s = studentById(id).f;
        for (const aw of awardNames) {
          requests.push({ method: "POST", url, body: { fields: {
            Title: id, StudentID: id, FullName: s.FullName, CalledName: s.CalledName || "", Grade: s.Grade,
            Category: c.f.Category, AwardName: aw, CertificateType: ty.value, Points: points,
            ...term(), AwardDate: date ? date + "T00:00:00Z" : null, AwardedBy: S.meName,
            Detail: $("#awDetail").value.replace(/\s+/g, " ").trim(), NoPrint: !!$("#awNoPrint").checked, Printed: false } } });
        }
      }
      const res = await batch(requests);
      const bad = batchFailures(res);
      const savedNames = validIds.map((id) => { const s = studentById(id)?.f; return s ? `${s.FullName}${s.CalledName ? ` (${s.CalledName})` : ""} [${s.Grade}]` : id; });
      const isGreenCard = /\bgreen\s*card/i.test(c.f.Category || "") || /\bgreen\s*card/i.test(awardName);
      await loadAwards();
      S.awSel.clear(); S.awForm.title = ""; S.awForm.points = ""; S.awForm.detail = ""; S.awForm.noPrint = false; S.awForm.sportsmanship = false;
      if (savedTourney) { S.awForm.tourney = savedTourney; S.awForm.tourneyNew = ""; }
      render();
      if (bad.length) {
        flash("error", `${bad.length} award(s) could not be saved: ${bad[0]?.body?.error?.message || ""}`);
      } else if (isGreenCard) {
        const peterEmail = "pgao@zhongshischool.org";
        const note = `Hi Peter,\n\nGreen Card award updated in the Reporting Portal (${P().semester} ${P().academicYear}) and ready for printing:\n• Award: ${awardName}\n• Bobaes: ${savedNames.join(", ")}\n\nThank you,\n${S.meName}`;
        const mailHref = `mailto:${peterEmail}?subject=${encodeURIComponent(`Green Card ready to print — ${awardName}`)}&body=${encodeURIComponent(note)}`;
        const f = $("#flash");
        if (f) {
          f.innerHTML = `<div class="notice ok" style="display:flex;gap:10px;align-items:center;justify-content:space-between;flex-wrap:wrap">
            <span><b>Saved "${esc(awardName)}" for ${validIds.length} bobae${validIds.length > 1 ? "s" : ""}.</b> Reminder: <b>Peter Gao</b> prints Green Cards — please inform him now.</span>
            <span class="row" style="gap:6px">
              <a class="btn small primary" href="${esc(mailHref)}">Email Peter Gao</a>
              <button type="button" class="btn small" id="copyPeterNote">Copy note for Peter</button>
            </span>
          </div>`;
          const cp = $("#copyPeterNote");
          if (cp) cp.onclick = async () => { try { await navigator.clipboard.writeText(note); cp.textContent = "Copied ✓"; } catch (_) { flash("ok", "Ready to paste to Peter Gao."); } };
        }
      } else {
        flash("ok", `Saved "${awardName}" for ${validIds.length} bobae${validIds.length > 1 ? "s" : ""}.`);
      }
    } catch (e) {
      $("#awSave").disabled = false; $("#awSave").textContent = "Save award";
      flash("error", `Couldn't save award: ${e && e.message ? e.message : "network error"}. Please try again.`);
    }
  };
  $$("[data-edit-aw]").forEach((b) => (b.onclick = () => {
    const id = b.dataset.editAw;
    const aw = S.awards.find((x) => x.id === id);
    const cell = $(`[data-aw-cell="${id}"]`);
    if (!aw || !cell || cell.dataset.editing) return;
    cell.dataset.editing = "1";
    const raw = String(aw.f.AwardName || "").trim();
    const parts = raw.split(/\s+[–—-]\s+/);
    const baseT = parts[0] || raw;
    const curSuffix = parts.length > 1 ? parts.slice(1).join(" – ").trim() : "";
    const placeChoices = [...SPORTS_PLACES, "Sportsmanship Award"];
    const isKnownPlace = !curSuffix || placeChoices.includes(curSuffix);
    cell.innerHTML = `<div class="row" style="gap:6px;flex-wrap:wrap;align-items:center">
      <input type="text" data-ed-t="${id}" value="${esc(baseT)}" maxlength="100" placeholder="Tournament name" style="min-width:170px;flex:1">
      <select data-ed-p="${id}" style="width:auto;min-width:140px">
        <option value="" ${!curSuffix ? "selected" : ""}>No place</option>
        ${placeChoices.map((pl) => `<option value="${esc(pl)}" ${curSuffix === pl ? "selected" : ""}>${esc(pl)}</option>`).join("")}
        <option value="__other__" ${!isKnownPlace ? "selected" : ""}>Other…</option>
      </select>
      <input type="text" data-ed-o="${id}" value="${esc(!isKnownPlace ? curSuffix : "")}" maxlength="40" placeholder="Type place" style="width:120px" ${isKnownPlace ? "hidden" : ""}>
      <button type="button" class="btn small primary" data-ed-save="${id}">Save</button>
      <button type="button" class="btn small" data-ed-cancel="${id}">Cancel</button>
    </div>`;
    const pSel = $(`[data-ed-p="${id}"]`), oInp = $(`[data-ed-o="${id}"]`);
    pSel.onchange = () => { oInp.hidden = pSel.value !== "__other__"; if (!oInp.hidden) oInp.focus(); };
    $(`[data-ed-cancel="${id}"]`).onclick = () => render();
    $(`[data-ed-save="${id}"]`).onclick = async () => {
      const tVal = $(`[data-ed-t="${id}"]`).value.replace(/\s+/g, " ").trim();
      const pVal = pSel.value === "__other__" ? oInp.value.replace(/\s+/g, " ").trim() : pSel.value;
      if (!tVal) return flash("warn", "Enter a tournament name.");
      const nextName = pVal ? `${tVal} – ${pVal}` : tVal;
      const saveBtn = $(`[data-ed-save="${id}"]`);
      saveBtn.disabled = true; saveBtn.textContent = "Saving…";
      try {
        await graph("PATCH", `${itemsUrl(L.awards)}/${id}/fields`, { AwardName: nextName });
        await loadAwards();
        render();
        flash("ok", `Updated award to "${nextName}".`);
      } catch (e) {
        flash("error", e.message || "Couldn't update award.");
        saveBtn.disabled = false; saveBtn.textContent = "Save";
      }
    };
  }));
  $$("[data-ver-aw]").forEach((cb) => (cb.onchange = async () => {
    const id = cb.dataset.verAw;
    const on = cb.checked;
    try {
      await graph("PATCH", `${itemsUrl(L.awards)}/${id}/fields`, { Verified: on, VerifiedBy: on ? S.meName : "" });
      const a = S.awards.find((x) => x.id === id);
      if (a) { a.f.Verified = on; a.f.VerifiedBy = on ? S.meName : ""; }
      flash("ok", on ? "Award verified." : "Verification cleared.");
    } catch (e) {
      cb.checked = !on;
      flash("error", "Could not save verification — ask ICT to re-run Setup → 4 - Permissions.");
    }
  }));
  $$("[data-del]").forEach((b) => (b.onclick = async () => {
    if (!confirm("Delete this award?")) return;
    try { await graph("DELETE", `${itemsUrl(L.awards)}/${b.dataset.del}`); await loadAwards(); render(); } catch (e) { flash("error", e.message); }
  }));
  updSel();
}

// ── Export (admin) ───────────────────────────────────────────
function marksExportRows(g) {
  const rows = S.marks[g] || [];
  const out = [];
  const subjOrder = (r) => { const s = S.subjects.find((x) => x.f.Grade === g && x.f.Title === r.f.Subject); return s ? (s.f.SortOrder ?? 999) : 999; };
  for (const st of rosterFor(g)) {
    const id = st.f.Title;
    const comment = (S.comments.find((c) => c.f.StudentID === id && c.f.Grade === g)?.f.Comment || "").trim();
    const mine = rows.filter((r) => r.f.StudentID === id)
      .sort((a, b) => (a.f.SubjectType || "I").localeCompare(b.f.SubjectType || "I") || subjOrder(a) - subjOrder(b));
    const base = { Student_ID: id, Student_Name: st.f.FullName, Called_Name: st.f.CalledName || "", DOB: st.f.DOB || "", Grade: g, Advisor: advisorName(g),
      Department: st.f.Department || "", Grading_Period: `${P().semester} Semester` };
    if (!mine.length) { if (comment) out.push({ ...base, Teacher_Comments: comment }); continue; }
    for (const r of mine) out.push({ ...base,
      Subject_Name: subjectDisplay(r.f), Subject_Type: r.f.SubjectType || "I",
      Score: blank(r.f.Score) ? "" : r.f.Score, Behaviour: blank(r.f.Behaviour) ? "" : r.f.Behaviour,
      Subject_Remark: r.f.Remark || "", Teacher_Comments: comment, Subject_Teacher: r.byName || r.f.TeacherName || "" });
  }
  return out;
}
function gradeChecks(g) {
  const rows = S.marks[g] || [];
  const classes = groupClasses(rows);
  const seen = new Map(), dupes = [];
  // A duplicate is the same bobae in the same subject AND level under two teachers. Different levels of one subject
  // (AS Chinese + Chinese (HSK5)) are allowed; they're listed as a note only. Neither ever blocks entering marks.
  for (const r of rows) { const k = r.f.StudentID + "|" + r.f.Subject + "|" + (r.f.ClassLevel || ""); if (seen.has(k) && seen.get(k).by !== r.by) dupes.push([seen.get(k), r]); else seen.set(k, r); }
  const bySubj = {}; for (const r of rows) (bySubj[r.f.StudentID + "|" + r.f.Subject] = bySubj[r.f.StudentID + "|" + r.f.Subject] || []).push(r);
  const multiLevel = Object.values(bySubj).filter((l) => new Set(l.map((r) => r.f.ClassLevel || "")).size > 1)
    .map((l) => `${l[0].f.CalledName || l[0].f.FullName}: ${l.map((r) => `${r.f.ClassLevel || r.f.Subject} (${r.byName || r.f.TeacherName})`).join(" + ")}`);
  // Grouped for the badge: "ICT: Teacher A + Teacher B (20 bobaes)".
  const dupGroups = Object.values(dupes.reduce((m, [a, b]) => { const t = [a.byName || a.f.TeacherName, b.byName || b.f.TeacherName].sort().join(" + "), k = a.f.Subject + "|" + t;
    (m[k] = m[k] || { subject: a.f.Subject, teachers: t, names: [] }).names.push(a.f.CalledName || a.f.FullName); return m; }, {}));
  const notInRoster = rows.filter((r) => !studentById(r.f.StudentID));
  return { rows: rows.length, missing: rows.filter((r) => blank(r.f.Score) || blank(r.f.Behaviour)).length,
    open: classes.filter((c) => !c.submitted), classes: classes.length, dupes, dupGroups, multiLevel, notInRoster,
    comments: rosterFor(g).filter((s) => S.comments.some((c) => c.f.StudentID === s.f.Title && c.f.Grade === g && (c.f.Comment || "").trim())).length };
}
function download(wb, name) { XLSX.writeFile(wb, name); }
function sheetBook(rows, sheetName) { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), sheetName); return wb; }
// Awards in the column layout the generator reads (Student ID first, so it matches exactly).
function awardsForGenerator(grade) {
  return S.awards.filter((a) => !grade || a.f.Grade === grade)
    .sort((a, b) => (a.f.Grade || "").localeCompare(b.f.Grade || "") || (a.f.FullName || "").localeCompare(b.f.FullName || ""))
    .map((a) => { const s = studentById(a.f.StudentID)?.f || a.f; return {
      Student_ID: a.f.StudentID, Student_Name: s.FullName, Grade: a.f.Grade, Award: a.f.AwardName,
      Recognition: a.f.CertificateType, Points: a.f.Points || "", Date: (a.f.AwardDate || "").slice(0, 10) }; });
}
const yearLong = () => { const [a, b] = P().academicYear.split("-"); return b ? `${a}–${a.slice(0, 2)}${b}` : P().academicYear; };
// Hand one grade to the report card generator (same site, /cards/) — no files downloaded or uploaded.
// The generator reads the hand-off once and deletes it straight away.
function openGenerator(g) {
  const roster = rosterFor(g);
  const payload = { createdAt: Date.now(), by: S.meName, marks: marksExportRows(g), awards: awardsForGenerator(g), attendance: S.attendance ? S.attendance.rows : null,
    meta: { grade: g, advisor: advisorName(g), department: roster[0]?.f.Department || "", gradingPeriod: `${P().semester} Semester`, schoolYear: yearLong() } };
  try { localStorage.setItem("wzfs_reporting_handoff_v1", JSON.stringify(payload)); }
  catch (e) { return flash("error", "Your browser blocked the hand-off (storage full or private mode). Use “Download files instead” below."); }
  const w = window.open("cards/index.html", "_blank");
  if (!w) flash("warn", "Your browser blocked the new tab. Allow pop-ups for this site, then click Generate again.");
}
function viewExport(main) {
  const tag = `${P().semester}${P().academicYear.slice(0, 4)}`;
  const headOnly = !isReportTeam() && headGrades().length > 0;
  const grades = P().grades.filter((g) => rosterFor(g).length && (!headOnly || headGrades().includes(g)));
  const scopedAwards = headOnly ? S.awards.filter((a) => grades.includes(a.f.Grade)) : S.awards;
  const totals = { certs: 0, points: 0 };
  const rows = grades.map((g) => {
    const c = gradeChecks(g), n = rosterFor(g).length;
    const aw = scopedAwards.filter((a) => a.f.Grade === g), certs = aw.filter((a) => !a.f.Points).length, pts = aw.length - certs;
    totals.certs += certs; totals.points += pts;
    const ready = c.classes > 0 && !c.open.length && !c.missing && c.comments === n && !c.dupes.length;
    // At Final, report cards wait for the Principal's go-ahead (Principal review tab).
    const ok = approvalFor(g), approved = isMidterm() || !!ok;
    return { g, c, n, certs, pts, ready, ok, approved, changed: ok && lastChange(g) > ok.at };
  });
  const readyCount = rows.filter((r) => r.ready).length;
  const restricted = new Set(teacherCatalogue().filter(advisorOnly).map((c) => lc(c.f.Category + "|" + c.f.Title)));
  const odd = scopedAwards.filter((a) => restricted.has(lc(a.f.Category + "|" + a.f.AwardName))
    && !advisorEmails(a.f.Grade).includes(a.by)
    && !isDivisionHeadOf(a.f.Grade, a.by)
    && !P().admins.map(lc).includes(a.by)
    && !(P().principals || []).map(lc).includes(a.by));
  const offCat = scopedAwards.filter((a) => !mayGiveCat(a.f.Category, a.by));
  const byCat = Object.entries(scopedAwards.reduce((m, a) => ((m[a.f.Category || "Other"] = (m[a.f.Category || "Other"] || 0) + 1), m), {})).sort((a, b) => b[1] - a[1]);
  main.innerHTML = `
    <h1>Report cards${headOnly ? ` · ${esc(grades[0])}–${esc(grades.slice(-1)[0])}` : ""}</h1>
    <p class="lede"><span class="badge info">${esc(P().semester)} ${esc(P().academicYear)}</span> Check each grade is complete, then click <b>Generate</b>. The report cards open in a new tab, ready to check and print. No files to download or upload.</p>
    <div id="flash"></div>
    ${isMidterm() ? notice("warn", `The reporting period is <b>Midterm</b>, so these are mid-term marks. For end-of-semester report cards, ICT switches the period to <b>Final</b>.`) : ""}
    <div class="stats">
      <div class="stat"><div class="k">Grades ready</div><div class="v">${readyCount} / ${rows.length}</div></div>
      <div class="stat"><div class="k">Certificates</div><div class="v">${totals.certs}</div></div>
      <div class="stat"><div class="k">Service points entries</div><div class="v">${totals.points}</div></div>
      <div class="stat"><div class="k">Attendance</div><div class="v" style="font-size:15px">${S.attendance ? `✓ ${esc(S.attendance.name)}<div class="small muted">${S.attendance.rows.length} rows</div>` : `<span class="muted">Not added</span>`}</div></div>
    </div>
    <div class="card">
      <h3>Attendance sheet</h3>
      <p class="small muted" style="margin-top:0">Download the live attendance template (pre-filled with current grades and Student IDs) for co-advisors to complete, then upload the filled file here. It's used for every grade you generate in this session.</p>
      <div class="row" style="align-items:flex-end;gap:10px;flex-wrap:wrap">
        <label style="max-width:340px"><span>Upload filled attendance file</span><input type="file" id="attFile" accept=".xlsx,.xls,.csv"></label>
        <label style="max-width:140px"><span>School days (optional)</span><input type="number" id="attDays" min="1" max="365" placeholder="e.g. 90" value="${esc(S.attDays || "")}"></label>
        <button type="button" class="btn small" id="attTpl">Download attendance template (.xlsx)</button>
        ${S.attendance ? `<button type="button" class="btn small" id="attClear">Remove</button>` : ""}
        <button type="button" class="btn small" id="reload">↻ Reload latest marks and awards</button>
      </div>
    </div>
    <div class="table-wrap"><table>
      <thead><tr><th>Grade</th><th class="num">Bobaes</th><th>Marks</th><th class="num">Advisor comments</th><th>Awards</th><th>Status</th><th></th></tr></thead>
      <tbody>${rows.map(({ g, c, n, certs, pts, ready, ok, approved, changed }) => `
        <tr><td><b>${esc(g)}</b><div class="small muted">${esc(advisorName(g))}</div></td><td class="num">${n}</td>
          <td class="small">${!c.classes ? `<span class="badge">No classes yet</span>` : c.open.length ? `<span class="badge warn">${c.classes - c.open.length} of ${c.classes} subjects in</span><div class="muted">Waiting: ${c.open.map((x) => esc(x.subject)).join(", ")}</div>` : `<span class="badge ok">All ${c.classes} subjects in</span>`}
            ${c.missing ? `<div><span class="badge warn">${c.missing} blank marks</span></div>` : ""}${c.dupes.length ? `<details><summary><span class="badge bad">${c.dupes.length} duplicate subject rows</span></summary>
              <div class="muted">Same bobae in the same subject under two teachers. One teacher should open the class and remove them (or use "Delete this class").</div>
              ${c.dupGroups.map((d) => `<div><b>${esc(d.subject)}</b>: ${esc(d.teachers)} · ${d.names.length} bobae${d.names.length > 1 ? "s" : ""} <span class="muted">(${esc(d.names.slice(0, 6).join(", "))}${d.names.length > 6 ? "…" : ""})</span></div>`).join("")}</details>` : ""}
            ${c.multiLevel.length ? `<details><summary><span class="badge info">${c.multiLevel.length} in two levels of a subject</span></summary>
              <div class="muted">Allowed (e.g. AS Chinese + HSK). Both marks are kept; check the report card shows what you expect.</div>${c.multiLevel.map((x) => `<div>${esc(x)}</div>`).join("")}</details>` : ""}</td>
          <td class="num">${c.comments === n ? `<span class="badge ok">${c.comments} / ${n}</span>` : `${c.comments} / ${n}`}</td>
          <td class="small">${certs} certificates<div class="muted">${pts} service points</div></td>
          <td>${ready ? `<span class="badge ok">Ready</span>` : `<span class="badge warn">Not complete</span>`}
            ${isMidterm() ? "" : ok ? `<div><span class="badge ok">Go-ahead ✓</span></div>${changed ? `<div><span class="badge warn">Changed since go-ahead</span></div>` : ""}` : `<div><span class="badge">Waiting for go-ahead</span></div>`}</td>
          <td><button class="btn ${ready && approved ? "primary" : ""} small" data-gen="${esc(g)}" ${c.rows || c.comments ? "" : "disabled"}>Generate →</button></td></tr>`).join("")}
      </tbody></table></div>
    ${odd.length ? notice("warn", `${odd.length} advisor-only award${odd.length > 1 ? "s were" : " was"} saved by someone who isn't that grade's advisor: `
      + odd.slice(0, 8).map((a) => `${esc(a.f.CalledName || a.f.FullName)} (${esc(a.f.Grade)}): ${esc(a.f.AwardName)}, by ${esc(a.byName || a.f.AwardedBy)}`).join("; ") + (odd.length > 8 ? "…" : "") + ". Check with the advisor before printing.") : ""}
    ${offCat.length ? notice("warn", `${offCat.length} award${offCat.length > 1 ? "s were" : " was"} saved in a category kept to named people (e.g. PTL Awards) by someone else: `
      + offCat.slice(0, 8).map((a) => `${esc(a.f.CalledName || a.f.FullName)} (${esc(a.f.Grade)}): ${esc(a.f.AwardName)}, by ${esc(a.byName || a.f.AwardedBy)}`).join("; ") + (offCat.length > 8 ? "…" : "") + ". Check before printing.") + (isAdmin() ? `<p><button class="btn small danger" id="delOffCat">Delete these ${offCat.length}</button></p>` : "") : ""}
    <details class="card"><summary>Awards collected this semester: ${scopedAwards.length} in ${byCat.length} categories</summary>
      <div class="table-wrap" style="margin-top:10px;max-width:520px"><table><thead><tr><th>Category</th><th class="num">Given</th></tr></thead><tbody>
        ${byCat.map(([k, v]) => `<tr><td>${esc(k)}</td><td class="num">${v}</td></tr>`).join("") || `<tr><td colspan="2" class="muted">None yet.</td></tr>`}
      </tbody></table></div>
      <p><button class="btn small" id="printList">Certificate print list (Excel)</button></p>
    </details>
    <details class="card"><summary>Download files instead</summary>
      <p class="small muted">Only needed if the Generate button can't open the report cards (for example, if pop-ups are blocked). Upload these at the old generator.</p>
      <div class="row">${grades.map((g) => `<button class="btn small" data-g="${esc(g)}">Marks ${esc(g)}</button>`).join("")}</div>
      <p class="row" style="margin-top:8px"><button class="btn small" id="awardsFile">Awards file (${headOnly ? `${esc(grades[0])}–${esc(grades.slice(-1)[0])}` : "all grades"})</button><button class="btn small" id="allMarks">${headOnly ? `${esc(grades[0])}–${esc(grades.slice(-1)[0])} marks in one file` : "All grades in one marks file"}</button></p>
    </details>
    <p class="small muted">"Ready" means every subject is submitted, no marks are blank, every bobae has an advisor comment, and no subject is entered twice. At Final, print a grade's report cards once the Principal has given the go-ahead (Principal review tab). You can still generate a check copy before that.</p>`;
  $("#reload").onclick = async () => { $("#reload").textContent = "Loading…"; await loadAll(); render(); flash("ok", "Up to date."); };
  const attDaysEl = $("#attDays");
  if (attDaysEl) attDaysEl.oninput = () => { S.attDays = attDaysEl.value.trim(); };
  $("#attTpl").onclick = async () => {
    try {
      await loadXlsx();
      const daysVal = (attDaysEl && attDaysEl.value.trim()) ? Number(attDaysEl.value.trim()) : "";
      const tplRows = [];
      for (const g of grades) {
        const list = rosterFor(g).slice().sort((a, b) => (a.f.FullName || "").localeCompare(b.f.FullName || ""));
        for (const s of list) {
          tplRows.push({
            "Grade": g,
            "Student_ID": s.f.Title || "",
            "Full Name": s.f.FullName || "",
            "Called Name": s.f.CalledName || "",
            "Total School Days": Number.isFinite(daysVal) && daysVal > 0 ? daysVal : "",
            "Days Present": "",
            "Authorized Absences": "",
            "Unauthorized Absences": "",
            "Days Tardy": "",
          });
        }
      }
      if (!tplRows.length) return flash("warn", "No active bobaes found to include in the template.");
      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.json_to_sheet(tplRows);
      ws["!cols"] = [
        { wch: 8 }, { wch: 14 }, { wch: 26 }, { wch: 16 },
        { wch: 18 }, { wch: 14 }, { wch: 20 }, { wch: 22 }, { wch: 12 },
      ];
      XLSX.utils.book_append_sheet(wb, ws, "Attendance");
      XLSX.writeFile(wb, `WZFS_Attendance_Template_${tag}.xlsx`, { compression: true });
      flash("ok", `Downloaded live attendance template for ${tplRows.length} active bobaes (${grades.length} grades).`);
    } catch (err) {
      flash("error", "Couldn't generate attendance template: " + (err && err.message ? err.message : err));
    }
  };
  $("#attFile").onchange = async (e) => {
    const f = e.target.files[0]; if (!f) return;
    try { const wb = await readSheet(f); S.attendance = { name: f.name, rows: XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" }) }; render(); flash("ok", `Attendance added: ${S.attendance.rows.length} rows.`); }
    catch (err) { flash("error", "Couldn't read the attendance file: " + err.message); }
  };
  const ac = $("#attClear"); if (ac) ac.onclick = () => { S.attendance = null; render(); };
  if ($("#delOffCat")) $("#delOffCat").onclick = async () => {
    if (!confirm(`Delete ${offCat.length} award${offCat.length > 1 ? "s" : ""} given by people who can't give that category?\n\nThey can be restored from the SharePoint recycle bin for 93 days.`)) return;
    const bad = batchFailures(await batch(offCat.map((a) => ({ method: "DELETE", url: `${itemsUrl(L.awards)}/${a.id}` }))));
    await loadAwards(); render();
    flash(bad.length ? "error" : "ok", bad.length ? `${bad.length} could not be deleted.` : `Deleted ${offCat.length}.`);
  };
  $$("[data-gen]").forEach((b) => (b.onclick = () => {
    const r = rows.find((x) => x.g === b.dataset.gen);
    if (!r.ready && !confirm(`${r.g} isn't complete yet${r.c.open.length ? ` (waiting for ${r.c.open.length} subject${r.c.open.length > 1 ? "s" : ""})` : ""}. Generate a check copy anyway?`)) return;
    if (r.ready && !r.approved && !confirm(`${isPrimary(r.g) ? "The Vice Principal (Primary)" : "The Principal"} hasn't given the go-ahead for ${r.g} yet. Generate a check copy only (not for printing)?`)) return;
    if (!S.attendance && !confirm("No attendance sheet added. Generate without attendance?")) return;
    openGenerator(r.g);
  }));
  loadXlsx().catch(() => {});   // warm it up for the attendance file and downloads
  const withXlsx = (fn) => async () => { try { await loadXlsx(); fn(); } catch (e) { flash("error", e.message); } };
  $$("[data-g]").forEach((b) => (b.onclick = withXlsx(() => download(sheetBook(marksExportRows(b.dataset.g), "Marks"), `Marks_${b.dataset.g}_${tag}.xlsx`))));
  $("#allMarks").onclick = withXlsx(() => download(sheetBook(grades.flatMap(marksExportRows), "Marks"), `Marks_${headOnly ? `${grades[0]}-${grades.slice(-1)[0]}` : "AllGrades"}_${tag}.xlsx`));
  const printList = () => scopedAwards.filter((a) => !a.f.Points).map((a) => ({
    Grade: a.f.Grade, Student_ID: a.f.StudentID, Certificate_Name: studentById(a.f.StudentID)?.f.CertificateName || a.f.FullName,
    Award: a.f.AwardName, Certificate_Type: a.f.CertificateType, Given_By: a.byName || a.f.AwardedBy, Printed: a.f.Printed ? "Yes" : "No" }));
  $("#awardsFile").onclick = withXlsx(() => {
    const scopedGen = headOnly ? grades.flatMap((g) => awardsForGenerator(g)) : awardsForGenerator();
    const wb = sheetBook(scopedGen, "Awards");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(printList()), "Certificate print list");
    download(wb, `Awards_${tag}.xlsx`);
  });
  $("#printList").onclick = withXlsx(() => download(sheetBook(printList(), "Certificate print list"), `Certificates_${tag}.xlsx`));
}

// ── Setup (admin) ────────────────────────────────────────────
const T = (name, multi) => ({ name, text: multi ? { allowMultipleLines: true } : {} });
const N = (name, minimum, maximum, decimalPlaces = "automatic") => ({ name, number: { decimalPlaces, ...(minimum !== undefined ? { minimum, maximum } : {}) } });
const CH = (name, choices) => ({ name, choice: { choices, displayAs: "dropDownMenu" } });
const B = (name) => ({ name, boolean: {} });
const D = (name) => ({ name, dateTime: { format: "dateOnly" } });
// kind: "read" = staff read only; "entry" = staff contribute, item-level privacy; "marks" = entry + advisor Design
function listSpecs() {
  const specs = [
    { name: L.students, kind: "read", cols: [T("FullName"), T("CalledName"), T("CertificateName"), T("Grade"), T("Email"), T("Department"), T("Joined"), CH("Status", ["Active", "Withdrawn"]), T("DOB"), T("KoreanName"), T("Transport")] },
    { name: L.subjects, kind: "read", cols: [T("Grade"), CH("SubjectType", ["I", "II"]), T("Teacher"), B("PrintsOnCard"), N("SortOrder")] },
    { name: L.catalogue, kind: "read", cols: [T("Category"), T("CertificateType"), CH("Season", ["Both", "Fall", "Spring"]), CH("Dept", CERT_DEPTS), T("Criteria", true), B("AskMonth"), B("CustomTitle"), T("GivenBy"), B("Active"), N("SortOrder")] },
    { name: L.settings, kind: "read", cols: [T("Json", true)] },
    // Final grades from before the portal, imported once from the Excel sheets. Admin team only (no staff access).
    { name: L.transcriptInfo, kind: "private", cols: [T("StudentID"), T("FullName"), CH("Gender", ["Male", "Female"]), T("GraduationDate"), T("Attendance", true)] },
    { name: L.history, kind: "private", cols: [T("StudentID"), T("FullName"), T("Grade"), T("AcademicYear"), T("Semester"), T("Course"), N("Mark", 0, 100, "one"), N("Credits"), T("Source")] },
    // Document library of small ID photos, <StudentID>.jpg. Staff read; bobaes never have access.
    { name: L.photos, kind: "read", library: true, cols: [] },
    { name: L.awards, kind: "entry", cols: [T("StudentID"), T("FullName"), T("CalledName"), T("Grade"), T("Category"), T("AwardName"), T("CertificateType"), T("Points"), T("Semester"), T("AcademicYear"), D("AwardDate"), T("AwardedBy"), T("Detail"), B("NoPrint"), B("Verified"), T("VerifiedBy"), B("Printed")] },
    { name: L.comments, kind: "entry", cols: [T("StudentID"), T("Grade"), T("Semester"), T("AcademicYear"), T("Period"), T("Comment", true)] },
  ];
  for (const g of P().grades) specs.push({ name: marksListName(g), grade: g, kind: "marks", cols: [
    T("StudentID"), T("FullName"), T("CalledName"), T("Subject"), CH("SubjectType", ["I", "II"]), T("ClassLevel"), T("ClassGrade"), T("Semester"), T("AcademicYear"), T("Period"),
    N("Score", 0, 100, "one"), N("Behaviour", 1, 4, "none"), T("Remark", true), B("Concern"), B("NoCambridgeExam"), B("Submitted"), T("TeacherName")] });
  return specs;
}
async function readSheet(file) {
  await loadXlsx();
  return new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => { try { resolve(XLSX.read(new Uint8Array(fr.result), { type: "array" })); } catch (e) { reject(e); } };
    fr.onerror = () => reject(fr.error); fr.readAsArrayBuffer(file);
  });
}
const rowsOf = (wb, nameRx) => { const n = wb.SheetNames.find((s) => nameRx && nameRx.test(s)) || wb.SheetNames[0]; return XLSX.utils.sheet_to_json(wb.Sheets[n], { defval: "" }); };
const col = (row, ...names) => { for (const n of names) { const k = Object.keys(row).find((k) => lc(k).replace(/[\s_]/g, "") === lc(n).replace(/[\s_]/g, "")); if (k && String(row[k]).trim() !== "") return String(row[k]).trim(); } return ""; };

// Upsert: match existing list items by key, PATCH changed ones, POST new ones.
async function upsert(listName, records, keyOf, existing) {
  const url = itemsUrl(listName);
  const byKey = new Map(existing.map((x) => [keyOf(x.f), x]));
  const reqs = [];
  for (const rec of records) {
    const cur = byKey.get(keyOf(rec));
    if (!cur) reqs.push({ method: "POST", url, body: { fields: rec } });
    else if (Object.keys(rec).some((k) => String(cur.f[k] ?? "") !== String(rec[k] ?? ""))) reqs.push({ method: "PATCH", url: `${url}/${cur.id}/fields`, body: rec });
  }
  const res = await batch(reqs);
  return { sent: reqs.length, failed: batchFailures(res) };
}

// ── Health check & snapshot (Setup) ──
// Checks run on the data already loaded (no extra requests); the recycle bin and the snapshot are fetched on click.
function healthChecks() {
  const rows = allMarks(), ids = new Set(S.students.map((s) => s.f.Title));
  const orphans = [...rows, ...S.awards, ...S.comments].filter((r) => r.f.StudentID && !ids.has(r.f.StudentID));
  const badScore = rows.filter((r) => !blank(r.f.Score) && (Number(r.f.Score) < 60 || Number(r.f.Score) > 100));
  const dupeRows = P().grades.flatMap((g) => gradeChecks(g).dupes.map(([a, b]) => {
    const st = studentById(a.f.StudentID)?.f;
    return { grade: g, sid: a.f.StudentID, name: st ? `${st.CalledName || st.FullName} (${st.FullName})` : (a.f.FullName || a.f.StudentID), subject: subjectDisplay(a.f), a, b };
  }));
  const noPhoto = S.students.filter((s) => !(S.photos || {})[s.f.Title]);
  return { rows: rows.length, filled: rows.filter((r) => !blank(r.f.Score)).length, orphans, badScore, dupes: dupeRows.length, dupeRows, noPhoto };
}
function healthCard() {
  const h = healthChecks(), ok = (n) => (n ? `<span class="badge bad">${n}</span>` : `<span class="badge ok">0</span>`);
  const rowCell = (r, g) => `<div><b>${esc(r.byName || r.f.TeacherName || r.by || "Unknown")}</b> — Score: <b>${blank(r.f.Score) ? "blank" : esc(r.f.Score)}</b> · Beh: ${blank(r.f.Behaviour) ? "–" : esc(r.f.Behaviour)}${r.f.Submitted ? " · Submitted" : ""}
    <button type="button" class="btn small danger" data-del-dupe="${esc(r.id)}" data-dupe-grade="${esc(g)}" style="margin-left:6px">Delete this row</button></div>`;
  return `<div class="card"><h3>Health check &amp; snapshot</h3>
    <p class="small">${esc(termLabel())}: <b>${h.rows}</b> marks rows, <b>${h.filled}</b> with a score · ${S.students.length} bobaes · ${S.awards.length} awards · ${S.comments.length} comments</p>
    <div class="table-wrap"><table class="small"><tbody>
      <tr><td>Rows whose Student ID isn't in the roster (old ID or removed bobae)</td><td class="num">${ok(h.orphans.length)}</td></tr>
      <tr><td>Scores outside 60–100</td><td class="num">${ok(h.badScore.length)}</td></tr>
      <tr><td>Duplicate subject rows (same bobae, subject and level, two teachers)</td><td class="num">${ok(h.dupes)}</td></tr>
      <tr><td>Bobaes without a photo</td><td class="num">${h.noPhoto.length ? `<span class="badge warn" title="${esc(h.noPhoto.map((s) => s.f.FullName).join(", "))}">${h.noPhoto.length}</span>` : `<span class="badge ok">0</span>`}</td></tr>
      <tr><td>Deleted in the last 7 days (recycle bin, restorable for 93 days)</td><td class="num" id="hcBin"><button class="btn small" id="hcBinBtn">Check</button></td></tr>
    </tbody></table></div>
    ${h.dupeRows.length ? `<details open class="small" style="margin-top:10px"><summary><b>Duplicate subject rows (${h.dupeRows.length}) — inspect or remove the extra copy</b></summary>
      <div class="table-wrap" style="margin-top:6px"><table class="small"><thead><tr><th>Grade</th><th>Bobae</th><th>Subject</th><th>Two teacher entries</th><th></th></tr></thead><tbody>
        ${h.dupeRows.map((d) => `<tr><td><b>${esc(d.grade)}</b></td><td>${esc(d.name)}<div class="muted">${esc(d.sid)}</div></td><td>${esc(d.subject)}</td>
          <td>${rowCell(d.a, d.grade)}${rowCell(d.b, d.grade)}</td>
          <td><button type="button" class="btn small" data-open-adv="${esc(d.grade)}">Advisor view →</button></td></tr>`).join("")}
      </tbody></table></div></details>` : ""}
    ${h.orphans.length ? `<details class="small" style="margin-top:8px"><summary>Show rows with an unknown Student ID</summary>${h.orphans.slice(0, 40).map((r) => `<div>${esc(r.f.StudentID)} · ${esc(r.f.FullName || r.f.CalledName || "")} · ${esc(r.f.Subject || r.f.AwardName || "comment")} (${esc(r.byName)})</div>`).join("")}</details>` : ""}
    <p style="margin-top:10px"><button class="btn primary" id="hcSnap">Download snapshot (Excel)</button>
      <span class="small muted">All marks (every period), comments, awards and the roster in one file. Take one before switching Midterm → Final, before generating report cards, and before any import. Save it in OneDrive: <code>Report_Card\\Snapshots</code>.</span></p>
  </div>`;
}
function wireHealth() {
  $$("[data-open-adv]").forEach((b) => (b.onclick = () => { S.advGrade = b.dataset.openAdv; go("advisor"); }));
  $$("[data-del-dupe]").forEach((b) => (b.onclick = async () => {
    const g = b.dataset.dupeGrade, id = b.dataset.delDupe;
    if (!confirm(`Delete this duplicate mark row from Marks ${g}? (It goes to SharePoint's recycle bin for 93 days.)`)) return;
    b.disabled = true; b.textContent = "Deleting…";
    try {
      await graph("DELETE", `${itemsUrl(marksListName(g))}/${id}`);
      await loadMarks(g);
      render();
      flash("ok", `Deleted duplicate row in ${g} (recoverable for 93 days in SharePoint's recycle bin).`);
    } catch (e) { flash("error", e.message); b.disabled = false; b.textContent = "Delete this row"; }
  }));
  const bb = $("#hcBinBtn"); if (bb) bb.onclick = async () => {
    bb.disabled = true; bb.textContent = "Checking…";
    try {
      const since = Date.now() - 7 * 864e5;
      const j = await sp("GET", "web/RecycleBin?$select=DeletedDate,DeletedByName&$top=2000");
      const by = (j.value || []).filter((x) => new Date(x.DeletedDate) >= since).reduce((m, x) => ((m[x.DeletedByName] = (m[x.DeletedByName] || 0) + 1), m), {});
      $("#hcBin").innerHTML = Object.keys(by).length ? Object.entries(by).map(([n, c]) => `<div>${esc(n)}: <b>${c}</b></div>`).join("") : `<span class="badge ok">0</span>`;
    } catch (e) { $("#hcBin").textContent = "Couldn't read the recycle bin: " + e.message; }
  };
  const sb = $("#hcSnap"); if (sb) sb.onclick = async () => {
    sb.disabled = true; sb.textContent = "Collecting…";
    try {
      await loadXlsx();
      const marks = (await Promise.all(P().grades.map(async (g) => (await readList(marksListName(g))).map((r) => ({ List: g, ...r.f, CreatedBy: r.byName, Modified: r.modified })))) ).flat();
      const plain = (items) => items.map((r) => ({ ...r.f, CreatedBy: r.byName, Modified: r.modified }));
      const wb = XLSX.utils.book_new(), add = (rows, name) => XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows.map((r) => Object.fromEntries(Object.entries(r).filter(([k]) => !/^(@odata|_|LinkTitle|ContentType|Edit|Attachments|AppAuthor|AppEditor|ItemChildCount|FolderChildCount|ComplianceAsset)/.test(k))))), name);
      add(marks, "Marks"); add(plain(await readList(L.comments)), "Comments"); add(plain(await readList(L.awards)), "Awards"); add(plain(S.students), "Students");
      const d = new Date(), stamp = `${d.toISOString().slice(0, 10)}_${String(d.getHours()).padStart(2, "0")}${String(d.getMinutes()).padStart(2, "0")}`;
      download(wb, `WZFS_Snapshot_${P().semester}${P().academicYear.slice(0, 4)}_${stamp}.xlsx`);
      flash("ok", `Snapshot saved: ${marks.length} marks rows. Move it from Downloads to OneDrive → Report_Card\\Snapshots.`);
    } catch (e) { flash("error", "Snapshot failed: " + e.message); }
    sb.disabled = false; sb.textContent = "Download snapshot (Excel)";
  };
}
function viewSetup(main) {
  const specs = listSpecs();
  const missing = specs.filter((s) => !S.lists[s.name]);
  const p = P();
  main.innerHTML = `
    <h1>Setup</h1>
    <p class="lede">For ICT only. Work through the steps in order. Running a step again is safe.</p>
    <div id="flash"></div>
    ${healthCard()}

    <div class="card"><h3>1 · SharePoint lists</h3>
      <p class="small">${specs.length - missing.length} of ${specs.length} lists exist on <a href="${esc(S.siteUrl)}" target="_blank" rel="noopener">${esc(S.siteUrl)}</a>.</p>
      ${missing.length ? `<p class="small muted">Missing: ${missing.map((m) => esc(m.name)).join(", ")}</p>` : `<p><span class="badge ok">All lists exist</span></p>`}
      <button class="btn ${missing.length ? "primary" : ""}" id="createLists">${missing.length ? "Create the missing lists" : "Check lists for new columns"}</button>
      <span class="small muted">Also adds any columns a newer version of the app needs. Existing data is never touched.</span>
      <pre id="createLog" class="small muted" style="white-space:pre-wrap"></pre>
    </div>

    <div class="card"><h3>2 · Import data</h3>
      <p class="small muted">Use the prepared Fall 2026 workbooks. Existing rows are updated by key, new rows added; nothing is deleted.</p>
      <div class="grid" style="grid-template-columns:repeat(auto-fill,minmax(280px,1fr))">
        <label><span>Roster: <code>List_Students_Fall2026.xlsx</code> (${S.students.length} now)</span><input type="file" id="fStudents" accept=".xlsx,.xls,.csv"></label>
        <label><span>Subjects: <code>WZFS_Fall2026_UpperSchool_Subjects.xlsx</code> (${S.subjects.length} now)</span><input type="file" id="fSubjects" accept=".xlsx,.xls,.csv"></label>
        <label><span>Award catalogue: <code>WZFS_Awards_Catalogue_AllYear.xlsx</code> (${S.catalogue.length} now). Not the older Fall-only file: anything missing from the file you pick is hidden.</span><input type="file" id="fCatalogue" accept=".xlsx,.xls,.csv"></label>
        <label><span>Student photos: select all the files in <code>StudentPhotos_Fall2026\\ByStudentID</code> (${Object.keys(S.photos || {}).length} now). Each file is named by Student ID; a new upload replaces the old photo.</span><input type="file" id="fPhotos" accept=".jpg,.jpeg,.png" multiple ${S.lists[L.photos] ? "" : "disabled"}></label>
      </div>
      <pre id="importLog" class="small muted" style="white-space:pre-wrap"></pre>
    </div>

    <div class="card"><h3>3 · Term and people</h3>
      <div class="grid">
        <label><span>Academic year</span><input id="sYear" value="${esc(p.academicYear)}"></label>
        <label><span>Semester</span><select id="sSem">${p.semesters.map((s) => `<option ${s === p.semester ? "selected" : ""}>${esc(s)}</option>`).join("")}</select></label>
        <label><span>Reporting period: what teachers are entering now</span><select id="sPeriod">${p.periods.map((s) => `<option ${s === p.period ? "selected" : ""}>${esc(s)}</option>`).join("")}</select></label>
        <p class="small muted wide" style="margin:0">Switching the period starts a fresh marks round. Teachers do not add their classes again: each teacher opens <b>My classes</b> once and clicks <b>Copy my classes</b>. The other period's marks stay saved and unchanged.</p>
        <label class="wide"><span>Admins (full access in this app), one email per line</span><textarea id="sAdmins" rows="2">${esc(p.admins.join("\n"))}</textarea></label>
        <label class="wide"><span>Leadership (read-only across grades), one email per line. Also add them as Owners of the SharePoint site.</span><textarea id="sLead" rows="3">${esc(p.leadership.join("\n"))}</textarea></label>
        <label class="wide"><span>Admin team: generate report cards &amp; transcripts (Report cards + Transcripts tabs). One email per line; admins are included automatically.</span><textarea id="sReport" rows="3">${esc((p.reportTeam || []).join("\n"))}</textarea></label>
        <label class="wide"><span>Transcripts access: extra staff who can open the Transcripts tab and edit Transcript Info/History (Admin team and Admins are included automatically). One email per line. After saving, click Apply permissions (step 4).</span><textarea id="sTranscript" rows="2" placeholder="name@zhongshischool.org">${esc((p.transcriptTeam || []).join("\n"))}</textarea></label>
        <label class="wide"><span>Division heads: full advisor access, awards, reports &amp; certificate verification for their assigned grades. One per line, as <code>email = G1 G2 G3 G4 G5</code></span><textarea id="sHeads" rows="2">${esc(Object.entries(p.divisionHeads || {}).map(([e, gs]) => `${e} = ${gs.join(" ")}`).join("\n"))}</textarea></label>
        <label class="wide"><span>Certificate reps: check (verify) and print their department's certificates. One per line, as <code>email = Department</code> (${CERT_DEPTS.slice(0, 6).join(", ")}, School). After saving, re-run Permissions (step 4).</span><textarea id="sReps" rows="2">${esc(Object.entries(p.certificateReps || {}).map(([e, d]) => `${e} = ${d}`).join("\n"))}</textarea></label>
        <label class="wide"><span>Awards-only staff (non-teaching staff such as Exam Officer who enter Awards &amp; Service Points without My classes). One per line, as <code>email</code> or <code>email = Full Name</code>. After saving, click Save staff &amp; apply permissions (step 4).</span><textarea id="sAwardsOnly" rows="2" placeholder="rsumeg-ang@zhongshischool.org = Rakel Sumeg-ang">${esc((p.awardsOnly || []).map((e) => { const em = lc(e), custom = (S.settings?.names || {})[em]; return custom ? `${em} = ${custom}` : em; }).join("\n"))}</textarea></label>
        <label class="wide"><input type="checkbox" id="sCatchup" ${p.awardCatchup ? "checked" : ""}> Catch-up: show "(Midterm)" awards during the Final period, so advisors can finish late midterm entries.</label>
      </div>
      <h3 style="margin-top:14px">Class advisors</h3>
      <div class="table-wrap"><table><thead><tr><th>Grade</th><th>Advisor (prints on the card)</th><th>Co-advisor</th><th>School emails of advisor and co-advisor, comma-separated</th></tr></thead><tbody>
        ${p.grades.map((g) => `<tr><td>${esc(g)}</td><td><input class="advName" data-g="${esc(g)}" value="${esc(p.advisors[g]?.name || "")}"></td><td><input class="advCo" data-g="${esc(g)}" value="${esc(p.advisors[g]?.co || "")}"></td><td><input class="advEmail" data-g="${esc(g)}" value="${esc(p.advisors[g]?.email || "")}" placeholder="advisor@zhongshischool.org, coadvisor@zhongshischool.org"></td></tr>`).join("")}
      </tbody></table></div>
      <button class="btn primary" id="saveSettings">Save term and people</button>
    </div>

    <div class="card"><h3>4 · Staff &amp; Permissions</h3>
      <p class="small">Add new staff or delete old staff below, then click <b>Save &amp; apply permissions</b>. This saves the staff list to SharePoint Settings (so they stay in the app and appear in <b>View as</b>), adds new staff to <b>${esc(C.staffGroup)}</b>, removes anyone deleted from the list, and updates list permissions:</p>
      <ul class="small">
        <li><b>Students, Subjects, Award Catalogue, Settings</b>: staff group can <b>Read</b>.</li>
        <li><b>Awards (including Service Points), Advisor Comments, Marks G…</b>: staff group can <b>Contribute</b>, with <b>item-level privacy</b> (each person reads and edits only what they created).</li>
        <li><b>Marks G…</b>: that grade's advisor also gets <b>Design</b>, so they can see and correct the whole grade. Division heads get the same on their grades.</li>
        <li><b>Admin team</b> (step 3) gets <b>Design</b> on Marks, Advisor Comments, Awards and Transcript lists. <b>Transcripts access</b> staff get <b>Design</b> on Marks and Transcript lists.</li>
      </ul>
      <label><span>Staff who enter marks, awards or service points — one per line, as <code>email</code> or <code>email = Full Name</code> (advisors are added automatically; delete a line to remove old staff)</span><textarea id="staffEmails" rows="8" placeholder="rsumeg-ang@zhongshischool.org = Exam Officer">${esc((p.staff || []).map((e) => { const em = lc(e), custom = (S.settings?.names || {})[em]; return custom ? `${em} = ${custom}` : em; }).join("\n"))}</textarea></label>
      <p class="row" style="gap:8px;align-items:center">
        <button class="btn primary" id="applyPerms">Save staff &amp; apply permissions</button>
        <button class="btn" id="saveStaffOnly">Save staff list only</button>
      </p>
      <p class="small muted">Apply permissions needs the SharePoint <code>AllSites.FullControl</code> delegated permission (admin consent) on the app registration. If it fails, do it by hand with the links below.</p>
      <pre id="permLog" class="small" style="white-space:pre-wrap"></pre>
      <details><summary class="small">Manual links</summary>
        <div class="table-wrap" style="margin-top:8px"><table><thead><tr><th>List</th><th>Should be</th><th></th></tr></thead><tbody>
        ${specs.filter((s) => S.lists[s.name]).map((s) => { const id = S.lists[s.name].id; return `<tr><td>${esc(s.name)}</td>
          <td class="small">${s.kind === "private" ? "Admin team + Transcripts team only (no general staff access)" : s.kind === "read" ? "Staff: Read" : `Staff: Contribute + item-level "Read/edit items created by the user"${s.kind === "marks" ? `; advisors (${esc(advisorEmails(s.grade).join(", ") || "?")}): Design` : ""}`}</td>
          <td class="small"><a target="_blank" rel="noopener" href="${esc(S.siteUrl)}/_layouts/15/user.aspx?obj=%7B${id}%7D,list&List=%7B${id}%7D">Permissions</a>
          ${s.kind !== "read" ? ` · <a target="_blank" rel="noopener" href="${esc(S.siteUrl)}/_layouts/15/advsetng.aspx?List=%7B${id}%7D">Advanced settings</a>` : ""}</td></tr>`; }).join("")}
        </tbody></table></div>
      </details>
    </div>

    <div class="card">
      <div class="row" style="justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:8px">
        <div>
          <h3 style="margin:0">5 · Subjects and awards</h3>
          <p class="small muted" style="margin:2px 0 0">Add, rename, or hide subjects and awards. Hiding never deletes marks or awards already saved.</p>
        </div>
        <div class="flow-seg" id="step5Tabs" role="tablist" aria-label="Step 5 sections">
          <button type="button" role="tab" data-s5tab="subjects" aria-selected="${(S.s5Tab || "subjects") === "subjects"}">Subjects</button>
          <button type="button" role="tab" data-s5tab="awards" aria-selected="${S.s5Tab === "awards"}">Award catalogue</button>
          <button type="button" role="tab" data-s5tab="cleanup" aria-selected="${S.s5Tab === "cleanup"}">Cleanup <span id="s5CleanBadge" class="small"></span></button>
        </div>
      </div>

      <div id="s5PanelSubjects" ${(S.s5Tab || "subjects") === "subjects" ? "" : "hidden"}>
        <div class="row" style="margin:8px 0 10px;align-items:flex-end">
          <label style="max-width:150px"><span>Grade</span><select id="mgGrade">${p.grades.map((g) => `<option ${g === S.mgGrade ? "selected" : ""}>${esc(g)}</option>`).join("")}</select></label>
        </div>
        <div id="mgSubjects"></div>
      </div>

      <div id="s5PanelAwards" ${S.s5Tab === "awards" ? "" : "hidden"}>
        <div class="row" style="margin:8px 0 10px;align-items:flex-end;gap:8px;flex-wrap:wrap">
          <label style="max-width:250px"><span>Category</span><select id="mcCat"></select></label>
          <label style="flex:1;min-width:180px"><span>Find award</span><input id="mcFind" placeholder="Search award name…"></label>
          <button type="button" class="btn danger" id="mcDelCat" hidden>Remove category</button>
        </div>
        <div id="mgAwards"></div>
      </div>

      <div id="s5PanelCleanup" ${S.s5Tab === "cleanup" ? "" : "hidden"}>
        <p class="small muted" style="margin:6px 0 10px">Occasional housekeeping tools: planned subject changes, duplicate/unused subjects, duplicate awards, and Service Points standardisation.</p>
        <div id="mgPlanned"></div>
        <div id="mgSubjectAudit"></div>
        <div id="mgAwardAudit" style="margin-top:12px"></div>
      </div>
    </div>

    ${pdeSetupCard()}

    <div class="card"><h3>6 · Deployment check</h3>
      <p class="small">Redirect URI for this address (add it in Entra → App registration → Authentication → Single-page application): <code>${esc(redirectUri)}</code></p>
      <p class="small">Signed in as <code>${esc(S.me)}</code> · site <code>${esc(S.siteId)}</code></p>
    </div>`;

  wireHealth();
  $("#createLists").onclick = async () => {
    $("#createLists").disabled = true; const log = $("#createLog"); log.textContent = "";
    for (const s of missing) {
      log.textContent += `Creating ${s.name}… `;
      try {
        await graph("POST", `/sites/${S.siteId}/lists`, { displayName: s.name, list: { template: s.library ? "documentLibrary" : "genericList" }, ...(s.cols.length ? { columns: s.cols } : {}) }, SETUP_SCOPES);
        log.textContent += "done\n";
      } catch (e) { log.textContent += "FAILED: " + e.message + "\n"; }
    }
    for (const s of specs.filter((x) => S.lists[x.name] && !x.library)) {
      try {
        const cols = await graph("GET", `/sites/${S.siteId}/lists/${S.lists[s.name].id}/columns?$select=name`, null, SETUP_SCOPES);
        const have = new Set(cols.value.map((c) => c.name));
        const add = s.cols.filter((c) => !have.has(c.name));
        for (const c of add) await graph("POST", `/sites/${S.siteId}/lists/${S.lists[s.name].id}/columns`, c, SETUP_SCOPES);
        if (add.length) log.textContent += `${s.name}: added ${add.map((c) => c.name).join(", ")}\n`;
      } catch (e) { log.textContent += `${s.name}: column check FAILED: ${e.message}\n`; }
    }
    clearSpMetaCache();
    await loadAll(true); log.textContent += "Finished. All lists are up to date.\n";
    setTimeout(render, 1500);
  };

  const imp = (id, fn) => { $(id).onchange = async (e) => {
    const f = e.target.files[0]; if (!f) return; const log = $("#importLog");
    try { log.textContent = `Reading ${f.name}…\n`; const wb = await readSheet(f); log.textContent += await fn(wb) + "\n"; await loadAll(); setTimeout(render, 1500); }
    catch (err) { log.textContent += "FAILED: " + err.message + "\n"; }
  }; };
  $("#fPhotos").onchange = async (e) => {
    const files = [...e.target.files]; if (!files.length) return; const log = $("#importLog");
    const known = new Set(S.students.map((s) => s.f.Title));
    const ok = files.filter((f) => known.has(f.name.replace(/\.[^.]+$/, ""))), skipped = files.filter((f) => !ok.includes(f));
    log.textContent = `Uploading ${ok.length} photos…${skipped.length ? ` (skipping ${skipped.length} not named after a Student ID: ${skipped.slice(0, 5).map((f) => f.name).join(", ")}${skipped.length > 5 ? "…" : ""})` : ""}\n`;
    try {
      const drive = await graph("GET", `/sites/${S.siteId}/lists/${S.lists[L.photos].id}/drive?$select=id`);
      let done = 0, failed = 0;
      const one = async (f) => {
        const r = await fetch(`${GRAPH}/drives/${drive.id}/root:/${encodeURIComponent(f.name.replace(/\.jpeg$/i, ".jpg"))}:/content`, { method: "PUT", headers: { Authorization: "Bearer " + await token(), "Content-Type": f.type || "image/jpeg" }, body: f });
        if (r.ok) done++; else failed++;
        if ((done + failed) % 20 === 0) log.textContent += `  …${done + failed} of ${ok.length}\n`;
      };
      for (let i = 0; i < ok.length; i += 4) await Promise.all(ok.slice(i, i + 4).map(one));   // four at a time
      await loadPhotos();
      log.textContent += `Photos: ${done} uploaded, ${failed} failed. ${Object.keys(S.photos).length} bobaes now have a photo.\n`;
    } catch (err) { log.textContent += "FAILED: " + err.message + "\n"; }
  };
  imp("#fStudents", async (wb) => {
    const recs = rowsOf(wb, /student/i).map((r) => ({
      Title: col(r, "Student_ID", "StudentID", "ID"), FullName: col(r, "Full_Name", "Name"), CalledName: col(r, "Called_Name", "Nickname"),
      CertificateName: col(r, "Certificate_Name"), Grade: col(r, "Grade"), Email: lc(col(r, "Email")), Department: col(r, "Department"),
      Joined: col(r, "Joined"), Status: col(r, "Status") === "Withdrawn" ? "Withdrawn" : "Active",
      ...((d) => d ? { DOB: d } : {})(col(r, "DOB", "Date_of_Birth", "Date of birth", "BOD")),
      ...((k) => k ? { KoreanName: k } : {})(col(r, "Korean_Name", "KoreanName", "Korean")),
      ...((t) => t ? { Transport: t } : {})(col(r, "Transport", "Transportation", "Boarding")) })).filter((r) => r.Title && r.FullName);
    const unknownGrades = [...new Set(recs.map((r) => r.Grade).filter((g) => !P().grades.includes(g)))];
    const dupes = [...new Set(recs.map((r) => r.Title).filter((id, i, a) => a.indexOf(id) !== i))];
    if (dupes.length) throw new Error(`The same Student ID appears more than once: ${dupes.map((id) => `${id} (${recs.filter((r) => r.Title === id).map((r) => r.Grade).join(" and ")})`).join(", ")}. Fix the workbook so each bobae has one row, then import again. Nothing was imported.`);
    const { sent, failed } = await upsert(L.students, recs, (f) => f.Title, S.students);
    return `Roster: ${recs.length} students read, ${sent} added/updated, ${failed.length} failed.` + (unknownGrades.length ? ` Note: grades not in the app's grade list: ${unknownGrades.join(", ")}.` : "");
  });
  imp("#fSubjects", async (wb) => {
    // Accepts one sheet with a Grade column (Upper School file) or one sheet per grade named "G1", "Grade 1"… (Primary file).
    const gradeOf = (s) => { const t = String(s || "").replace(/\s+/g, "").replace(/^grade/i, "G").toUpperCase(); return P().grades.find((g) => g.toUpperCase() === t || g.toUpperCase() === "G" + t) || ""; };
    // Same list as the report card generator (Subject II), matched on whole words, plus choir.
    const extracurricular = /\b(pe|p\.e\.|physical education|drama|orchestra|choir|debate|well-?being|pshe|careers|electives?|ecc|sports?|board games|food tech(nology)?|homeroom)\b/i;
    const seen = new Set(), recs = [], skipped = new Set();
    let order = 0;
    for (const sheet of wb.SheetNames) {
      const sheetGrade = gradeOf(sheet);
      for (const r of XLSX.utils.sheet_to_json(wb.Sheets[sheet], { defval: "" })) {
        const grade = gradeOf(col(r, "Grade", "Class")) || sheetGrade;
        const name = col(r, "Suggested canonical name", "Subject", "Subjects", "Subject Name", "Subject (as used in Spring 2026)").replace(/\s+/g, " ");
        if (!name) continue;
        if (!grade) { skipped.add(sheet); continue; }
        const key = grade + "|" + lc(name); if (seen.has(key)) continue; seen.add(key);
        const typeCell = col(r, "Subject I / II", "Subject_Type", "Type", "Subject Type");
        recs.push({ Title: name, Grade: grade, SubjectType: typeCell ? (/ii|2|extra/i.test(typeCell) ? "II" : "I") : (extracurricular.test(name) ? "II" : "I"),
          Teacher: col(r, "Teacher for Fall 2026", "Teacher"), PrintsOnCard: !/^no/i.test(col(r, "Prints on report card?", "PrintsOnCard")), SortOrder: ++order });
      }
    }
    if (!recs.length) throw new Error(`No subjects found. Each sheet needs a "Subject" column, and either a "Grade" column or a sheet name like G1.`);
    const { sent, failed } = await upsert(L.subjects, recs, (f) => f.Grade + "|" + lc(f.Title), S.subjects);
    const grades = [...new Set(recs.map((r) => r.Grade))];
    return `Subjects: ${recs.length} read for ${grades.join(", ")} (${recs.filter((r) => r.SubjectType === "II").length} marked extracurricular), ${sent} added/updated, ${failed.length} failed.`
      + (skipped.size ? ` Skipped sheets with no grade: ${[...skipped].join(", ")}.` : "") + " Check the I/II types on the Subjects screen below.";
  });
  imp("#fCatalogue", async (wb) => {
    const all = await readList(L.catalogue);
    // Tidy: collapse odd spaces (incl. full-width), drop case-only duplicates ("Most improved in ICT" twice).
    const clean = (s) => String(s || "").replace(/[\s　]+/g, " ").trim();
    const seen = new Set(), dupes = [];
    const recs = rowsOf(wb, /choice list/i).map((r, i) => ({
      Title: clean(col(r, "Award name", "Award name (cleaned)", "Award_Name")), Category: clean(col(r, "Category")),
      CertificateType: ((t) => P().certificateTypes.find((x) => lc(x) === lc(t)) || t)(clean(col(r, "Certificate type", "Certificate_Type"))),
      Season: ((s) => ["Fall", "Spring"].find((x) => lc(x) === lc(s)) || "Both")(clean(col(r, "Season", "Semester"))),
      Criteria: clean(col(r, "Criteria")), GivenBy: /advisor/i.test(col(r, "Given by")) ? "Advisors" : "", AskMonth: /^y/i.test(col(r, "Ask for month")), CustomTitle: /^y/i.test(col(r, "Custom title")), Active: true, SortOrder: i + 1 }))
      .filter((r) => { if (!r.Title || !r.Category) return false; const k = lc(r.Category + "|" + r.Title); if (seen.has(k)) { dupes.push(r.Title); return false; } seen.add(k); return true; });
    const oddTypes = [...new Set(recs.map((r) => r.CertificateType).filter((t) => !P().certificateTypes.includes(t)))];
    const keyOf = (f) => lc(clean(f.Category) + "|" + clean(f.Title));
    // Retire extra copies already in SharePoint, and awards no longer in the file (kept for history, hidden from teachers).
    const first = new Map(); for (const x of all) if (!first.has(keyOf(x.f))) first.set(keyOf(x.f), x.id);
    const retire = all.filter((x) => x.f.Active !== false && (!seen.has(keyOf(x.f)) || first.get(keyOf(x.f)) !== x.id));
    const { sent, failed } = await upsert(L.catalogue, recs, keyOf, all.filter((x) => first.get(keyOf(x.f)) === x.id));
    if (retire.length) await batch(retire.map((x) => ({ method: "PATCH", url: `${itemsUrl(L.catalogue)}/${x.id}/fields`, body: { Active: false } })));
    return `Award catalogue: ${recs.length} awards in ${new Set(recs.map((r) => r.Category)).size} categories, ${sent} added/updated, ${retire.length} retired, ${failed.length} failed.`
      + (dupes.length ? ` Skipped ${dupes.length} duplicate names (same award, different capitals).` : "")
      + (oddTypes.length ? ` Check certificate type: ${oddTypes.join(", ")}.` : "");
  });

  const parseEmailNameBox = (sel, namesMap) => {
    const out = [];
    for (const raw of $(sel).value.split("\n")) {
      const line = raw.trim(); if (!line) continue;
      const eq = line.indexOf("=");
      if (eq > 0) {
        const em = lc(line.slice(0, eq)), nm = line.slice(eq + 1).trim();
        if (em.includes("@")) { out.push(em); if (nm) namesMap[em] = nm; }
      } else {
        for (const em of emailsOf(line)) out.push(em);
      }
    }
    return [...new Set(out)];
  };
  const parseStaffBox = () => {
    const names = { ...(C.names || {}), ...(S.settings?.names || {}) };
    const staff = parseEmailNameBox("#staffEmails", names);
    const awardsOnly = parseEmailNameBox("#sAwardsOnly", names);
    return { staff, awardsOnly, names };
  };
  const collectSettingsJson = () => {
    const lines = (id) => $(id).value.split(/[\s,;]+/).map(lc).filter(Boolean);
    const advisors = {};
    for (const g of P().grades) advisors[g] = { name: $(`.advName[data-g="${g}"]`).value.trim(), co: $(`.advCo[data-g="${g}"]`).value.trim(), email: emailsOf($(`.advEmail[data-g="${g}"]`).value).join(", ") };
    const divisionHeads = {};
    for (const line of $("#sHeads").value.split("\n")) {
      const [e, gs] = line.split("="); const email = lc(e); if (!email.includes("@")) continue;
      divisionHeads[email] = String(gs || "").split(/[\s,;]+/).map((x) => x.trim().toUpperCase()).filter((x) => P().grades.includes(x));
    }
    const certificateReps = {};
    for (const line of $("#sReps").value.split("\n")) {
      const [e, d] = line.split("="); const email = lc(e), dept = String(d || "").trim();
      if (email.includes("@") && dept) certificateReps[email] = dept;
    }
    const { staff, awardsOnly, names } = parseStaffBox();
    return {
      academicYear: $("#sYear").value.trim(), semester: $("#sSem").value, period: $("#sPeriod").value,
      admins: lines("#sAdmins"), leadership: lines("#sLead"),
      reportTeam: lines("#sReport"), transcriptTeam: lines("#sTranscript"), awardsOnly,
      divisionHeads, certificateReps, awardCategoryGivers: P().awardCategoryGivers || {}, awardCatchup: $("#sCatchup").checked, advisors, staff, names,
    };
  };
  const writeSettingsJson = async (json) => {
    if (S.settingsItem) await graph("PATCH", `${itemsUrl(L.settings)}/${S.settingsItem.id}/fields`, { Json: JSON.stringify(json, null, 1) });
    else await graph("POST", itemsUrl(L.settings), { fields: { Title: "config", Json: JSON.stringify(json, null, 1) } });
    await loadAll();
  };

  $("#saveSettings").onclick = async () => {
    const json = collectSettingsJson();
    if (!json.admins.includes(S.me) && !confirm("You are removing yourself from the admins. Continue?")) return;
    try {
      await writeSettingsJson(json);
      if (S.pde.loaded) { try { await savePdeSettings(); await loadPde(); } catch (_) {} }   // bobaes read the term from the PDE site
      render(); flash("ok", "Saved. Click Save staff & apply permissions (step 4) so SharePoint matches.");
    } catch (e) { flash("error", e.message); }
  };

  $("#saveStaffOnly").onclick = async () => {
    const json = collectSettingsJson();
    try {
      await writeSettingsJson(json);
      render(); flash("ok", `Saved ${json.staff.length} staff. They now appear in "View as". Click "Save staff & apply permissions" to update SharePoint access too.`);
    } catch (e) { flash("error", e.message); }
  };

  $("#applyPerms").onclick = async () => {
    const log = $("#permLog"); const out = (s) => (log.textContent += s + "\n");
    log.textContent = ""; $("#applyPerms").disabled = true;
    try {
      const json = collectSettingsJson();
      out("Saving staff and people to Reporting Settings…");
      await writeSettingsJson(json);
      await applyPermissions(specs.filter((s) => S.lists[s.name]), json.staff, out);
      out("Done. Refreshing View as menu…");
      renderShell();
    } catch (e) { out("FAILED: " + e.message); out("Use the manual links below instead."); }
    $("#applyPerms").disabled = false;
  };
  bindYearTools();
  bindPdeSetup();
}

// Rename a subject in one grade: moves every mark row (all periods, every grade list, so guests too) whose class is
// in that grade, then renames the Subjects row (or hides it if the new name already exists). Versioning keeps the old values.
// With a level, only rows at that class level move and the level is cleared (a paper entered as a level becomes its own subject).
// If the bobae already has a row under the new name (same level and period), the empty one of the two is deleted (recycle bin);
// if both have entries, the moving row is left alone and counted as a clash.
async function renameSubject(g, from, to, level) {
  const all = (await Promise.all(P().grades.filter((x) => S.lists[marksListName(x)])
    .map(async (x) => (await readList(marksListName(x))).map((r) => ({ ...r, list: x }))))).flat().filter((r) => classGradeOf(r) === g && r.f.AcademicYear === P().academicYear);   // this year only: earlier years keep the names printed on their report cards and transcripts
  const key = (r, lvl) => [r.f.StudentID, lc(lvl), r.f.AcademicYear, r.f.Semester, r.f.Period].join("|");
  const empty = (r) => blank(r.f.Score) && blank(r.f.Behaviour) && !(r.f.Remark || "").trim() && !r.f.Concern;
  const have = new Map(all.filter((r) => r.f.Subject === to).map((r) => [key(r, r.f.ClassLevel), r]));
  const rows = all.filter((r) => r.f.Subject === from && (level == null || lc(r.f.ClassLevel) === lc(level)));
  const url = (r) => `${itemsUrl(marksListName(r.list))}/${r.id}`;
  const reqs = [];
  let moved = 0, clash = 0;
  for (const r of rows) {
    const t = have.get(key(r, level == null ? r.f.ClassLevel : ""));
    if (t && empty(r)) { reqs.push({ method: "DELETE", url: url(r) }); continue; }
    if (t && !empty(t)) { clash++; continue; }
    if (t) reqs.push({ method: "DELETE", url: url(t) });
    reqs.push({ method: "PATCH", url: `${url(r)}/fields`, body: level == null ? { Subject: to } : { Subject: to, ClassLevel: "" } }); moved++;
  }
  const failed = batchFailures(await batch(reqs)).length;
  const src = S.subjects.find((s) => s.f.Grade === g && s.f.Title === from), dst = S.subjects.find((s) => s.f.Grade === g && lc(s.f.Title) === lc(to));
  if (level != null) {
    // Only some rows moved: the old subject stays; make sure the new one exists and is shown.
    if (!dst) S.subjects.push(norm(await graph("POST", itemsUrl(L.subjects), { fields: { Title: to, Grade: g, SubjectType: src?.f.SubjectType || "I", PrintsOnCard: true,
      SortOrder: (src?.f.SortOrder ?? Math.max(0, ...S.subjects.map((s) => s.f.SortOrder || 0))) + 1 } })));
    else if (dst.f.PrintsOnCard === false) { await graph("PATCH", `${itemsUrl(L.subjects)}/${dst.id}/fields`, { PrintsOnCard: true }); dst.f.PrintsOnCard = true; }
  } else if (src && !dst) { await graph("PATCH", `${itemsUrl(L.subjects)}/${src.id}/fields`, { Title: to }); src.f.Title = to; }
  else if (src && dst) {
    await graph("PATCH", `${itemsUrl(L.subjects)}/${src.id}/fields`, { PrintsOnCard: false }); src.f.PrintsOnCard = false;
    if (dst.f.PrintsOnCard === false) { await graph("PATCH", `${itemsUrl(L.subjects)}/${dst.id}/fields`, { PrintsOnCard: true }); dst.f.PrintsOnCard = true; }
  }
  await loadMarks();
  // Keep PDE Settings core subjects in sync when a subject is renamed
  if (level == null && S.pde && S.pde.loaded && Array.isArray(S.pde.subjects[g]) && S.pde.subjects[g].some((x) => lc(x) === lc(from))) {
    try {
      const nextPde = { ...S.pde.subjects, [g]: [...new Set(S.pde.subjects[g].map((x) => lc(x) === lc(from) ? to : x))] };
      await savePdeSettings(nextPde);
      S.pde.subjects = nextPde;
    } catch (_) {}
  }
  return { moved: moved - failed, failed, clash };
}
// Setup step 5: maintain subjects and the award catalogue in place.
function bindYearTools() {
  const p = P();
  S.mgGrade = $("#mgGrade").value;
  if (!S.s5Tab) S.s5Tab = "subjects";
  const applyS5Tab = () => {
    $$("[data-s5tab]").forEach((b) => b.setAttribute("aria-selected", String(b.dataset.s5tab === S.s5Tab)));
    const pSub = $("#s5PanelSubjects"), pAw = $("#s5PanelAwards"), pCln = $("#s5PanelCleanup");
    if (pSub) pSub.hidden = S.s5Tab !== "subjects";
    if (pAw) pAw.hidden = S.s5Tab !== "awards";
    if (pCln) pCln.hidden = S.s5Tab !== "cleanup";
  };
  $$("[data-s5tab]").forEach((b) => {
    b.onclick = () => { S.s5Tab = b.dataset.s5tab; applyS5Tab(); };
  });
  applyS5Tab();
  const deleteUnusedSubject = async (item) => {
    const u = subjectUsageCounts(item.f.Grade, item.f.Title);
    if (u.year > 0 || u.goals > 0) {
      flash("warn", `Cannot delete ${item.f.Grade} "${item.f.Title}" because it has ${u.year} mark row(s) this year${u.goals ? ` and ${u.goals} PDE goal(s)` : ""}. Use Rename or untick Shown to teachers instead.`);
      return;
    }
    const extra = u.ever > 0 ? `\n\nNote: it has ${u.ever} mark row(s) from a previous academic year (those archived marks stay safe).` : "";
    if (!confirm(`Delete "${item.f.Title}" from ${item.f.Grade} in SharePoint Subjects?\n\nIt has 0 marks this year and 0 PDE goals. It will go to the SharePoint Recycle Bin.${extra}`)) return;
    try {
      await graph("DELETE", `${itemsUrl(L.subjects)}/${item.id}`);
      S.subjects = S.subjects.filter((s) => s.id !== item.id);
      drawSubjects();
      flash("ok", `Deleted ${item.f.Grade} "${item.f.Title}" from Subjects.`);
    } catch (e) { flash("error", e.message); }
  };

  const drawSubjects = () => {
    const g = S.mgGrade;
    const list = S.subjects.filter((s) => s.f.Grade === g);
    $("#mgSubjects").innerHTML = `
      <div class="table-wrap"><table><thead><tr><th>Subject</th><th>Type</th><th class="center">Shown to teachers</th><th class="small">This year</th><th></th></tr></thead><tbody>
        ${list.map((s) => {
          const u = subjectUsageCounts(g, s.f.Title);
          const canDel = u.year === 0 && u.goals === 0;
          return `<tr><td>${esc(s.f.Title)}</td><td><select data-stype="${s.id}" style="width:190px"><option value="I">I · academic</option><option value="II" ${s.f.SubjectType === "II" ? "selected" : ""}>II · extracurricular</option></select></td>
          <td class="center"><input type="checkbox" data-subj="${s.id}" ${s.f.PrintsOnCard !== false ? "checked" : ""}></td>
          <td class="small muted">${u.year ? `${u.year} row${u.year === 1 ? "" : "s"}` : "Unused"}</td>
          <td style="white-space:nowrap"><button class="btn small" data-ren="${s.id}">Rename</button>${canDel ? ` <button class="btn small danger" data-delsub="${s.id}" title="Never used this year — delete from SharePoint Subjects">Delete</button>` : ""}</td></tr>`;
        }).join("")
          || `<tr><td colspan="5" class="muted">No subjects for ${esc(g)} yet.</td></tr>`}
      </tbody></table></div>
      <div class="row">
        <label style="flex:1;min-width:200px"><span>New subject or elective for ${esc(g)}</span><input id="nsName" maxlength="80" placeholder="e.g. Elective (Robotics)"></label>
        <label style="max-width:190px"><span>Type</span><select id="nsType"><option value="I">I · academic</option><option value="II">II · extracurricular</option></select></label>
        <button class="btn" id="nsAdd">Add</button>
      </div>`;
    $$("[data-subj]").forEach((c) => (c.onchange = async () => {
      try { await graph("PATCH", `${itemsUrl(L.subjects)}/${c.dataset.subj}/fields`, { PrintsOnCard: c.checked }); S.subjects.find((s) => s.id === c.dataset.subj).f.PrintsOnCard = c.checked; drawSubjectAudit(); flash("ok", "Saved."); }
      catch (e) { c.checked = !c.checked; flash("error", e.message); }
    }));
    $$("[data-stype]").forEach((sel) => (sel.onchange = async () => {
      try { await graph("PATCH", `${itemsUrl(L.subjects)}/${sel.dataset.stype}/fields`, { SubjectType: sel.value }); S.subjects.find((s) => s.id === sel.dataset.stype).f.SubjectType = sel.value; flash("ok", "Saved. Classes created from now on use the new type."); }
      catch (e) { sel.value = sel.value === "I" ? "II" : "I"; flash("error", e.message); }
    }));
    $("#nsAdd").onclick = async () => {
      const name = $("#nsName").value.replace(/\s+/g, " ").trim(); if (!name) return;
      if (list.some((s) => lc(s.f.Title) === lc(name))) return flash("warn", `${g} already has "${name}". Tick it to show it again.`);
      try {
        const it = await graph("POST", itemsUrl(L.subjects), { fields: { Title: name, Grade: g, SubjectType: $("#nsType").value, PrintsOnCard: true,
          SortOrder: Math.max(0, ...S.subjects.map((s) => s.f.SortOrder || 0)) + 1 } });
        S.subjects.push(norm(it)); drawSubjects(); flash("ok", `Added "${name}" to ${g}.`);
      } catch (e) { flash("error", e.message); }
    };
    $$("[data-ren]").forEach((b) => (b.onclick = async () => {
      const from = S.subjects.find((s) => s.id === b.dataset.ren).f.Title;
      const to = (prompt(`Rename ${g} "${from}" to:\n\nEvery class and mark under the old name (all periods) moves to the new name. The report card prints the new name.`, from) || "").replace(/\s+/g, " ").trim();
      if (!to || to === from) return;
      await runRename(g, from, to);
    }));
    $$("[data-delsub]").forEach((b) => (b.onclick = async () => {
      const item = S.subjects.find((s) => s.id === b.dataset.delsub);
      if (item) await deleteUnusedSubject(item);
    }));
    drawPlanned();
    drawSubjectAudit();
  };
  const runRename = async (g, from, to) => {
    flash("", `Renaming ${g} "${from}"… reading every marks list.`);
    try {
      const r = await renameSubject(g, from, to);
      drawSubjects();
      flash(r.failed || r.clash ? "warn" : "ok", `${g}: "${from}" → "${to}". ${r.moved} mark row${r.moved === 1 ? "" : "s"} moved`
        + (r.failed ? `, ${r.failed} failed (try again)` : "") + (r.clash ? `, ${r.clash} left under the old name because the bobae already has a "${to}" row (check them on the Health check)` : "") + ".");
    } catch (e) { flash("error", e.message); }
  };
  // Planned changes from config (pendingSubjectChanges): status is read from the live Subjects list, with Minimise/Expand toggle.
  const drawPlanned = () => {
    const find = (g, n) => S.subjects.find((s) => s.f.Grade === g && lc(s.f.Title) === lc(n));
    const shown = (x) => x && x.f.PrintsOnCard !== false;
    const status = (c) => {
      if (c.rename && c.level != null) return allMarks().some((r) => classGradeOf(r) === c.grade && r.f.Subject === c.rename && lc(r.f.ClassLevel) === lc(c.level)) ? "todo" : "skip";
      if (c.rename) { const a = find(c.grade, c.rename), b = find(c.grade, c.to); return shown(b) && !shown(a) ? "done" : a ? "todo" : c.optional ? "skip" : "missing"; }
      if (c.hide) return shown(find(c.grade, c.hide)) ? "todo" : c.optional ? "skip" : "done";
      return shown(find(c.grade, c.add)) ? "done" : "todo";
    };
    const plan = (P().pendingSubjectChanges || []).filter((c) => status(c) !== "skip");
    if (!plan.length) return ($("#mgPlanned").innerHTML = "");
    const what = (c) => c.rename ? `${c.level != null ? `Move “${esc(c.rename)}” classes at level “${esc(c.level)}”` : `Rename “${esc(c.rename)}”`} → “${esc(c.to)}”` : c.hide ? `Hide “${esc(c.hide)}”` : `Add “${esc(c.add)}” (${esc(c.type || "I")})`;
    const badge = { done: `<span class="badge ok">Done</span>`, todo: `<span class="badge warn">To do</span>`, missing: `<span class="badge">Old name not found</span>` };
    const todo = plan.filter((c) => status(c) === "todo");
    const doneN = plan.filter((c) => status(c) === "done").length;
    if (S.plannedCollapsed === undefined) S.plannedCollapsed = todo.length === 0;
    const min = Boolean(S.plannedCollapsed);
    $("#mgPlanned").innerHTML = `
      <div class="row" style="margin-top:16px; justify-content:space-between; align-items:center">
        <div class="row" style="gap:8px; align-items:center">
          <h3 style="margin:0">Planned subject changes</h3>
          <span class="badge ${todo.length ? "warn" : "ok"}">${todo.length ? `${todo.length} to do · ${doneN} done` : `All ${doneN} done`}</span>
        </div>
        <button type="button" class="btn small" id="planToggle">${min ? `Show (${plan.length})` : "Minimise"}</button>
      </div>
      ${min ? "" : `
        <p class="small muted">Requested by staff and set up by ICT. Renames move the marks too. "Old name not found" means the live list uses a different name: use Rename in the table above instead.</p>
        <div class="table-wrap"><table><thead><tr><th>Grade</th><th>Change</th><th>Why</th><th></th></tr></thead><tbody>
          ${plan.map((c) => `<tr><td>${esc(c.grade)}</td><td>${what(c)}</td><td class="small muted">${esc(c.why || "")}</td><td>${badge[status(c)]}</td></tr>`).join("")}
        </tbody></table></div>
        ${todo.length ? `<p><button class="btn primary" id="planApply">Apply ${todo.length} change${todo.length > 1 ? "s" : ""}</button></p>` : ""}`}`;
    $("#planToggle").onclick = () => { S.plannedCollapsed = !S.plannedCollapsed; drawPlanned(); };
    if (min || !todo.length) return;
    $("#planApply").onclick = async () => {
      if (!confirm(`Apply these ${todo.length} subject changes?\n\n${todo.map((c) => `${c.grade}: ${what(c).replace(/[“”]/g, '"')}`).join("\n")}\n\nTake a Snapshot first (Health check card) if you haven't today.`)) return;
      $("#planApply").disabled = true;
      const notes = []; let bad = false;
      for (const c of todo) {
        try {
          if (c.rename) { const r = await renameSubject(c.grade, c.rename, c.to, c.level); bad ||= !!(r.failed || r.clash); notes.push(`${c.grade} ${c.to}: ${r.moved} mark rows moved${r.failed ? `, ${r.failed} failed` : ""}${r.clash ? `, ${r.clash} clashes` : ""}`); }
          else if (c.hide) {
            const x = find(c.grade, c.hide); await graph("PATCH", `${itemsUrl(L.subjects)}/${x.id}/fields`, { PrintsOnCard: false }); x.f.PrintsOnCard = false;
            const left = allMarks().filter((r) => classGradeOf(r) === c.grade && r.f.Subject === x.f.Title).length;
            if (left) { bad = true; notes.push(`${c.grade} "${x.f.Title}" is hidden but still has ${left} mark row${left > 1 ? "s" : ""}: use Rename on it`); }
          }
          else {
            const x = find(c.grade, c.add);
            if (x) { await graph("PATCH", `${itemsUrl(L.subjects)}/${x.id}/fields`, { PrintsOnCard: true }); x.f.PrintsOnCard = true; }
            else S.subjects.push(norm(await graph("POST", itemsUrl(L.subjects), { fields: { Title: c.add, Grade: c.grade, SubjectType: c.type || "I", PrintsOnCard: true,
              SortOrder: Math.max(0, ...S.subjects.map((s) => s.f.SortOrder || 0)) + 1 } })));
          }
        } catch (e) { bad = true; notes.push(`${c.grade} ${c.rename || c.hide || c.add}: ${e.message}`); }
      }
      drawSubjects();
      flash(bad ? "warn" : "", `Applied.${notes.length ? " " + notes.join("; ") : ""}`);
    };
  };

  // Duplicate & unused subjects cleanup (across all grades or current grade; Rename or Delete unused SharePoint rows)
  const drawSubjectAudit = () => {
    const box = $("#mgSubjectAudit");
    if (!box) return;
    if (S.subAuditMin === undefined) S.subAuditMin = true;
    if (!S.subAuditScope) S.subAuditScope = "year"; // "year" | "semester"
    if (!S.subAuditGrade) S.subAuditGrade = "all";  // "all" | grade
    const scope = S.subAuditScope;
    const grFilter = S.subAuditGrade;

    const normSub = (t) => lc(t).replace(/[&+]/g, " and ").replace(/[^a-z0-9\s]/g, " ").replace(/\bmathematics\b/g, "maths").replace(/\bmath\b/g, "maths").replace(/\s+/g, " ").trim();
    const tokensOf = (t) => new Set(normSub(t).split(" ").filter((w) => w.length > 1 && !["and", "the", "for", "of", "in", "level"].includes(w)));
    const pool = S.subjects.filter((s) => grFilter === "all" || s.f.Grade === grFilter);

    // 1. Exact & near-duplicate subjects within the same grade
    const byGrade = new Map();
    for (const s of pool) (byGrade.get(s.f.Grade) || (byGrade.set(s.f.Grade, []), byGrade.get(s.f.Grade))).push(s);
    const dupPairs = [];
    for (const [gr, list] of byGrade) {
      for (let i = 0; i < list.length; i++) {
        const a = list[i], na = normSub(a.f.Title), ta = tokensOf(a.f.Title);
        for (let j = i + 1; j < list.length; j++) {
          const b = list[j], nb = normSub(b.f.Title), tb = tokensOf(b.f.Title);
          if (!na || !nb) continue;
          const exact = na === nb;
          const inter = [...ta].filter((w) => tb.has(w)).length;
          const minLen = Math.min(ta.size, tb.size);
          const maxLen = Math.max(ta.size, tb.size);
          const near = !exact && minLen >= 2 && inter === minLen && (maxLen - minLen) <= 2;
          if (exact || near) dupPairs.push({ grade: gr, a, b, kind: exact ? "Duplicate" : "Similar" });
        }
      }
    }

    // 2. Unused subjects (never touched the whole academic year or whole semester)
    const unused = pool.map((s) => ({ s, u: subjectUsageCounts(s.f.Grade, s.f.Title) }))
      .filter(({ u }) => (scope === "year" ? u.year === 0 : u.sem === 0) && u.goals === 0)
      .sort((x, y) => P().grades.indexOf(x.s.f.Grade) - P().grades.indexOf(y.s.f.Grade) || x.s.f.Title.localeCompare(y.s.f.Title));

    const totalFlags = dupPairs.length + unused.length;
    const min = Boolean(S.subAuditMin);
    box.innerHTML = `
      <div class="row" style="margin-top:16px; justify-content:space-between; align-items:center">
        <div class="row" style="gap:8px; align-items:center">
          <h3 style="margin:0">Duplicate &amp; unused subjects</h3>
          <span class="badge ${totalFlags ? "warn" : "ok"}">${dupPairs.length} duplicate${dupPairs.length === 1 ? "" : "s"} · ${unused.length} unused (${scope === "year" ? "whole year" : "this semester"})</span>
        </div>
        <button type="button" class="btn small" id="subAuditToggle">${min ? "Show" : "Minimise"}</button>
      </div>
      ${min ? "" : `
        <div class="row" style="gap:8px; margin:8px 0 10px; align-items:flex-end">
          <label style="max-width:170px"><span>Check unused across</span>
            <select id="saScope">
              <option value="year" ${scope === "year" ? "selected" : ""}>Whole year (${esc(P().academicYear)})</option>
              <option value="semester" ${scope === "semester" ? "selected" : ""}>This semester (${esc(P().semester)})</option>
            </select>
          </label>
          <label style="max-width:150px"><span>Grade</span>
            <select id="saGrade">
              <option value="all" ${grFilter === "all" ? "selected" : ""}>All grades</option>
              ${P().grades.map((g) => `<option value="${esc(g)}" ${grFilter === g ? "selected" : ""}>${esc(g)}</option>`).join("")}
            </select>
          </label>
          <span class="small muted" style="padding-bottom:8px">Rename merges marks into the new name; Delete removes unused rows from SharePoint (goes to Recycle Bin).</span>
        </div>
        ${dupPairs.length ? `
          <div class="table-wrap" style="margin-bottom:10px"><table>
            <thead><tr><th>Grade</th><th>Subject A</th><th>Subject B</th><th>Match</th><th>Actions</th></tr></thead>
            <tbody>${dupPairs.map(({ grade, a, b, kind }) => {
              const ua = subjectUsageCounts(grade, a.f.Title), ub = subjectUsageCounts(grade, b.f.Title);
              return `<tr>
                <td><b>${esc(grade)}</b></td>
                <td>${esc(a.f.Title)} <span class="small muted">(${ua.year} yr${a.f.PrintsOnCard === false ? " · hidden" : ""})</span></td>
                <td>${esc(b.f.Title)} <span class="small muted">(${ub.year} yr${b.f.PrintsOnCard === false ? " · hidden" : ""})</span></td>
                <td><span class="badge warn">${esc(kind)}</span></td>
                <td style="white-space:nowrap">
                  <button class="btn small" data-saren="${a.id}">Rename A</button>
                  <button class="btn small" data-saren="${b.id}">Rename B</button>
                  ${ua.year === 0 && ua.goals === 0 ? `<button class="btn small danger" data-sadel="${a.id}">Delete A</button>` : ""}
                  ${ub.year === 0 && ub.goals === 0 ? `<button class="btn small danger" data-sadel="${b.id}">Delete B</button>` : ""}
                </td>
              </tr>`;
            }).join("")}</tbody>
          </table></div>` : ""}
        ${unused.length ? `
          <div class="table-wrap"><table>
            <thead><tr><th>Grade</th><th>Unused subject (${scope === "year" ? "0 marks all year" : "0 marks this semester"})</th><th>Status</th><th></th></tr></thead>
            <tbody>${unused.map(({ s, u }) => `<tr>
              <td><b>${esc(s.f.Grade)}</b></td>
              <td>${esc(s.f.Title)}${u.ever > 0 ? ` <span class="small muted">(${u.ever} archived row${u.ever === 1 ? "" : "s"} in past year)</span>` : ""}</td>
              <td>${s.f.PrintsOnCard === false ? `<span class="badge">Hidden</span>` : `<span class="badge info">Shown</span>`}</td>
              <td style="white-space:nowrap">
                <button class="btn small" data-saren="${s.id}">Rename</button>
                <button class="btn small" data-sahide="${s.id}">${s.f.PrintsOnCard === false ? "Show" : "Hide"}</button>
                ${u.year === 0 && u.goals === 0 ? `<button class="btn small danger" data-sadel="${s.id}">Delete</button>` : `<span class="small muted" title="Has rows in the other semester of this year">Used other sem</span>`}
              </td>
            </tr>`).join("")}</tbody>
          </table></div>` : `<p class="small muted" style="margin:6px 0 0">No unused subjects found for this filter.</p>`}
      `}`;

    $("#subAuditToggle", box).onclick = () => { S.subAuditMin = !S.subAuditMin; drawSubjectAudit(); };
    if (min) return;
    $("#saScope", box).onchange = (e) => { S.subAuditScope = e.target.value; drawSubjectAudit(); };
    $("#saGrade", box).onchange = (e) => { S.subAuditGrade = e.target.value; drawSubjectAudit(); };
    $$("[data-saren]", box).forEach((b) => (b.onclick = async () => {
      const item = S.subjects.find((s) => s.id === b.dataset.saren);
      if (!item) return;
      const to = (prompt(`Rename ${item.f.Grade} "${item.f.Title}" to:\n\nIf you enter an existing subject's exact name, marks merge into it cleanly.`, item.f.Title) || "").replace(/\s+/g, " ").trim();
      if (!to || to === item.f.Title) return;
      await runRename(item.f.Grade, item.f.Title, to);
    }));
    $$("[data-sahide]", box).forEach((b) => (b.onclick = async () => {
      const item = S.subjects.find((s) => s.id === b.dataset.sahide);
      if (!item) return;
      const next = item.f.PrintsOnCard === false;
      try {
        await graph("PATCH", `${itemsUrl(L.subjects)}/${item.id}/fields`, { PrintsOnCard: next });
        item.f.PrintsOnCard = next;
        drawSubjects();
        flash("ok", `${item.f.Grade} "${item.f.Title}" ${next ? "shown" : "hidden"}.`);
      } catch (e) { flash("error", e.message); }
    }));
    $$("[data-sadel]", box).forEach((b) => (b.onclick = async () => {
      const item = S.subjects.find((s) => s.id === b.dataset.sadel);
      if (item) await deleteUnusedSubject(item);
    }));
  };

  $("#mgGrade").onchange = (e) => { S.mgGrade = e.target.value; drawSubjects(); };
  drawSubjects();

  const all = S.catalogueAll || [];
  const cats = [...new Set(all.map((c) => c.f.Category).filter(Boolean))].sort();
  $("#mcCat").innerHTML = `<option value="">All categories (${all.length})</option>` + cats.map((c) => `<option ${c === S.mcCat ? "selected" : ""}>${esc(c)}</option>`).join("");

  const auditCatalogue = () => {
    const active = (S.catalogueAll || []).filter((c) => c.f.Active !== false);
    const normTitle = (s) => lc(s).replace(/[–—-]+/g, " ").replace(/[^a-z0-9\s]/g, "").replace(/\s+/g, " ").trim();
    const stop = new Set(["award", "awards", "certificate", "of", "the", "for", "in", "and", "student", "students", "school", "service", "point", "points"]);
    const wordsOf = (s) => normTitle(s).split(" ").filter((w) => w.length > 1 && !stop.has(w)).map((w) => w.replace(/(ies)$/, "y").replace(/(s)$/, ""));
    const tagOf = (s) => {
      const t = lc(s);
      const parts = [];
      for (const rx of [/\b(midterm|finals?|fall|spring)\b/g, /\b(1st|2nd|3rd|first|second|third|gold|silver|bronze|honours?|high honours?)\b/g, /\b(primary|secondary|middle|high school|elementary|g\d+|grade\s*\d+)\b/g]) {
        const m = t.match(rx);
        if (m) parts.push(...m);
      }
      return [...new Set(parts)].sort().join("|");
    };
    const editDist = (a, b) => {
      if (Math.abs(a.length - b.length) > 2) return 9;
      const m = a.length, n = b.length;
      const dp = Array.from({ length: m + 1 }, (_, i) => [i]);
      for (let j = 1; j <= n; j++) dp[0][j] = j;
      for (let i = 1; i <= m; i++) {
        for (let j = 1; j <= n; j++) {
          dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
        }
      }
      return dp[m][n];
    };
    const usedCount = (c) => S.awards.filter((a) => lc(a.f.AwardName) === lc(c.f.Title) || lc(a.f.AwardName).startsWith(lc(c.f.Title) + " –")).length;

    // 1. Exact duplicates among active awards (same normalized title, same or different category)
    const byNorm = new Map();
    for (const c of active) {
      const k = normTitle(c.f.Title);
      if (!k) continue;
      (byNorm.get(k) || (byNorm.set(k, []), byNorm.get(k))).push(c);
    }
    const exact = [...byNorm.values()].filter((g) => g.length > 1);

    const splitVariant = (s) => {
      const mPar = /^(.*?)\s*\(([^)]+)\)\s*$/.exec(String(s || "").trim());
      if (mPar) return [normTitle(mPar[1]), normTitle(mPar[2])];
      const mSep = /^(.*?)\s*(?:[:–—]|\s-\s)\s*(.+)$/.exec(String(s || "").trim());
      if (mSep) return [normTitle(mSep[1]), normTitle(mSep[2])];
      return [normTitle(s), ""];
    };
    // 2. Very similar / possibly repeating pairs among active awards (excluding exact duplicates and intentional variant series)
    const exactIds = new Set(exact.flat().map((c) => c.id));
    const similar = [];
    for (let i = 0; i < active.length; i++) {
      const a = active[i], na = normTitle(a.f.Title), wa = new Set(wordsOf(a.f.Title)), ta = tagOf(a.f.Title);
      const [baseA, qualA] = splitVariant(a.f.Title);
      if (!na) continue;
      for (let j = i + 1; j < active.length; j++) {
        const b = active[j], nb = normTitle(b.f.Title);
        if (!nb || na === nb) continue;
        if (exactIds.has(a.id) && exactIds.has(b.id) && na === nb) continue;
        const tb = tagOf(b.f.Title);
        if (ta !== tb) continue; // skip intentional Midterm vs Final, 1st vs 2nd, Primary vs Secondary
        // Skip intentional series with distinct qualifiers like "Core Value Award of the Month (Respect)" vs "(Wisdom)"
        const [baseB, qualB] = splitVariant(b.f.Title);
        if (qualA && qualB && baseA === baseB && qualA !== qualB && editDist(qualA, qualB) > 2) continue;
        const wb = new Set(wordsOf(b.f.Title));
        const inter = [...wa].filter((w) => wb.has(w)).length;
        const union = new Set([...wa, ...wb]).size;
        const jacc = union ? inter / union : 0;
        const contained = Math.min(na.length, nb.length) >= 6 && (na.includes(nb) || nb.includes(na));
        const closeTypo = Math.min(na.length, nb.length) >= 6 && editDist(na, nb) <= 2;
        if (closeTypo || (inter >= 2 && jacc >= 0.72) || (contained && inter >= 1)) {
          similar.push({ a, b, reason: closeTypo ? "Near-identical spelling" : contained ? "One title contains the other" : "Very similar wording" });
        }
      }
    }

    // 3. Real Service Points items (never External Awards like DCHSS / Korean Chamber, and never regular certificates)
    const isExternalName = (c) => /\b(dchss|dhss|korean\s+(?:chamber|consulate)|external)\b/i.test(`${c.f.Category || ""} ${c.f.Title || ""}`);
    const wrongExternal = active.filter((c) => isExternalName(c) && c.f.CertificateType !== "External Award");
    const serviceList = active.filter((c) =>
      c.f.CertificateType !== "External Award"
      && !isExternalName(c)
      && (c.f.CertificateType === "Service Points" || /^teach(?:er|ing)\s+assistant\b/i.test(String(c.f.Title || "").trim()))
    );
    return { activeCount: active.length, exact, similar, serviceList, wrongExternal, usedCount };
  };

  const drawAwards = () => {
    const allNow = S.catalogueAll || [];
    const catsNow = [...new Set(allNow.map((c) => c.f.Category).filter(Boolean))].sort();
    if (S.mcCat && !catsNow.includes(S.mcCat)) S.mcCat = "";
    $("#mcCat").innerHTML = `<option value="">All categories (${allNow.length})</option>` + catsNow.map((c) => `<option ${c === S.mcCat ? "selected" : ""}>${esc(c)}</option>`).join("");
    const delCatBtn = $("#mcDelCat");
    if (delCatBtn) {
      const catCount = S.mcCat ? allNow.filter((c) => c.f.Category === S.mcCat).length : 0;
      delCatBtn.hidden = !S.mcCat || !catCount;
      delCatBtn.textContent = `Remove "${S.mcCat}" (${catCount})`;
    }

    const q = lc($("#mcFind").value);
    const list = allNow.filter((c) => (!S.mcCat || c.f.Category === S.mcCat) && (!q || lc(c.f.Title).includes(q)));
    const aud = auditCatalogue();
    const hiddenItems = allNow.filter((c) => c.f.Active === false);
    const defaultServiceCat = catsNow.find((c) => lc(c) === "service points") || "Service Points";
    const generalTAItem = allNow.find((c) => c.f.Active !== false && isGeneralTA(c) && !/library/i.test(c.f.Category || ""));
    const hasGeneralTA = Boolean(generalTAItem);

    // Detect grade/class-specific wording in Service Points / helper awards (e.g. "Class 11 Helper", "G10 Service", "Grade 9 Helper")
    const suggestStandardTitle = (title) => {
      const t = String(title || "").trim();
      const hasGradeNum = /\b(?:class|grade|gr\.?|year)\s*\d+\b|\b[gG]\d{1,2}\b|\b\d+(?:st|nd|rd|th)\s+grade\b/i.test(t);
      if (!hasGradeNum) return null;
      let cleaned = t
        .replace(/\b(?:grade|gr\.?|year)\s*\d+\b/gi, "")
        .replace(/\b[gG]\d{1,2}\b/g, "")
        .replace(/\b\d+(?:st|nd|rd|th)\s+grade\b/gi, "")
        .replace(/\bclass\s*\d+\b/gi, "Class")
        .replace(/\s*[-–/:()]\s*$/g, "")
        .replace(/^\s*[-–/:()]\s*/g, "")
        .replace(/\s{2,}/g, " ")
        .trim();
      if (!cleaned || lc(cleaned) === lc(t)) return null;
      return cleaned.replace(/^class\s+class\b/i, "Class");
    };
    const serviceToMove = aud.serviceList.filter((c) => lc(c.f.Category || "") !== lc(defaultServiceCat));
    const gradeSpecificSvc = aud.serviceList.map((c) => ({ c, suggested: suggestStandardTitle(c.f.Title) })).filter((x) => x.suggested);
    const standardRoles = [
      { title: "Teacher Assistant", criteria: "Helping any subject teacher (Art, Chinese, ICT, Library, Science, etc.) with regular tasks. Pick your subject when giving points." },
      { title: "Class Helper", criteria: "Regular homeroom or classroom support across any grade (replaces grade-specific class helper titles)." },
      { title: "Library Helper", criteria: "Assisting with library duties, shelving, and book check-in/out." },
      { title: "School Service", criteria: "Ongoing service supporting the school community." },
      { title: "Event Helper", criteria: "Helping set up, run, or support a school event." },
    ];
    const missingStdRoles = standardRoles.filter((r) => !allNow.some((c) => c.f.Active !== false && lc(c.f.Title) === lc(r.title) && lc(c.f.Category || "") === lc(defaultServiceCat)));

    const prevScrollY = window.scrollY;
    const prevOpen = {
      audBox: $("#audBox")?.open,
      audSimilarBox: $("#audSimilarBox")?.open,
      audHiddenBox: $("#audHiddenBox")?.open,
      svcStdBox: $("#svcStdBox")?.open,
      svcMoveBox: $("#svcMoveBox")?.open,
      mcHealthBox: $("#mcHealthBox")?.open,
      mcAccessBox: $("#mcAccessBox")?.open,
    };
    const rowMeta = (c) => {
      const used = aud.usedCount(c);
      return `<b>${esc(c.f.Title)}</b> <span class="muted">· ${esc(c.f.Category || "No category")} · ${esc(c.f.CertificateType || "—")} · ${seasonLabel(c.f.Season)}${used ? ` · given ${used}× this sem` : ""}</span>`;
    };
    const auditHtml = `
      <details id="audBox" style="margin:0 0 10px; padding:10px 12px; border:1px solid var(--border); border-radius:8px; background:var(--surface-2)" ${(prevOpen.audBox !== undefined ? prevOpen.audBox : aud.exact.length > 0) ? "open" : ""}>
        <summary style="cursor:pointer; font-weight:600">
          Duplicate check: ${aud.exact.length ? `<span style="color:var(--warn)">${aud.exact.length} exact duplicate group(s)</span>` : "0 exact duplicates"} <span class="small muted">(${aud.activeCount} active${hiddenItems.length ? `, ${hiddenItems.length} hidden` : ""})</span>
        </summary>
        <div style="margin-top:10px">
          <div class="row" style="gap:8px; margin-bottom:10px; align-items:center">
            <button type="button" class="btn small" id="copyAud">Copy audit report</button>
            <button type="button" class="btn small" id="closeAudAll">Close all</button>
            <span class="small muted" id="copyAudMsg">Removing or hiding catalogue items never deletes awards already given to students.</span>
          </div>
          ${aud.exact.length ? `<div class="small" style="margin-bottom:10px"><b>Exact duplicates (same title):</b>
            <ul style="margin:4px 0 0; padding-left:18px">${aud.exact.map((grp) => `<li style="margin-bottom:6px">${grp.map((c) => `<div>${rowMeta(c)} <button type="button" class="btn small" data-aud-hide="${c.id}" style="padding:1px 7px;margin-left:6px">Hide</button> <button type="button" class="btn small danger" data-cat-del="${c.id}" style="padding:1px 7px">Remove</button></div>`).join("")}</li>`).join("")}</ul>
          </div>` : `<p class="small muted" style="margin:0 0 8px">No exact duplicate titles among active awards.</p>`}
          ${aud.similar.length ? `<details id="audSimilarBox" class="small" style="margin-bottom:8px" ${prevOpen.audSimilarBox ? "open" : ""}><summary style="cursor:pointer" class="muted">Optional: ${aud.similar.length} similar-wording pair(s) (open only if needed)</summary>
            <ul style="margin:6px 0 0; padding-left:18px">${aud.similar.slice(0, 40).map((pair) => `<li style="margin-bottom:6px">
              <div class="muted">${esc(pair.reason)}:</div>
              <div>1) ${rowMeta(pair.a)} <button type="button" class="btn small" data-aud-hide="${pair.a.id}" style="padding:1px 7px;margin-left:6px">Hide</button></div>
              <div>2) ${rowMeta(pair.b)} <button type="button" class="btn small" data-aud-hide="${pair.b.id}" style="padding:1px 7px;margin-left:6px">Hide</button></div>
            </li>`).join("")}${aud.similar.length > 40 ? `<li class="muted">…and ${aud.similar.length - 40} more.</li>` : ""}</ul>
          </details>` : ""}
          ${hiddenItems.length ? `<details id="audHiddenBox" class="small" style="margin-bottom:8px" ${prevOpen.audHiddenBox ? "open" : ""}><summary style="cursor:pointer" class="muted">Hidden awards (${hiddenItems.length})</summary>
            <ul style="margin:6px 0 0; padding-left:18px">${hiddenItems.map((c) => `<li>${rowMeta(c)} <button type="button" class="btn small" data-aud-show="${c.id}" style="padding:1px 7px;margin-left:6px">Show again</button> <button type="button" class="btn small danger" data-cat-del="${c.id}" style="padding:1px 7px">Remove</button></li>`).join("")}</ul>
          </details>` : ""}
        </div>
      </details>`;

    const serviceBoxHtml = `
      <details id="svcStdBox" style="margin:0 0 12px; padding:10px 12px; border:1px solid var(--border); border-radius:8px; background:var(--surface-2)" ${(prevOpen.svcStdBox !== undefined ? prevOpen.svcStdBox : (!hasGeneralTA || aud.wrongExternal.length > 0)) ? "open" : ""}>
        <summary style="cursor:pointer; font-weight:600">
          Standardise Service Points &amp; Teacher Assistant
          <span class="small muted">(${aud.serviceList.length} Service Points item${aud.serviceList.length === 1 ? "" : "s"}${aud.wrongExternal.length ? ` · ${aud.wrongExternal.length} external award(s) mis-tagged` : ""}${gradeSpecificSvc.length ? ` · ${gradeSpecificSvc.length} grade-specific` : ""})</span>
        </summary>
        <div style="margin-top:10px">
          ${hasGeneralTA
            ? `<div class="notice ok small" style="margin:0 0 10px"><b>Teacher Assistant (all subjects) is active ✓</b> — Teachers go to <b>Awards → Category: ${esc(generalTAItem.f.Category)} → Award: ${esc(generalTAItem.f.Title)} (choose subject)</b>, and the <b>Subject / area</b> dropdown (Art, Chinese, ICT, Library, etc.) appears right underneath.</div>`
            : `<div class="row" style="gap:10px; align-items:center; justify-content:space-between; margin:0 0 10px; padding:8px 10px; border:1px solid var(--border); border-radius:8px; background:var(--surface)">
                <span class="small"><b>Step 1 · Add Teacher Assistant (all subjects):</b> adds <b>Teacher Assistant</b> under <b>${esc(defaultServiceCat)}</b> so Art, Chinese, ICT, Library &amp; other teachers get a Subject dropdown automatically.</span>
                <button type="button" class="btn primary small" id="addGeneralTA">+ Add Teacher Assistant (all subjects)</button>
              </div>`}

          ${aud.wrongExternal.length ? `
            <div class="notice warn small" style="margin:0 0 10px">
              <b>External awards not tagged as "External Award" (${aud.wrongExternal.length}):</b> DCHSS / Korean Chamber awards are external (not Service Points).
              <ul style="margin:4px 0 0; padding-left:18px">${aud.wrongExternal.map((c) => `<li style="margin-bottom:4px">${rowMeta(c)}
                <button type="button" class="btn small" data-fix-ext="${c.id}" style="padding:1px 7px;margin-left:6px">Set type → External Award</button>
              </li>`).join("")}</ul>
            </div>` : ""}

          ${gradeSpecificSvc.length ? `
            <div class="small" style="margin-bottom:10px">
              <b>Grade/class-specific Service Points titles (${gradeSpecificSvc.length}) — student grades are already saved automatically (keeps each item's existing category):</b>
              <ul style="margin:4px 0 0; padding-left:18px">${gradeSpecificSvc.map(({ c, suggested }) => {
                const dupExists = allNow.some((x) => x.id !== c.id && x.f.Active !== false && lc(x.f.Title) === lc(suggested) && lc(x.f.Category || "") === lc(c.f.Category || ""));
                return `<li style="margin-bottom:4px">${rowMeta(c)} → suggested: <b>${esc(suggested)}</b> <span class="muted">(keeps "${esc(c.f.Category || defaultServiceCat)}")</span>
                  ${dupExists
                    ? `<button type="button" class="btn small danger" data-cat-del="${c.id}" style="padding:1px 7px;margin-left:6px">Remove (already in ${esc(c.f.Category || defaultServiceCat)})</button>`
                    : `<button type="button" class="btn small" data-svc-std="${c.id}" data-svc-name="${esc(suggested)}" style="padding:1px 7px;margin-left:6px">Rename to "${esc(suggested)}"</button>`}
                </li>`;
              }).join("")}</ul>
            </div>` : ""}

          ${serviceToMove.length ? `
            <details id="svcMoveBox" class="small" style="margin-bottom:10px" ${prevOpen.svcMoveBox ? "open" : ""}>
              <summary style="cursor:pointer" class="muted">Service Points items currently in other categories (${serviceToMove.length}) — categories like Class Officers or Student Council can stay as they are</summary>
              <ul style="margin:6px 0 0; padding-left:18px">${serviceToMove.map((c) => `<li style="margin-bottom:4px">${rowMeta(c)}
                <button type="button" class="btn small" data-svc-move="${c.id}" style="padding:1px 7px;margin-left:6px">Move to ${esc(defaultServiceCat)}</button>
                <button type="button" class="btn small danger" data-cat-del="${c.id}" style="padding:1px 7px">Remove</button>
              </li>`).join("")}</ul>
            </details>` : ""}

          ${missingStdRoles.length ? `
            <div class="small">
              <b>Quick-add standard "${esc(defaultServiceCat)}" roles:</b>
              <div class="row" style="gap:6px; margin-top:6px; flex-wrap:wrap">
                ${missingStdRoles.map((r) => `<button type="button" class="btn small" data-std-add="${esc(r.title)}" data-std-crit="${esc(r.criteria)}">+ ${esc(r.title)}</button>`).join("")}
              </div>
            </div>` : `<p class="small muted" style="margin:0">All standard Service Points roles are in place under <b>${esc(defaultServiceCat)}</b>.</p>`}
        </div>
      </details>`;

    const catDatalist = `<datalist id="mcCatList">${[...new Set([defaultServiceCat, ...catsNow])].sort().map((c) => `<option value="${esc(c)}">`).join("")}</datalist>`;

    const springOnlyShown = list.filter((c) => c.f.Season === "Spring");

    const awAudBox = $("#mgAwardAudit");
    if (awAudBox) awAudBox.innerHTML = `${auditHtml}${serviceBoxHtml}`;
    if (prevOpen.audBox !== undefined || prevOpen.svcStdBox !== undefined) window.scrollTo(0, prevScrollY);
    const badgeEl = $("#s5CleanBadge");
    if (badgeEl) {
      const cleanCount = aud.exact.length + aud.wrongExternal.length + (!hasGeneralTA ? 1 : 0);
      badgeEl.textContent = cleanCount ? `(${cleanCount})` : "";
    }

    const missingYl = YOUNG_LEADERS_AWARDS.filter((yl) => !allNow.some((c) => isYoungLeadersCat(c.f.Category) && lc(c.f.Title) === lc(yl.title)));

    // Category Health Summary (active/hidden counts, canonical sync status, safe auto-hide, 1-click copy for review)
    const healthCats = [...new Set([...catsNow, ...CANONICAL_AWARD_GROUPS.map((g) => catsNow.find((x) => g.match(x)) || g.category)])].sort((a, b) => a.localeCompare(b));
    const healthRows = healthCats.map((catName) => {
      const rowsInCat = allNow.filter((c) => c.f.Category === catName);
      const act = rowsInCat.filter((c) => c.f.Active !== false);
      const hid = rowsInCat.length - act.length;
      const types = [...new Set(act.map((c) => c.f.CertificateType).filter(Boolean))];
      const can = canonicalForCat(catName);
      const missingCan = can ? can.items.filter((it) => !allNow.some((c) => can.match(c.f.Category) && lc(c.f.Title) === lc(it.title))) : [];
      const nonStdActive = can ? act.filter((c) => !can.items.some((it) => lc(it.title) === lc(c.f.Title))) : [];
      const givers = catGivers(catName);
      const advCount = act.filter(advisorOnly).length;
      return { catName, act, hid, types, can, missingCan, nonStdActive, givers, advCount };
    });
    const sportsCats = healthRows.filter((r) => isSportsCat(r.catName));
    const healthBoxHtml = `
      <details id="mcHealthBox" style="margin:0 0 10px; padding:10px 12px; border:1px solid var(--border); border-radius:8px; background:var(--surface-2)" ${prevOpen.mcHealthBox ? "open" : ""}>
        <summary style="cursor:pointer; font-weight:600">
          Category health &amp; catalogue summary <span class="small muted">(${healthRows.length} categories · ${aud.activeCount} active, ${hiddenItems.length} hidden)</span>
        </summary>
        <div style="margin-top:10px">
          <div class="row" style="gap:6px; margin-bottom:10px; flex-wrap:wrap; align-items:center">
            <button type="button" class="btn small primary" id="mcCopyFullCat">Copy full catalogue summary</button>
            ${sportsCats.length ? `<button type="button" class="btn small" id="mcCopySportsCat">Copy PE / Sports items only</button>` : ""}
            <span class="small muted" id="mcHealthMsg">Hiding or syncing catalogue items never affects awards already saved for students.</span>
          </div>
          <div class="table-wrap" style="max-height:280px;overflow:auto"><table>
            <thead><tr><th>Category</th><th class="num">Active</th><th class="num">Hidden</th><th>Certificate types</th><th>Access</th><th>Actions</th></tr></thead>
            <tbody>${healthRows.map((r) => `<tr>
              <td><b>${esc(r.catName)}</b>${r.can ? ` <span class="badge ok" title="Grouped canonical menu active">Grouped</span>` : isSportsCat(r.catName) ? ` <span class="badge info">Tournament builder</span>` : isSubjectTeacherCat(r.catName) ? ` <span class="badge info">Subject builder</span>` : ""}</td>
              <td class="num">${r.act.length}</td>
              <td class="num muted">${r.hid || "–"}</td>
              <td class="small muted">${esc(r.types.join(", ") || (r.can ? r.can.defaultType : "—"))}</td>
              <td class="small">${r.givers ? `<span class="badge warn" title="${esc(r.givers.join(", "))}">Restricted (${r.givers.length})</span>` : r.advCount && r.advCount === r.act.length ? `<span class="badge">Advisors only</span>` : `<span class="muted">All teachers</span>`}</td>
              <td class="nowrap">
                <button type="button" class="btn small" data-hc-filter="${esc(r.catName)}" style="padding:1px 7px">Filter</button>
                ${r.missingCan.length ? `<button type="button" class="btn small primary" data-hc-sync="${esc(r.can.key)}" style="padding:1px 7px;margin-left:4px">+ Sync (${r.missingCan.length})</button>` : ""}
                ${r.nonStdActive.length ? `<button type="button" class="btn small" data-hc-hide="${esc(r.can.key)}" style="padding:1px 7px;margin-left:4px" title="Hide non-standard items in this category (never deletes student awards)">Hide extra (${r.nonStdActive.length})</button>` : ""}
              </td>
            </tr>`).join("")}</tbody>
          </table></div>
        </div>
      </details>`;
    const catAccessText = Object.entries(P().awardCategoryGivers || {}).map(([k, arr]) => `${k} = ${(arr || []).join(", ")}`).join("\n");
    const accessBoxHtml = `
      <details id="mcAccessBox" style="margin:0 0 10px; padding:10px 12px; border:1px solid var(--border); border-radius:8px; background:var(--surface-2)" ${prevOpen.mcAccessBox ? "open" : ""}>
        <summary style="cursor:pointer; font-weight:600">
          Category access — who can give restricted categories <span class="small muted">(${Object.keys(P().awardCategoryGivers || {}).length} restricted)</span>
        </summary>
        <div style="margin-top:8px">
          <p class="small muted" style="margin:0 0 6px">Categories not listed here are open to all teachers. One per line as <code>Category Name = email1, email2</code> (for example: <code>PTL Awards = asumeg-ang@zhongshischool.org, randy@zhongshischool.org</code>).</p>
          <textarea id="mcCatAccess" rows="3" style="width:100%">${esc(catAccessText)}</textarea>
          <div class="row" style="gap:8px;margin-top:8px;align-items:center">
            <button type="button" class="btn small primary" id="mcSaveCatAccess">Save category access</button>
            <span class="small muted">Saves to SharePoint Settings immediately.</span>
          </div>
        </div>
      </details>`;

    $("#mgAwards").innerHTML = `
      ${catDatalist}
      ${healthBoxHtml}
      ${accessBoxHtml}
      <div class="row" style="gap:8px; align-items:center; justify-content:space-between; margin:0 0 8px; flex-wrap:wrap">
        <span class="small muted">Showing <b>${list.length}</b> of ${allNow.length} awards · edit inline (saves automatically).</span>
        <div class="row" style="gap:6px; align-items:center; flex-wrap:wrap">
          ${missingYl.length ? `<button type="button" class="btn small primary" id="mcSyncYl" title="Add all ${missingYl.length} Young Leaders awards (Certificate of Recognition) to the SharePoint Award Catalogue">+ Sync Young Leaders (${missingYl.length}) to SharePoint</button>` : ""}
          <button type="button" class="btn small" id="mcCopyGuide" title="Copy live Service Points & Advisor-only award list for teachers">Copy teacher &amp; advisor list</button>
          ${list.length ? `
          ${springOnlyShown.length ? `<button type="button" class="btn small" id="bulkSpringToBoth" title="Change every shown Spring-only award to All year (Fall & Spring)">Include Fall for ${springOnlyShown.length} Spring-only</button>` : ""}
          <select id="bulkSeasonVal" style="width:auto;min-width:155px">
            <option value="Both">All year (Fall &amp; Spring)</option>
            <option value="Fall">Fall only</option>
            <option value="Spring">Spring only</option>
          </select>
          <button type="button" class="btn small" id="bulkSeasonApply">Set ${list.length} shown</button>
          ` : ""}
        </div>
      </div>
      <div class="table-wrap" style="max-height:420px;overflow:auto"><table><thead><tr><th>Award (editable)</th><th>Category (editable)</th><th>Certificate type</th><th>Season</th><th>Department</th><th class="center">Advisors only</th><th class="center">Shown</th><th></th></tr></thead><tbody>
        ${list.map((c) => `<tr>
          <td><input type="text" data-title="${c.id}" value="${esc(c.f.Title || "")}" style="min-width:170px"></td>
          <td><input type="text" list="mcCatList" data-cat="${c.id}" value="${esc(c.f.Category || "")}" style="min-width:135px"></td>
          <td><select data-ctype="${c.id}" style="min-width:155px">${p.certificateTypes.map((t) => `<option ${c.f.CertificateType === t ? "selected" : ""}>${esc(t)}</option>`).join("")}</select></td>
          <td><select data-season="${c.id}" style="width:105px">${[["Both", "All year"], ["Fall", "Fall"], ["Spring", "Spring"]].map(([val, lbl]) => `<option value="${val}" ${(c.f.Season || "Both") === val ? "selected" : ""}>${lbl}</option>`).join("")}</select></td>
          <td><select data-dept="${c.id}" style="width:105px">${CERT_DEPTS.map((d) => `<option ${(c.f.Dept || "School") === d ? "selected" : ""}>${d}</option>`).join("")}</select></td>
          <td class="center"><input type="checkbox" data-advonly="${c.id}" ${advisorOnly(c) ? "checked" : ""}></td>
          <td class="center"><input type="checkbox" data-active="${c.id}" ${c.f.Active !== false ? "checked" : ""}></td>
          <td><button type="button" class="btn small danger" data-cat-del="${c.id}" title="Remove from Award Catalogue">Remove</button></td></tr>`).join("")
          || `<tr><td colspan="8" class="muted">Nothing matches.</td></tr>`}
      </tbody></table></div>
      <div class="grid" style="align-items:end">
        <label><span>Category (pick or type a new one)</span><input id="naCat" list="mcCatList" value="${esc(S.mcCat || "")}"></label>
        <label><span>New award name</span><input id="naName" maxlength="160" placeholder="e.g. English Ambassador"></label>
        <label><span>Certificate type</span><select id="naType">${p.certificateTypes.map((t) => `<option ${S.naLastType === t ? "selected" : ""}>${esc(t)}</option>`).join("")}</select></label>
        <label><span>Season</span><select id="naSeason">${[["Both", "All year (Fall & Spring)"], ["Fall", "Fall"], ["Spring", "Spring"]].map(([val, lbl]) => `<option value="${val}" ${(S.naLastSeason || "Both") === val ? "selected" : ""}>${lbl}</option>`).join("")}</select></label>
        <div><button class="btn" id="naAdd">Add award</button></div>
      </div>`;
    const patch = async (id, fields, undo) => {
      try { await graph("PATCH", `${itemsUrl(L.catalogue)}/${id}/fields`, fields); Object.assign(allNow.find((c) => c.id === id).f, fields); S.catalogue = teacherCatalogue(); flash("ok", "Saved."); }
      catch (e) { undo(); flash("error", e.message); }
    };
    const syncCanonicalGroup = async (key, btn) => {
      const grp = CANONICAL_AWARD_GROUPS.find((g) => g.key === key);
      if (!grp) return;
      const missing = grp.items.filter((it) => !allNow.some((c) => grp.match(c.f.Category) && lc(c.f.Title) === lc(it.title)));
      if (!missing.length) return flash("ok", `All ${grp.category} awards are already in SharePoint.`);
      if (btn) { btn.disabled = true; btn.textContent = "Syncing…"; }
      try {
        const targetCat = allNow.map((c) => c.f.Category).find((x) => grp.match(x)) || grp.category;
        let order = Math.max(0, ...allNow.map((c) => c.f.SortOrder || 0));
        const res = await batch(missing.map((it) => ({
          method: "POST",
          url: itemsUrl(L.catalogue),
          body: { fields: {
            Title: it.title,
            Category: targetCat,
            CertificateType: it.type || grp.defaultType || "Certificate of Recognition",
            Season: it.season || "Both",
            Criteria: it.criteria || "",
            Active: true,
            SortOrder: ++order,
          } },
        })));
        const bad = batchFailures(res);
        res.forEach((r) => { if (r && r.status < 300 && r.body) S.catalogueAll.push(norm(r.body)); });
        S.catalogue = teacherCatalogue();
        S.mcCat = targetCat;
        drawAwards();
        flash(bad.length ? "warn" : "ok", `Added ${missing.length - bad.length} "${targetCat}" award(s) to SharePoint${bad.length ? ` (${bad.length} failed)` : ""}.`);
      } catch (e) {
        flash("error", e.message || `Couldn't sync ${grp.category}.`);
        drawAwards();
      }
    };
    const formatCatSummary = (rowsToDump) => {
      const lines = [`WZFS Live Award Catalogue Summary (${P().semester} ${P().academicYear})`, ""];
      for (const r of rowsToDump) {
        const allInCat = allNow.filter((c) => c.f.Category === r.catName).sort((a, b) => (a.f.Title || "").localeCompare(b.f.Title || ""));
        lines.push(`=== ${r.catName} (${r.act.length} active, ${r.hid} hidden${r.givers ? `, restricted: ${r.givers.join(", ")}` : ""}) ===`);
        for (const c of allInCat) {
          lines.push(`  [${c.f.Active === false ? "HIDDEN" : "ACTIVE"}] ${c.f.Title} | ${c.f.CertificateType || "—"} | ${seasonLabel(c.f.Season)}${advisorOnly(c) ? " | Advisors only" : ""}`);
        }
        lines.push("");
      }
      return lines.join("\n");
    };
    const copyFullBtn = $("#mcCopyFullCat");
    if (copyFullBtn) copyFullBtn.onclick = async () => {
      try { await navigator.clipboard.writeText(formatCatSummary(healthRows)); $("#mcHealthMsg").textContent = "Copied full catalogue summary to clipboard ✓"; }
      catch (_) { flash("warn", "Could not access clipboard."); }
    };
    const copySpBtn = $("#mcCopySportsCat");
    if (copySpBtn) copySpBtn.onclick = async () => {
      try { await navigator.clipboard.writeText(formatCatSummary(sportsCats)); $("#mcHealthMsg").textContent = "Copied PE / Sports items to clipboard ✓"; }
      catch (_) { flash("warn", "Could not access clipboard."); }
    };
    $$("[data-hc-filter]").forEach((b) => (b.onclick = () => { S.mcCat = b.dataset.hcFilter; drawAwards(); }));
    $$("[data-hc-sync]").forEach((b) => (b.onclick = () => syncCanonicalGroup(b.dataset.hcSync, b)));
    $$("[data-hc-hide]").forEach((b) => (b.onclick = async () => {
      const grp = CANONICAL_AWARD_GROUPS.find((g) => g.key === b.dataset.hcHide);
      if (!grp) return;
      const extras = allNow.filter((c) => c.f.Active !== false && grp.match(c.f.Category) && !grp.items.some((it) => lc(it.title) === lc(c.f.Title)));
      if (!extras.length || !confirm(`Hide ${extras.length} non-standard item(s) in "${grp.category}"?\n\nExisting awards already given to students are never affected.`)) return;
      b.disabled = true; b.textContent = "Hiding…";
      try {
        const res = await batch(extras.map((c) => ({ method: "PATCH", url: `${itemsUrl(L.catalogue)}/${c.id}/fields`, body: { Active: false } })));
        const bad = batchFailures(res);
        extras.forEach((c) => (c.f.Active = false));
        S.catalogue = teacherCatalogue();
        drawAwards();
        flash(bad.length ? "warn" : "ok", `Hidden ${extras.length - bad.length} extra item(s) in "${grp.category}".`);
      } catch (e) { flash("error", e.message); drawAwards(); }
    }));
    const saveAccBtn = $("#mcSaveCatAccess");
    if (saveAccBtn) saveAccBtn.onclick = async () => {
      const nextGivers = {};
      for (const line of ($("#mcCatAccess").value || "").split("\n")) {
        const idx = line.indexOf("=");
        if (idx === -1) continue;
        const catName = line.slice(0, idx).trim();
        const emails = emailsOf(line.slice(idx + 1));
        if (catName && emails.length) nextGivers[catName] = emails;
      }
      saveAccBtn.disabled = true; saveAccBtn.textContent = "Saving…";
      try {
        const json = { ...collectSettingsJson(), awardCategoryGivers: nextGivers };
        await writeSettingsJson(json);
        render();
        flash("ok", `Saved category access rules (${Object.keys(nextGivers).length} restricted).`);
      } catch (e) {
        flash("error", e.message || "Couldn't save category access.");
        saveAccBtn.disabled = false; saveAccBtn.textContent = "Save category access";
      }
    };
    const addStandardRole = async (title, criteria) => {
      const it = await graph("POST", itemsUrl(L.catalogue), { fields: {
        Title: title,
        Category: defaultServiceCat,
        CertificateType: "Service Points",
        Season: "Both",
        Criteria: criteria || "",
        Active: true,
        SortOrder: Math.max(0, ...allNow.map((c) => c.f.SortOrder || 0)) + 1,
      } });
      S.catalogueAll.push(norm(it));
      S.catalogue = teacherCatalogue();
      S.mcCat = defaultServiceCat;
    };
    const removeCatalogueItem = async (id) => {
      const item = allNow.find((c) => c.id === id);
      if (!item) return;
      const used = aud.usedCount(item);
      if (!confirm(`Remove "${item.f.Title}" (${item.f.Category || "No category"}) from the Award Catalogue?${used ? `\n\nNote: ${used} student award(s) already given this semester will stay safe on report cards.` : ""}`)) return;
      try {
        await graph("DELETE", `${itemsUrl(L.catalogue)}/${id}`);
        S.catalogueAll = allNow.filter((c) => c.id !== id);
        S.catalogue = teacherCatalogue();
        flash("ok", `Removed "${item.f.Title}" from the Award Catalogue.`);
        drawAwards();
      } catch (e) { flash("error", e.message); }
    };
    $$("[data-cat-del]").forEach((b) => (b.onclick = () => removeCatalogueItem(b.dataset.catDel)));
    const syncYlBtn = $("#mcSyncYl");
    if (syncYlBtn) syncYlBtn.onclick = () => syncCanonicalGroup("young_leaders", syncYlBtn);
    const copyGuideBtn = $("#mcCopyGuide");
    if (copyGuideBtn) copyGuideBtn.onclick = async () => {
      const act = allNow.filter((c) => c.f.Active !== false);
      const svc = act.filter((c) => c.f.CertificateType === "Service Points").sort((a, b) => (a.f.Category || "").localeCompare(b.f.Category || "") || (a.f.Title || "").localeCompare(b.f.Title || ""));
      const adv = act.filter((c) => advisorOnly(c)).sort((a, b) => (a.f.Category || "").localeCompare(b.f.Category || "") || (a.f.Title || "").localeCompare(b.f.Title || ""));
      const lines = [
        `WZFS Reporting Portal — Service Points & Advisor Awards Guide (${P().semester} ${P().academicYear})`,
        "",
        `1. SERVICE POINTS (${svc.length} roles — go in the Service section of the Report Card, NOT printed as certificates):`,
        ...svc.map((c) => `• ${c.f.Title} (${c.f.Category || "Service Points"} · ${seasonLabel(c.f.Season)})${c.f.Criteria ? ` — ${c.f.Criteria}` : ""}`),
        "",
        `2. ADVISOR-ONLY AWARDS (${adv.length} items — entered by Class Advisor / Co-Advisor):`,
        ...adv.map((c) => `• ${c.f.Title} (${c.f.Category || "General"} · ${seasonLabel(c.f.Season)})${c.f.Criteria ? ` — ${c.f.Criteria}` : ""}`),
        "",
        "3. GREEN CARD PRINTING HANDOFF:",
        "• Class Advisors update Green Card Awards (Bronze 25 / Silver 50 / Gold 75 / Platinum 150) in the Awards tab, then notify Peter Gao (pgao@zhongshischool.org) so he can print them.",
      ];
      try {
        await navigator.clipboard.writeText(lines.join("\n"));
        flash("ok", `Copied live staff guide (${svc.length} Service Points + ${adv.length} Advisor-only awards).`);
      } catch (_) {
        flash("warn", "Could not access clipboard — please allow clipboard permissions.");
      }
    };
    if (delCatBtn) delCatBtn.onclick = async () => {
      const catName = S.mcCat;
      const items = allNow.filter((c) => c.f.Category === catName);
      if (!catName || !items.length) return;
      if (!confirm(`Remove the entire category "${catName}" (${items.length} award${items.length === 1 ? "" : "s"}) from the Award Catalogue?\n\nAlready-given student awards in the Awards list are NOT deleted.`)) return;
      delCatBtn.disabled = true;
      try {
        const res = await batch(items.map((c) => ({ method: "DELETE", url: `${itemsUrl(L.catalogue)}/${c.id}` })));
        const bad = batchFailures(res);
        const removedIds = new Set(items.filter((_, i) => res[i] && res[i].status < 300).map((c) => c.id));
        S.catalogueAll = allNow.filter((c) => !removedIds.has(c.id));
        S.catalogue = teacherCatalogue();
        if (!bad.length) S.mcCat = "";
        flash(bad.length ? "warn" : "ok", `Removed ${removedIds.size} award(s) in "${catName}"${bad.length ? ` (${bad.length} failed)` : ""}.`);
        drawAwards();
      } catch (e) { flash("error", e.message); delCatBtn.disabled = false; }
    };
    const addTaBtn = $("#addGeneralTA");
    if (addTaBtn) addTaBtn.onclick = async () => {
      addTaBtn.disabled = true;
      try {
        await addStandardRole("Teacher Assistant", "Helping any subject teacher (Art, Chinese, ICT, Library, Science, etc.) with regular tasks. Pick your subject when giving points.");
        flash("ok", `Added "Teacher Assistant" under ${defaultServiceCat}. Teachers now go to Awards → ${defaultServiceCat} → Teacher Assistant (choose subject).`);
        drawAwards();
      } catch (e) { flash("error", e.message); addTaBtn.disabled = false; }
    };
    $$("[data-std-add]").forEach((b) => (b.onclick = async () => {
      b.disabled = true;
      try {
        await addStandardRole(b.dataset.stdAdd, b.dataset.stdCrit);
        flash("ok", `Added "${b.dataset.stdAdd}" under ${defaultServiceCat}.`);
        drawAwards();
      } catch (e) { flash("error", e.message); b.disabled = false; }
    }));
    $$("[data-fix-ext]").forEach((b) => (b.onclick = async () => {
      b.disabled = true;
      await patch(b.dataset.fixExt, { CertificateType: "External Award" }, () => { b.disabled = false; });
      drawAwards();
    }));
    $$("[data-svc-move]").forEach((b) => (b.onclick = async () => {
      b.disabled = true;
      await patch(b.dataset.svcMove, { Category: defaultServiceCat, CertificateType: "Service Points" }, () => { b.disabled = false; });
      drawAwards();
    }));
    $$("[data-svc-std]").forEach((b) => (b.onclick = async () => {
      b.disabled = true;
      await patch(b.dataset.svcStd, { Title: b.dataset.svcName }, () => { b.disabled = false; });
      drawAwards();
    }));
    $$("[data-aud-hide]").forEach((b) => (b.onclick = async () => {
      b.disabled = true;
      await patch(b.dataset.audHide, { Active: false }, () => { b.disabled = false; });
      drawAwards();
    }));
    $$("[data-aud-show]").forEach((b) => (b.onclick = async () => {
      b.disabled = true;
      await patch(b.dataset.audShow, { Active: true }, () => { b.disabled = false; });
      drawAwards();
    }));
    const closeAllBtn = $("#closeAudAll");
    if (closeAllBtn) closeAllBtn.onclick = () => {
      const box = $("#audBox");
      if (box) { box.querySelectorAll("details").forEach((d) => (d.open = false)); box.open = false; }
    };
    const copyBtn = $("#copyAud");
    if (copyBtn) copyBtn.onclick = async () => {
      const fmt = (c) => `${c.f.Title} [${c.f.Category || "No category"} | ${c.f.CertificateType || "—"} | ${seasonLabel(c.f.Season)}${aud.usedCount(c) ? ` | given ${aud.usedCount(c)}x` : ""}]`;
      const lines = [
        `WZFS Award Catalogue Audit (${aud.activeCount} active awards)`,
        "",
        `EXACT DUPLICATES (${aud.exact.length}):`,
        ...(aud.exact.length ? aud.exact.map((g, i) => `  ${i + 1}. ${g.map(fmt).join("  <==>  ")}`) : ["  None"]),
        "",
        `SIMILAR / REPEATING PAIRS (${aud.similar.length}):`,
        ...(aud.similar.length ? aud.similar.map((p, i) => `  ${i + 1}. (${p.reason}) ${fmt(p.a)}  <==>  ${fmt(p.b)}`) : ["  None"]),
        "",
        `SERVICE POINTS & ASSISTANT ITEMS (${aud.serviceList.length}):`,
        ...(aud.serviceList.length ? aud.serviceList.map((c) => `  - ${fmt(c)}`) : ["  None"]),
      ].join("\n");
      try { await navigator.clipboard.writeText(lines); $("#copyAudMsg").textContent = "Copied to clipboard ✓"; }
      catch (_) { $("#copyAudMsg").textContent = "Couldn't copy automatically — try selecting the text above."; }
    };
    $$("[data-title]").forEach((inp) => {
      const id = inp.dataset.title;
      let was = inp.value;
      inp.onchange = async () => {
        const next = inp.value.replace(/\s+/g, " ").trim();
        if (!next) { inp.value = was; return; }
        if (next === was) return;
        await patch(id, { Title: next }, () => { inp.value = was; });
        was = next;
        drawAwards();
      };
    });
    $$("[data-cat]").forEach((inp) => {
      const id = inp.dataset.cat;
      let was = inp.value;
      inp.onchange = async () => {
        const next = inp.value.replace(/\s+/g, " ").trim();
        if (!next) { inp.value = was; return; }
        if (next === was) return;
        await patch(id, { Category: next }, () => { inp.value = was; });
        was = next;
        drawAwards();
      };
    });
    $$("[data-ctype]").forEach((s) => { const was = s.value; s.onchange = async () => { await patch(s.dataset.ctype, { CertificateType: s.value }, () => (s.value = was)); drawAwards(); }; });
    $$("[data-active]").forEach((c) => (c.onchange = async () => { await patch(c.dataset.active, { Active: c.checked }, () => (c.checked = !c.checked)); drawAwards(); }));
    $$("[data-advonly]").forEach((c) => (c.onchange = () => patch(c.dataset.advonly, { GivenBy: c.checked ? "Advisors" : "" }, () => (c.checked = !c.checked))));
    const applyBulkSeason = async (targets, targetSeason, btnEl) => {
      const toChange = targets.filter((c) => (c.f.Season || "Both") !== targetSeason);
      if (!toChange.length) return flash("ok", `All ${targets.length} shown award(s) are already set to ${seasonLabel(targetSeason)}.`);
      if (!confirm(`Set Season to "${seasonLabel(targetSeason)}" for ${toChange.length} award(s) in SharePoint?`)) return;
      if (btnEl) btnEl.disabled = true;
      try {
        const res = await batch(toChange.map((c) => ({ method: "PATCH", url: `${itemsUrl(L.catalogue)}/${c.id}/fields`, body: { Season: targetSeason } })));
        const bad = batchFailures(res);
        toChange.forEach((c, i) => { if (res[i] && res[i].status < 300) c.f.Season = targetSeason; });
        S.catalogue = teacherCatalogue();
        flash(bad.length ? "warn" : "ok", `Updated Season to ${seasonLabel(targetSeason)} for ${toChange.length - bad.length} award(s)${bad.length ? ` (${bad.length} failed)` : ""}.`);
        drawAwards();
      } catch (e) {
        flash("error", e.message || "Couldn't update seasons.");
        if (btnEl) btnEl.disabled = false;
      }
    };
    const bulkBtn = $("#bulkSeasonApply");
    if (bulkBtn) bulkBtn.onclick = () => applyBulkSeason(list, $("#bulkSeasonVal").value, bulkBtn);
    const bulkSprBtn = $("#bulkSpringToBoth");
    if (bulkSprBtn) bulkSprBtn.onclick = () => applyBulkSeason(springOnlyShown, "Both", bulkSprBtn);

    $$("[data-season]").forEach((s) => { const was = s.value; s.onchange = () => patch(s.dataset.season, { Season: s.value }, () => (s.value = was)); });
    $$("[data-dept]").forEach((s) => { const was = s.value; s.onchange = () => patch(s.dataset.dept, { Dept: s.value }, () => (s.value = was)); });
    $("#naAdd").onclick = async () => {
      const cat = $("#naCat").value.replace(/\s+/g, " ").trim(), name = $("#naName").value.replace(/\s+/g, " ").trim();
      const cType = $("#naType").value, cSeason = $("#naSeason").value;
      if (!cat || !name) return flash("warn", "Give the award a category and a name.");
      if (allNow.some((c) => lc(c.f.Category) === lc(cat) && lc(c.f.Title) === lc(name))) return flash("warn", `"${name}" is already in ${cat}. Tick "Shown" if it's hidden.`);
      try {
        const it = await graph("POST", itemsUrl(L.catalogue), { fields: { Title: name, Category: cat, CertificateType: cType, Season: cSeason, Active: true,
          SortOrder: Math.max(0, ...allNow.map((c) => c.f.SortOrder || 0)) + 1 } });
        S.catalogueAll.push(norm(it)); S.catalogue = teacherCatalogue();
        S.mcCat = cat; S.naLastType = cType; S.naLastSeason = cSeason;
        drawAwards(); flash("ok", `Added "${name}" (${seasonLabel(cSeason)}).`);
      } catch (e) { flash("error", e.message); }
    };
  };
  $("#mcCat").onchange = (e) => { S.mcCat = e.target.value; drawAwards(); };
  $("#mcFind").oninput = drawAwards;
  drawAwards();
}
const claims = (email) => `i:0#.f|membership|${email}`;
async function applyPermissions(specs, staffEmails, out) {
  const roles = (await sp("GET", "web/roledefinitions?$select=Id,RoleTypeKind")).value;
  const role = (kind) => roles.find((r) => r.RoleTypeKind === kind).Id; // 2 Reader, 3 Contributor, 4 Web Designer, 5 Full Control
  const owners = await sp("GET", "web/associatedownergroup?$select=Id,Title");
  const members = await sp("GET", "web/associatedmembergroup?$select=Id").catch(() => null);
  const visitors = await sp("GET", "web/associatedvisitorgroup?$select=Id").catch(() => null);
  let group = await sp("GET", `web/sitegroups/getbyname('${encodeURIComponent(C.staffGroup)}')?$select=Id`).catch(() => null);
  if (!group) { group = await sp("POST", "web/sitegroups", { __metadata: { type: "SP.Group" }, Title: C.staffGroup, Description: "Teachers who enter marks and awards in WZFS Reporting" }); out(`Created group ${C.staffGroup}.`); }
  // Admin team + Principal: Design on marks, comments and awards (read every grade; the Principal can also correct).
  const reportTeam = [...new Set([...(P().reportTeam || []), ...P().admins, ...(P().principals || [])].map(lc))];
  const transcriptTeam = [...new Set((P().transcriptTeam || []).map(lc))].filter((e) => !reportTeam.includes(e));
  const heads = Object.entries(P().divisionHeads || {}).map(([e, gs]) => [lc(e), gs]);
  const librarians = (P().librarians || []).map(lc);
  const deptHeads = Object.entries(P().departmentHeads || {}).map(([e, d]) => [lc(e), d.grades || []]);
  const certReps = Object.keys(P().certificateReps || {}).map(lc);
  const awardsOnly = (P().awardsOnly || []).map(lc);
  const everyone = [...new Set([...staffEmails, ...awardsOnly, ...P().grades.flatMap(advisorEmails), ...reportTeam, ...transcriptTeam, ...heads.map(([e]) => e), ...deptHeads.map(([e]) => e), ...librarians, ...certReps])];
  const wantSet = new Set(everyone);
  const userIds = {};
  const userId = async (e) => (userIds[e] = userIds[e] || (await sp("POST", "web/ensureuser", { logonName: claims(e) })).Id);
  const existingUsers = (await sp("GET", `web/sitegroups(${group.Id})/users?$select=Id,Email,LoginName`).catch(() => ({ value: [] }))).value || [];
  const emailOfUser = (u) => lc(u.Email || String(u.LoginName || "").split("|").pop());
  const existingSet = new Set(existingUsers.map(emailOfUser).filter(Boolean));
  let added = 0, removed = [];
  for (const e of everyone) {
    if (existingSet.has(e)) continue;
    try { await sp("POST", `web/sitegroups(${group.Id})/users`, { __metadata: { type: "SP.User" }, LoginName: claims(e) }); added++; }
    catch (err) { out(`  ! Could not add ${e}: ${err.message}`); }
  }
  // Remove departed staff who were deleted from the lists (never remove admins or the current admin).
  const protectedSet = new Set([...P().admins.map(lc), S.realMe]);
  for (const u of existingUsers) {
    const em = emailOfUser(u);
    if (!em || wantSet.has(em) || protectedSet.has(em)) continue;
    try { await sp("POST", `web/sitegroups(${group.Id})/users/removebyid(${u.Id})`); removed.push(em); }
    catch (err) { out(`  ! Could not remove ${em}: ${err.message}`); }
  }
  out(`${everyone.length} people in ${C.staffGroup} (${added} added${removed.length ? `, ${removed.length} removed: ${removed.join(", ")}` : ""}).`);
  for (const s of specs) {
    const id = S.lists[s.name].id, base = `web/lists(guid'${id}')`;
    await sp("POST", `${base}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
    for (const g of [members, visitors]) if (g) await sp("POST", `${base}/roleassignments/getbyprincipalid(${g.Id})`, null, { "X-HTTP-Method": "DELETE" }).catch(() => {});
    await sp("POST", `${base}/roleassignments/addroleassignment(principalid=${owners.Id},roledefid=${role(5)})`);
    if (s.kind !== "private") await sp("POST", `${base}/roleassignments/addroleassignment(principalid=${group.Id},roledefid=${role(s.kind === "read" ? 2 : 3)})`);
    const props = { __metadata: { type: "SP.List" }, EnableVersioning: true };
    // Item-level privacy: you read and edit only your own rows. Awards are readable by all staff (so a duplicate
    // award is caught whoever gave the first one) but still editable only by whoever gave them.
    if (s.kind !== "read") Object.assign(props, { ReadSecurity: s.name === L.awards ? 1 : 2, WriteSecurity: 2 });
    await sp("POST", base, props, { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" });
    let extra = "";
    const design = async (emails) => { for (const e of emails) await sp("POST", `${base}/roleassignments/addroleassignment(principalid=${await userId(e)},roledefid=${role(4)})`); };
    if (s.kind === "marks") {
      const advs = advisorEmails(s.grade);
      await design(advs);
      extra = advs.length ? ` · advisors ${advs.join(", ")}: Design` : " · no advisor email set";
      const hs = heads.filter(([, gs]) => gs.includes(s.grade)).map(([e]) => e);
      if (hs.length) { await design(hs); extra += ` · division head ${hs.join(", ")}: Design`; }
      const dh = deptHeads.filter(([, gs]) => gs.includes(s.grade)).map(([e]) => e);
      if (dh.length) { await design(dh); extra += ` · department heads ${dh.join(", ")}: Design (the app shows them only their subject, read only)`; }
      if (transcriptTeam.length) { await design(transcriptTeam); extra += ` · Transcripts team (${transcriptTeam.length}): Design`; }
    }
    if (s.name === L.settings) {   // the go-ahead (Principal, division heads) is saved here
      const approvers = [...new Set([...(P().principals || []), ...heads.map(([e]) => e)].map(lc))];
      for (const e of approvers) await sp("POST", `${base}/roleassignments/addroleassignment(principalid=${await userId(e)},roledefid=${role(3)})`);
      if (approvers.length) extra += ` · Principal and division heads (${approvers.length}): Contribute (go-ahead)`;
    }
    if (s.name === L.awards) {   // Section Heads, Class Advisors, HoDs, Certificate Reps verify awards; Librarian marks printed
      const allAdvisors = P().grades.flatMap(advisorEmails);
      const more = [...new Set([...heads.map(([e]) => e), ...deptHeads.map(([e]) => e), ...allAdvisors, ...librarians, ...certReps])].filter((e) => !reportTeam.includes(e));
      await design(more); if (more.length) extra += ` · Section heads, advisors, HoDs & librarian (${more.length}): Design`;
    }
    if (s.name === L.students || s.name === L.photos) {   // Admin team (Glen, Keating, Ryan, Peter, Andy) manages roster & photos
      for (const e of reportTeam) await sp("POST", `${base}/roleassignments/addroleassignment(principalid=${await userId(e)},roledefid=${role(3)})`);
      if (reportTeam.length) extra += ` · Admin team (${reportTeam.length}): Contribute (roster & photos)`;
    }
    if (s.kind !== "read") {   // Admin team reads every grade's marks, comments and awards to make report cards
      await design(reportTeam); extra += ` · Admin team (${reportTeam.length}): Design`;
      if (s.kind === "private" && transcriptTeam.length) { await design(transcriptTeam); extra += ` · Transcripts team (${transcriptTeam.length}): Design`; }
      if (s.name === L.comments && heads.length) { await design(heads.map(([e]) => e)); extra += " · division heads: Design"; }
    }
    out(`✓ ${s.name}: Owners Full Control · ${s.kind === "private" ? "no staff access" : `${C.staffGroup} ${s.kind === "read" ? "Read" : "Contribute, item-level"}`}${extra}`);
  }
}

// ── PDE: Academic Purpose-Driven Education (work in progress) ─
// PDE is finalised. The tab shows the agreed flow as a map, then the live sections.
function viewPde(main) {
  const showAnalytics = isLeader() || headGrades().length > 0 || Boolean(deptCfg()) || viewGrades().length > 0;
  const showGoalBank = isAdmin() || Boolean(deptCfg()) || isLeader() || headGrades().length > 0;
  const secs = [
    ...(showAnalytics ? [["analytics", "Analytics"]] : []),
    ["goals", "Bobae goals (live)"],
    ...(showGoalBank ? [["goalbank", "Goal Bank"]] : []),
    ["cards", "Behaviour cards"],
    ["map", "How PDE works"],
  ];
  const defaultSec = (isLeader() || headGrades().length > 0 || Boolean(deptCfg())) ? "analytics" : "map";
  const sec = secs.some(([k]) => k === S.pdeSec) ? S.pdeSec : defaultSec;
  main.innerHTML = `
    <div class="row" style="gap:6px;margin-bottom:14px">${secs.map(([k, n]) => `<button class="btn small ${k === sec ? "primary" : ""}" data-pde="${k}">${n}</button>`).join("")}</div>
    ${sec === "analytics" ? `<div id="pdeAnalytics"></div>`
      : sec === "map" ? `<div id="pdeFlow"></div>`
      : sec === "goals" ? `<div id="pdeGoals"></div>`
      : sec === "goalbank" ? `<div id="pdeGoalBank"></div>`
      : `<div id="pdeCards"></div>`}`;
  $$("[data-pde]", main).forEach((b) => (b.onclick = (e) => { e.preventDefault(); S.pdeSec = b.dataset.pde; render(); window.scrollTo(0, 0); }));
  if (sec === "analytics" && typeof mountPdeAnalytics === "function") mountPdeAnalytics($("#pdeAnalytics"), { context: "pde" });
  if (sec === "map") mountPdeFlowGuide($("#pdeFlow"), showAnalytics);
  if (sec === "goals") viewPdeGoals($("#pdeGoals"));
  if (sec === "goalbank" && typeof viewPdeGoalBank === "function") viewPdeGoalBank($("#pdeGoalBank"));
  if (sec === "cards") viewPdeCards($("#pdeCards"));
}

function mountPdeFlowGuide(box, showAnalytics) {
  if (!box) return;
  const myTabs = new Map(tabsFor());
  const steps = [
    {
      id: "p1", color: "fc-teal", title: "1. Set SMART goals",
      text: "Bobaes in G6–12 & ZSA pick syllabus-aligned goals from their Subject Goal Bank (AO1–AO3 for Cambridge Science) with an EAL-friendly SMART coach and monthly check-ins; advisors enter goals for G1–5.",
      note: "Live now",
      pdeSec: "goals", btnLabel: "Open Bobae goals →",
    },
    {
      id: "p2", color: "fc-blue", title: "2. Teacher reviews & supports",
      text: "Subject teachers and HODs review each SMART goal and action plan, set a progress status (Approved, On track, Needs revision, Goal met, Exceeded), and add support feedback.",
      pdeSec: "goals", btnLabel: "Open Bobae goals →",
    },
    {
      id: "p3", color: "fc-navy", title: "3. Track progress & cards",
      text: "Scores are compared against targets across grades, while teachers log green and yellow behaviour cards and advisors follow up with bobaes off track.",
      pdeSec: showAnalytics ? "analytics" : "cards",
      btnLabel: showAnalytics ? "Open PDE Analytics →" : "Open Behaviour cards →",
    },
    {
      id: "p4", color: "fc-green", title: "4. PDE & behaviour awards",
      text: "Goal Master, Excellence and Resilience (with live eligibility hints), plus Green Card, English Token and Excellent Behaviour awards flow straight into Awards and report cards.",
      tab: "awards", btnLabel: "Open Awards →",
    },
  ];
  const goodToKnow = [
    ["SMART Goals & Cambridge AOs", "Science subjects pre-load Cambridge IGCSE (0610/0620/0625) and AS/A-Level (9700/9701/9702) AO1–AO3 objectives on a monthly rotation. HODs can paste or edit Goal Banks per grade and subject in PDE → Goal Bank."],
    ["Own secure SharePoint site", "PDE lives on its own private site — each bobae sees only their own goals and their own behaviour cards."],
    ["Yellow & green cards", "Teachers record green and yellow cards visually; advisors enter Final semester totals and confirm eligible Green Card (Bronze 25, Silver 50, Gold 75, Platinum 150), English Token, and Excellent Behaviour awards."],
    ["One semester at a time", "Targets, monthly goal history and behaviour-card counts reset cleanly at the start of each semester."],
  ];
  const jumpHtml = (st) => {
    if (st.pdeSec) return `<button type="button" class="flow-go" data-go-pde="${esc(st.pdeSec)}">${esc(st.btnLabel)}</button>`;
    if (st.tab && myTabs.has(st.tab)) return `<button type="button" class="flow-go" data-go-tab="${esc(st.tab)}">${esc(st.btnLabel)}</button>`;
    return "";
  };
  box.innerHTML = `
    <section class="flow-box" aria-label="How PDE works">
      <div class="flow-head">
        <div>
          <h2 class="flow-title">How PDE works</h2>
          <p class="flow-sub">Purpose-Driven Education — from a goal on day 1 to the report card</p>
        </div>
        <div class="flow-controls">
          <span class="badge info">${esc(termLabel())}</span>
        </div>
      </div>
      <div class="flow-steps cols-4">
        ${steps.map((st) => `
          <div class="flow-step-wrap">
            <div class="flow-card ${st.color} ${S.pdeFlowStep === st.id ? "active" : ""}" data-pstep="${st.id}" tabindex="0" role="button" aria-pressed="${S.pdeFlowStep === st.id}">
              <h3>${esc(st.title)}</h3>
              <p>${esc(st.text)}</p>
              ${st.note ? `<div class="flow-card-note">${esc(st.note)}</div>` : ""}
              ${jumpHtml(st)}
            </div>
          </div>`).join("")}
      </div>
      <div class="flow-down" aria-hidden="true"><div class="arrow"></div></div>
      <div class="flow-banner ${S.pdeFlowStep === "p5" ? "active" : ""}" data-pstep="p5" tabindex="0" role="button" aria-pressed="${S.pdeFlowStep === "p5"}">
        <h3>Parents, advisors and leadership see the same picture</h3>
        <p>No score is ever typed twice — PDE uses the same sign-in, roster and marks as the rest of the app.</p>
        ${showAnalytics ? `<button type="button" class="flow-go" data-go-pde="analytics">Open PDE Analytics →</button>` : ""}
      </div>
      <div class="flow-bottom">
        <div class="flow-panel pde">
          <h3>Core values</h3>
          <p>Rated 1–4 each semester. Subject teachers rate the first two values; the advisor rates all five.</p>
          <p style="margin-top:8px"><button type="button" class="btn small flow-go" data-go-pde="cards">Open Behaviour cards →</button></p>
        </div>
        <div class="flow-panel">
          <h3>Good to know</h3>
          <ul>${goodToKnow.map(([lead, rest]) => `<li><b>${esc(lead)}</b> — ${esc(rest)}</li>`).join("")}</ul>
        </div>
      </div>
    </section>`;

  $$("[data-pstep]", box).forEach((card) => {
    const toggle = () => { S.pdeFlowStep = S.pdeFlowStep === card.dataset.pstep ? "" : card.dataset.pstep; mountPdeFlowGuide(box, showAnalytics); };
    card.onclick = (e) => { if (e.target.closest(".flow-go")) return; toggle(); };
    card.onkeydown = (e) => { if (e.key === "Enter" || e.key === " ") { if (e.target.closest(".flow-go")) return; e.preventDefault(); toggle(); } };
  });
  $$("[data-go-pde]", box).forEach((btn) => (btn.onclick = (e) => { e.stopPropagation(); S.pdeSec = btn.dataset.goPde; render(); window.scrollTo(0, 0); }));
  $$("[data-go-tab]", box).forEach((btn) => (btn.onclick = (e) => { e.stopPropagation(); go(btn.dataset.goTab); }));
}

// ── Reporting & Awards Flow Guide ────────────────────────────
const FLOW_COLLAPSE_KEY = "wzfs_flow_collapsed";
function flowGuideData(fp) {
  const sem = P().semester || "Fall";
  const mid = fp === "Midterm";
  const carryText = !mid
    ? `My classes tab — tick your classes, "Copy to Final". Once, at the start of Final.`
    : sem === "Spring"
      ? `My classes tab — tick your classes, "Copy to Midterm" from Fall Final. Once, at the start of Spring.`
      : `My classes tab — click "+ Add a class" to set up each grade and subject for the new school year.`;
  return {
    report: {
      title: "How the report card works",
      sub: mid
        ? "Midterm marks and remarks go onto Parent-Teacher Conference (PTC) sheets — Final builds the official report cards"
        : "Everything you enter in the app lands on one report card — teachers enter, admin generates",
      steps: [
        { id: "r1", color: "fc-teal", title: mid && sem === "Fall" ? "1. Set up your classes" : "1. Carry over your classes", text: carryText, tab: "classes" },
        { id: "r2", color: "fc-blue", title: "2. Marks & comments",
          text: mid
            ? "My classes tab — enter Midterm scores, behaviour and PTC remarks. Primary PE & Electives only show if entered."
            : "My classes tab — enter marks, behaviour and report comments for every bobae. This is the main part.",
          tab: "classes" },
        { id: "r3", color: "fc-green", title: "3. Awards & service points",
          text: mid
            ? "Awards tab — at Midterm, Upper School enters Honours & High Honours; Primary offers all categories. Other awards wait for Final."
            : "Awards tab — any time in the semester. They appear on the report card automatically.",
          tab: "awards" },
        { id: "r4", color: "fc-purple", title: "4. Advisor review",
          text: mid
            ? "Advisor view — homeroom advisor checks Midterm marks, writes PTC comments and prints the A4 PTC sheets."
            : "Advisor view — homeroom advisor checks marks, comments and awards, then gives the go-ahead for the class.",
          tab: "advisor" },
        { id: "r5", color: "fc-navy", title: "5. Principal / division heads",
          text: mid
            ? "Review tab — Principal and division heads monitor Midterm completion across grades before conferences."
            : "Review tab — final go-ahead for each grade before report cards are made.",
          tab: "review" },
      ],
      banner: {
        id: "r6",
        title: mid ? "6. Advisors print PTC sheets; Final builds the report cards" : "6. The admin team generates the report cards",
        text: mid
          ? "At Midterm, advisors print A4 PTC sheets straight from Advisor view (scores stay hidden on the bar chart). At Final, the admin team generates official report cards and G9–12 transcripts in one click."
          : "One click per grade — nothing for teachers to print or build. Transcripts (G9–12) are built from the same marks, so enter them carefully.",
        tab: mid ? "advisor" : "export",
      },
      pde: "Bobaes in G6–12 & ZSA set SMART goals on the PDE page (with Cambridge AOs for Science); advisors enter goals for G1–5. PDE results feed the PDE awards (Goal Master, Excellence, Resilience).",
      roles: [
        ["Teachers", "classes, marks & comments, awards."],
        ["Advisors", mid ? "review their class, write PTC notes & print PTC sheets." : "review their class, go-ahead."],
        ["Principal / division heads", mid ? "monitor grade progress before PTCs." : "final go-ahead per grade."],
        ["Admin team", mid ? "generate report cards & transcripts at Final." : "generate report cards & transcripts."],
        ["Department reps & school office", "verify and print certificates (department reps handle their department & event certificates)."],
      ],
    },
    awards: {
      title: "How awards & certificates work",
      sub: "You only enter the award — the app makes the certificate for you",
      steps: [
        { id: "a1", color: "fc-teal", title: "1. You enter the award",
          text: "Awards tab: pick the bobae → Category (the broad group) → the award name under it. The certificate type is already set — don't change it.",
          note: mid ? "Midterm: Upper School shows Honours & High Honours only; Primary shows all categories." : "",
          tab: "awards",
          branch: { id: "a1b", color: "fc-purple", title: "Service points",
            text: "Same Awards tab — just enter a number (like 16) or Gold / Silver / Bronze. They also go on the report card.",
            tab: "awards" } },
        { id: "a2", color: "fc-blue", title: "2. It lands on the report card",
          text: "Awards and service points appear on the bobae's report card automatically. Nothing extra to do at report card time.",
          tab: mid ? "advisor" : "export" },
        { id: "a3", color: "fc-navy", title: "3. The certificate is generated",
          text: "One school style for every subject and event. Ready on the Certificates tab.",
          tab: "certs" },
        { id: "a4", color: "fc-green", title: "4. Verified & printed for you",
          text: "Certificates are verified and printed via the Certificates tab — department reps handle their event/department certificates and school awards are printed centrally. You don't print anything yourself.",
          tab: "certs" },
      ],
      goodToKnow: [
        ["Don't make your own certificates", "for your subject, department or event. Just enter the award; the app generates the certificate (if you already printed your own design, tick 'Already prepared')."],
        ["", "The award list follows the Principal's criteria, so the certificate type is always mapped correctly."],
        ["Missing an event or award?", "Tell Glen — he will add it under the right category. Categories cover all groups."],
        ["", "Not sure how to enter something? Ask Glen — happy to help you step by step."],
      ],
    },
  };
}

function mountFlowGuide(box, opts = {}) {
  if (!box) return;
  const collapsible = Boolean(opts.collapsible);
  const collapsed = collapsible && localStorage.getItem(FLOW_COLLAPSE_KEY) === "1";
  const livePeriod = P().period || "Midterm";
  if (!S.flowPeriod) S.flowPeriod = livePeriod;
  const fp = S.flowPeriod;
  const flowTab = S.flowTab === "awards" ? "awards" : "report";
  const data = flowGuideData(fp);
  const activeFlow = data[flowTab];
  const myTabs = new Map(tabsFor());
  const jumpBtn = (tabKey) => {
    if (!tabKey || S.tab === tabKey || !myTabs.has(tabKey)) return "";
    return `<button type="button" class="flow-go" data-go="${esc(tabKey)}">Open ${esc(myTabs.get(tabKey))} →</button>`;
  };
  const renderCard = (st, cls = "") => `
    <div class="flow-card ${st.color} ${cls} ${S.flowStep === st.id ? "active" : ""}" data-step="${st.id}" tabindex="0" role="button" aria-pressed="${S.flowStep === st.id}">
      <h3>${esc(st.title)}</h3>
      <p>${esc(st.text)}</p>
      ${st.note ? `<div class="flow-card-note">${esc(st.note)}</div>` : ""}
      ${jumpBtn(st.tab)}
    </div>`;

  let bodyHtml = "";
  if (!collapsed) {
    const contextText = `Showing ${P().semester} ${P().academicYear} · ${fp}${fp === livePeriod ? " (current portal period)" : " (preview)"}`;
    if (flowTab === "report") {
      const r = data.report;
      bodyHtml = `
        <p class="flow-period-note">${esc(contextText)}</p>
        <div class="flow-steps cols-5">
          ${r.steps.map((st) => `<div class="flow-step-wrap">${renderCard(st)}</div>`).join("")}
        </div>
        <div class="flow-down" aria-hidden="true"><div class="arrow"></div></div>
        <div class="flow-banner ${S.flowStep === r.banner.id ? "active" : ""}" data-step="${r.banner.id}" tabindex="0" role="button" aria-pressed="${S.flowStep === r.banner.id}">
          <h3>${esc(r.banner.title)}</h3>
          <p>${esc(r.banner.text)}</p>
          ${jumpBtn(r.banner.tab)}
        </div>
        <div class="flow-bottom">
          <div class="flow-panel pde">
            <h3>PDE — Purpose-Driven Education</h3>
            <p>${esc(r.pde)}</p>
            ${S.tab !== "pde" && myTabs.has("pde") ? `<p style="margin-top:8px"><button type="button" class="btn small flow-go" data-go="pde">Open PDE →</button></p>` : ""}
          </div>
          <div class="flow-panel">
            <h3>Who does what</h3>
            <ul>${r.roles.map(([who, what]) => `<li><b>${esc(who)}</b> — ${esc(what)}</li>`).join("")}</ul>
          </div>
        </div>`;
    } else {
      const a = data.awards;
      bodyHtml = `
        <p class="flow-period-note">${esc(contextText)}</p>
        <div class="flow-steps cols-4">
          ${a.steps.map((st) => `
            <div class="flow-step-wrap">
              ${renderCard(st)}
              ${st.branch ? `<div class="flow-branch" aria-hidden="true"><div class="flow-branch-stem"></div><div class="flow-branch-arrow"></div></div>${renderCard(st.branch, "flow-subcard")}` : ""}
            </div>`).join("")}
        </div>
        <div class="flow-panel" style="margin-top:14px">
          <h3>Good to know</h3>
          <ul>${a.goodToKnow.map(([lead, rest]) => `<li>${lead ? `<b>${esc(lead)}</b> — ` : ""}${esc(rest)}</li>`).join("")}</ul>
        </div>`;
    }
  }

  box.innerHTML = `
    <section class="flow-box" aria-label="Reporting workflow guide">
      <div class="flow-head">
        <div>
          <h2 class="flow-title">${esc(activeFlow.title)}</h2>
          <p class="flow-sub">${esc(activeFlow.sub)}</p>
        </div>
        <div class="flow-controls">
          ${!collapsed ? `
            <div class="flow-seg" role="tablist" aria-label="Workflow map">
              <button type="button" role="tab" data-flow-tab="report" aria-selected="${flowTab === "report"}">Report card flow</button>
              <button type="button" role="tab" data-flow-tab="awards" aria-selected="${flowTab === "awards"}">Awards &amp; certificates</button>
            </div>
            <div class="flow-seg" role="group" aria-label="Period mode">
              <button type="button" data-flow-period="Midterm" aria-pressed="${fp === "Midterm"}">Midterm${livePeriod === "Midterm" ? " (Live)" : ""}</button>
              <button type="button" data-flow-period="Final" aria-pressed="${fp === "Final"}">Final${livePeriod === "Final" ? " (Live)" : ""}</button>
            </div>` : ""}
          ${collapsible ? `<button type="button" class="btn small" id="flowToggle" aria-expanded="${!collapsed}">${collapsed ? "Show reporting guide" : "Hide guide"}</button>` : ""}
        </div>
      </div>
      ${bodyHtml}
    </section>`;

  $$("[data-flow-tab]", box).forEach((b) => (b.onclick = () => { S.flowTab = b.dataset.flowTab; S.flowStep = ""; mountFlowGuide(box, opts); }));
  $$("[data-flow-period]", box).forEach((b) => (b.onclick = () => { S.flowPeriod = b.dataset.flowPeriod; mountFlowGuide(box, opts); }));
  const tog = $("#flowToggle", box);
  if (tog) tog.onclick = () => { localStorage.setItem(FLOW_COLLAPSE_KEY, collapsed ? "0" : "1"); mountFlowGuide(box, opts); };
  $$("[data-step]", box).forEach((card) => {
    const toggleStep = () => { S.flowStep = S.flowStep === card.dataset.step ? "" : card.dataset.step; mountFlowGuide(box, opts); };
    card.onclick = (e) => { if (e.target.closest(".flow-go")) return; toggleStep(); };
    card.onkeydown = (e) => { if (e.key === "Enter" || e.key === " ") { if (e.target.closest(".flow-go")) return; e.preventDefault(); toggleStep(); } };
  });
  $$(".flow-go", box).forEach((btn) => (btn.onclick = (e) => { e.stopPropagation(); go(btn.dataset.go); }));
}

// ── Help ─────────────────────────────────────────────────────
function viewHelp(main) {
  main.innerHTML = `
    <h1>Help</h1>
    <div id="helpFlow"></div>
    <div class="card"><h3>Entering marks</h3><ol class="steps small">
      <li><b>My classes → + Add a class</b>. Pick the grade and subject. Untick bobaes who don't take it. For split groups (e.g. Chinese levels) type the group name.</li>
      <li>Type a score (60–100 — 60 is the pass mark at WZFS), press <b>Enter</b> to move to the next bobae. Pick behaviour 1–4 and add a short remark if you like.</li>
      <li>Every change saves on its own. "Saved ✓" appears at the end of the row.</li>
      <li>When the class is finished, press <b>Submit to advisor</b>.</li></ol></div>
    <div class="card"><h3>Who can see what</h3><ul class="small">
      <li>You see and edit only the classes, awards and comments <b>you</b> created. SharePoint enforces this, not just this page.</li>
      <li>Your grade advisor can see all subjects for their grade and reopen a submitted class.</li>
      <li>Leadership and the Admin Office can see everything. Every change is kept in version history.</li></ul></div>
    <div class="card"><h3>Behaviour scale</h3><ul class="small">${P().behaviourScale.map((b) => `<li><b>${b.value}</b>: ${esc(b.label)}</li>`).join("")}</ul></div>
    ${canTranscript() ? `<div class="card"><h3>High School Transcripts (G9–12)</h3><p class="small">From <b>Fall 2026 onward</b>, Final marks entered in this portal flow into transcripts automatically. For missing pre-2026 years (G9–G11), bulk Excel uploads, credit overrides, or printing A4 transcripts, use the interactive step-by-step guide inside the Transcripts tab.</p><p style="margin:8px 0 0"><button type="button" class="btn primary" id="openTrGuide">Open Transcript How-to Guide →</button></p></div>` : ""}
    <div class="card"><h3>Problems?</h3><p class="small">If you can't sign in or see "doesn't have access", contact the ICT coordinator with the email shown at the top right.</p></div>`;
  mountFlowGuide($("#helpFlow"), { collapsible: false });
  const trBtn = $("#openTrGuide", main);
  if (trBtn) trBtn.onclick = () => { S.trOpenGuide = true; go("transcript"); };
}

// ── Start ────────────────────────────────────────────────────
async function start() {
  $("#main").innerHTML = `<div class="center muted">Loading…</div>`;
  const t0 = performance.now();
  try {
    if (!pca) await initAuth();
    const tAuth = performance.now();
    if (!account) return render();
    S.me = S.realMe = lc(account.username); S.meName = account.name || S.me; S.viewAs = "";
    S.loadErr = null;
    try { await loadAll(); }
    catch (e) {
      // No access to the marks site: a bobae signing in for their goals lands on the PDE site instead.
      if ([401, 403, 404].includes(e.status) && typeof tryStudentMode === "function" && await tryStudentMode()) return render();
      throw e;
    }
    const tCore = performance.now();
    console.info("[WZFS Perf]", {
      authMs: Math.round(tAuth - t0),
      coreLoadMs: Math.round(tCore - tAuth),
      totalToReadyMs: Math.round(tCore - t0),
      spMetaCached: Boolean(S._spMetaCached),
    });
    const resume = sessionStorage.getItem("rp_tab"); sessionStorage.removeItem("rp_tab");
    if (resume && tabsFor().some(([k]) => k === resume)) S.tab = resume;
    else if (isAdmin() && !Object.keys(S.lists).includes(L.students)) S.tab = "setup";
    if (typeof loadPde === "function") {
      S.pde.loading = true;
      loadPde().then(() => {
        S.pde.loading = false;
        console.info("[WZFS Perf]", { pdeBackgroundMs: Math.round(performance.now() - tCore), pdeLoaded: S.pde.loaded });
        if (S.tab === "review" || S.tab === "pde" || S.tab === "setup") {
          const ae = document.activeElement;
          const typing = ae && /^(INPUT|TEXTAREA|SELECT)$/.test(ae.tagName);
          if (!typing) render();
        }
      });
    }
  } catch (e) {
    S.loadErr = e;
  }
  render();
}
window.usePreviewMode = usePreviewMode;
window.addEventListener("storage", (e) => {
  if (e.key === "pde_preview_as_student") {
    window.dispatchEvent(new CustomEvent("previewModeChange", { detail: { isPreview: e.newValue === "true" } }));
    if (account && isHodOnly()) { S.tab = tabsFor()[0][0]; render(); }
  }
});
window.addEventListener("previewModeChange", () => {
  if (account && isHodOnly()) { S.tab = tabsFor()[0][0]; render(); }
});

if (C.clientId.startsWith("PASTE")) {
  document.getElementById("main").innerHTML = `<div class="center"><h1>Almost ready</h1><p class="lede">Paste the Entra application (client) ID into <code>config.js</code>.</p></div>`;
} else start();
