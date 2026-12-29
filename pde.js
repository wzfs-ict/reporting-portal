"use strict";
// ─────────────────────────────────────────────────────────────
//  PDE: bobae goals, action plans, behaviour cards & visual analytics
//  Lives on its OWN SharePoint site so bobaes never hold permission on the marks site.
//    PDE Goals     one row per bobae per core subject per semester (item-level: own rows only)
//    PDE Students  roster copy; each row is shared only with that bobae (unique per-item permissions)
//    PDE Cards     green & yellow cards (plus optional advisor Final semester total rows)
//    PDE Settings  core subjects per grade (everyone reads)
//  Loaded after app.js and uses its helpers (graph, batch, S, P, esc, lc, …).
// ─────────────────────────────────────────────────────────────
const PD = () => ({
  sitePath: "/sites/WZFSPDE",
  lists: { goals: "PDE Goals", students: "PDE Students", settings: "PDE Settings", cards: "PDE Cards" },
  studentGroup: "PDE Students",
  advisorEntryGrades: ["G1", "G2", "G3", "G4", "G5"],       // advisors enter goals for these grades
  coreSubjects: "chinese|english|literature|grammar|reading|written|writing|ielts|math|science|biology|chemistry|physics",
  goalMax: 200, planMax: 600, feedbackMax: 300,
  greenTiers: [
    { min: 25, tier: "Bronze", award: "Green Card Award (Bronze)" },
    { min: 50, tier: "Silver", award: "Green Card Award (Silver)" },
    { min: 75, tier: "Gold", award: "Green Card Award (Gold)" },
    { min: 150, tier: "Platinum", award: "Green Card Award (Platinum)" },
  ],
  tokenRules: {
    deductPerYellow: 1.5,
    tiers: [
      { min: 100, tier: "Gold", award: "English Token Award (Gold)" },
      { min: 98.01, tier: "Silver", award: "English Token Award (Silver)" },
      { min: 95.01, tier: "Bronze", award: "English Token Award (Bronze)" },
    ],
  },
  ...(C.pde || {}), ...((S.settings && S.settings.pde) || {}),
});
const selfEntryGrades = () => P().grades.filter((g) => !PD().advisorEntryGrades.includes(g));
S.pde = { siteId: "", siteUrl: "", lists: {}, goals: [], students: [], cards: [], subjects: {}, settingsItem: null, goalBank: {}, goalBankItem: null, err: null, loaded: false, loading: false };
S.sgOpenKey = S.sgOpenKey || "";
S.sgBankSel = S.sgBankSel || "";
S.pdeCardSel = S.pdeCardSel || new Set();
S.pdeCardForm = S.pdeCardForm || { type: "Green", count: 1, level: 1, reason: "", date: "" };
S.pdeCardMode = S.pdeCardMode || "picker";
S.pdeCardSearch = S.pdeCardSearch || "";
S.pdeDashDiv = S.pdeDashDiv || "all";
S.pdeDashGrade = S.pdeDashGrade || "";
S.pdeWatchFilter = S.pdeWatchFilter || "all";
S.pdeWatchSearch = S.pdeWatchSearch || "";
S.pdeWatchAll = Boolean(S.pdeWatchAll);

const pdeMetaKey = () => "wzfs_pde_meta_v1:" + C.siteHostname + PD().sitePath;
function clearPdeMetaCache() { try { sessionStorage.removeItem(pdeMetaKey()); } catch (_) {} }
const pdeItems = (list) => `/sites/${S.pde.siteId}/lists/${S.pde.lists[PD().lists[list]].id}/items`;
// Filtered Graph list read with automatic retry + safe fallback to unfiltered read if SharePoint rejects $filter.
async function pdeGraphAllPrefer(path) {
  let out = [], next = path;
  while (next) {
    let r;
    for (let attempt = 0; ; attempt++) {
      r = await fetch(next.startsWith("http") ? next : GRAPH + next, {
        method: "GET",
        headers: {
          Authorization: "Bearer " + await token(),
          "Content-Type": "application/json",
          Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly",
        },
      });
      if (![429, 503, 504].includes(r.status) || attempt >= 3) break;
      await sleep((Number(r.headers.get("Retry-After")) || 1.5 * (attempt + 1)) * 1000);
    }
    if (!r.ok) {
      let m = r.statusText;
      try { m = (await r.json()).error.message || m; } catch (_) {}
      throw Object.assign(new Error(`${m} (HTTP ${r.status})`), { status: r.status });
    }
    const j = await r.json();
    out = out.concat(j.value || []);
    next = j["@odata.nextLink"];
  }
  return out;
}
async function pdeRead(list, filterYear = "") {
  const l = S.pde.lists[PD().lists[list]]; if (!l) return [];
  const base = `/sites/${S.pde.siteId}/lists/${l.id}/items?$expand=fields&$top=500`;
  if (filterYear && (list === "goals" || list === "cards")) {
    const safeYr = String(filterYear).replace(/'/g, "''");
    const filtered = `${base}&$filter=${encodeURIComponent(`fields/AcademicYear eq '${safeYr}'`)}`;
    try {
      return (await pdeGraphAllPrefer(filtered)).map(norm);
    } catch (e) {
      // Let cache-invalidation (404) bubble up; otherwise fall back safely to unfiltered read
      if (e && e.status === 404) throw e;
    }
  }
  return (await graphAll(base)).map(norm);
}
async function loadPde(forceFresh = false) {
  S.pde = { ...S.pde, err: null };
  let usedCache = false;
  try {
    if (!forceFresh) {
      try {
        const cached = JSON.parse(sessionStorage.getItem(pdeMetaKey()) || "null");
        if (cached && cached.siteId && cached.siteUrl && cached.lists && Object.keys(cached.lists).length) {
          S.pde.siteId = cached.siteId; S.pde.siteUrl = cached.siteUrl; S.pde.lists = cached.lists;
          usedCache = true;
        }
      } catch (_) {}
    }
    if (!usedCache) {
      const site = await graph("GET", `/sites/${C.siteHostname}:${PD().sitePath}?$select=id,webUrl`);
      S.pde.siteId = site.id; S.pde.siteUrl = site.webUrl;
      S.pde.lists = Object.fromEntries((await graphAll(`/sites/${site.id}/lists?$select=id,displayName,webUrl`)).map((l) => [l.displayName, l]));
      try { sessionStorage.setItem(pdeMetaKey(), JSON.stringify({ siteId: S.pde.siteId, siteUrl: S.pde.siteUrl, lists: S.pde.lists })); } catch (_) {}
    }
    const initYear = P().academicYear || "";
    let goals, students, settings, cards;
    try {
      [goals, students, settings, cards] = await Promise.all([
        pdeRead("goals", initYear),
        pdeRead("students"),
        pdeRead("settings"),
        pdeRead("cards", initYear),
      ]);
    } catch (e) {
      if (usedCache && [400, 404].includes(e.status)) { clearPdeMetaCache(); return loadPde(true); }
      throw e;
    }
    S.pde.settingsItem = settings.find((x) => x.f.Title === "subjects") || null;
    S.pde.goalBankItem = settings.find((x) => x.f.Title === "goalBank") || null;
    let js = {}; try { js = S.pde.settingsItem ? JSON.parse(S.pde.settingsItem.f.Json || "{}") : {}; } catch (_) {}
    let gb = {}; try { gb = S.pde.goalBankItem ? JSON.parse(S.pde.goalBankItem.f.Json || "{}") : {}; } catch (_) {}
    S.pde.subjects = js.grades || {}; S.pde.goalBank = gb && typeof gb === "object" ? gb : {};
    S.pde.term = js.academicYear ? { academicYear: js.academicYear, semester: js.semester } : null;
    // Bobaes can't read the marks site's settings, so the current term travels with the PDE settings.
    if (S.studentMode !== false && S.pde.term && !S.settingsItem) S.settings = { ...S.settings, ...S.pde.term };
    // If live PDE Settings uses a different academic year than the initial config default, re-read goals & cards for that year.
    if (S.pde.term && S.pde.term.academicYear && S.pde.term.academicYear !== initYear && !S.settingsItem) {
      [goals, cards] = await Promise.all([
        pdeRead("goals", S.pde.term.academicYear),
        pdeRead("cards", S.pde.term.academicYear),
      ]);
    }
    S.pde.goals = goals.filter((x) => inTerm(x.f));
    S.pde.cards = cards.filter((x) => inTerm(x.f));
    S.pde.students = students;
    S.pde.loaded = true;
  } catch (e) { S.pde.err = e; S.pde.loaded = false; }
}
// Signed-in account can't open the marks site: is it a bobae on the PDE site?
async function tryStudentMode() {
  await loadPde();
  if (S.pde.err) return false;
  const me = S.pde.students.find((s) => lc(s.f.Email) === S.me);
  if (!me) return false;
  S.studentMode = true; S.student = me.f; S.loadErr = null; S.tab = "mygoals";
  return true;
}
const goalOf = (studentId, subject) => S.pde.goals.find((g) => g.f.StudentID === studentId && g.f.Subject === subject);
const isPdeCoreName = (subject) => new RegExp(PD().coreSubjects, "i").test(String(subject || ""));
function pdeSubjectsFor(grade) {
  const saved = S.pde.subjects[grade] || [];
  // In bobae-only login, S.subjects isn't loaded so rely directly on PDE Settings
  if (!S.subjects || !S.subjects.length) return saved;
  const hidden = new Set(S.subjects.filter((s) => s.f.Grade === grade && s.f.PrintsOnCard === false).map((s) => lc(s.f.Title)));
  const goalSet = new Set(S.pde.goals.filter((g) => g.f.Grade === grade && !isCvSubject(g.f.Subject)).map((g) => lc(g.f.Subject)));
  const out = [];
  const seen = new Set();
  const push = (sub) => {
    const clean = String(sub || "").trim();
    if (!clean || seen.has(lc(clean))) return;
    seen.add(lc(clean));
    out.push(clean);
  };
  // Keep saved PDE subjects unless explicitly hidden and unused by goals
  for (const sub of saved) {
    if (hidden.has(lc(sub)) && !goalSet.has(lc(sub))) continue;
    push(sub);
  }
  // Always include live active core classes & active core Subjects (e.g. renamed Maths courses)
  if (typeof allMarks === "function") {
    for (const r of allMarks()) {
      if (classGradeOf(r) === grade && isPdeCoreName(r.f.Subject) && !hidden.has(lc(r.f.Subject))) push(r.f.Subject);
    }
  }
  for (const s of S.subjects) {
    if (s.f.Grade === grade && s.f.PrintsOnCard !== false && s.f.SubjectType !== "II" && isPdeCoreName(s.f.Title)) push(s.f.Title);
  }
  return out;
}

// One goal editor card. who = "bobae" | "advisor" (G1–G5) | "view"
function goalCard(st, subject, who) {
  return sgGoalCardHtml(st, subject, who);
}
function bindGoalCards(root, enteredBy, onAfterChange) {
  sgBindGoalCards(root, enteredBy, onAfterChange);
}

// ── Bobae: My goals ─────────────────────────────────────────
function viewMyGoals(main) {
  let st = S.student;
  if (S.viewAs === "student") {   // admin preview: choose which bobae
    const pool = selfEntryGrades().flatMap(rosterFor);
    if (!S.previewStudent || !studentById(S.previewStudent)) S.previewStudent = pool[0]?.f.Title || "";
    st = studentById(S.previewStudent)?.f;
  }
  if (!st) { main.innerHTML = notice("warn", "No Bobae to show."); return; }
  const subs = pdeSubjectsFor(st.Grade);
  const doneRows = subs.map((s) => goalOf(st.Title, s)).filter(Boolean);
  const done = doneRows.length;
  const approvedOrMet = doneRows.filter((r) => ["approved", "in_progress", "met", "exceeded"].includes(parseGoalMeta(r.f).status)).length;
  const needsUpdate = doneRows.filter((r) => parseGoalMeta(r.f).status === "revise").length;
  main.innerHTML = `
    ${S.viewAs === "student" ? `<label class="no-print" style="max-width:320px;margin-bottom:12px"><span>Preview as Bobae</span><select id="pvBobae">${selfEntryGrades().map((g) => { const r = rosterFor(g); return r.length ? `<optgroup label="${esc(g)}">${r.map((s) => `<option value="${esc(s.f.Title)}" ${s.f.Title === st.Title ? "selected" : ""}>${esc(s.f.CalledName || s.f.FullName)}</option>`).join("")}</optgroup>` : ""; }).join("")}</select></label>` : ""}
    <h1>Hi ${esc(st.CalledName || st.FullName)}</h1>
    <p class="lede">${esc(P().semester)} ${esc(P().academicYear)} · ${esc(st.Grade)} · Set a clear goal and weekly action plan for each subject.</p>
    <div class="stats">
      <div class="stat"><div class="k">Goals set</div><div class="v" id="goalCount">${done} / ${subs.length}</div></div>
      <div class="stat"><div class="k">Approved / Met</div><div class="v">${approvedOrMet}</div></div>
      ${needsUpdate ? `<div class="stat"><div class="k">Needs update</div><div class="v" style="color:var(--warn)">${needsUpdate}</div></div>` : ""}
    </div>
    ${!subs.length ? notice("warn", "Your subjects haven't been set up yet. Please tell your advisor.") : ""}
    <div class="sg-grid">${subs.map((s) => goalCard(st, s, "bobae")).join("")}</div>
    ${cvBobaeCardHtml(st, "bobae")}
    ${myCardsHtml(st.Title)}
    <p class="small muted" style="margin-top:14px">Only you, your teachers, and your advisor can see your goals and your behaviour cards.</p>`;
  bindGoalCards(main, "Bobae", () => viewMyGoals(main));
  cvBindBobaeCard(main, "Bobae", () => viewMyGoals(main));
  const pv = $("#pvBobae"); if (pv) pv.onchange = (e) => { S.previewStudent = e.target.value; S.sgOpenKey = ""; render(); };
}

// ── Staff: Bobae goals (inside the PDE tab) ──────────────────
function viewPdeGoals(box) {
  if (S.pde.loading && !S.pde.loaded) {
    box.innerHTML = `<div class="card"><p class="small muted" style="margin:0">Loading Bobae goals…</p></div>`;
    return;
  }
  if (!S.pde.loaded) {
    box.innerHTML = notice("warn", isAdmin()
      ? `The PDE site isn't set up yet${S.pde.err ? ` (${esc(S.pde.err.message)})` : ""}. Create the SharePoint site <code>${esc(PD().sitePath)}</code>, then use <b>Setup → 7 · PDE site</b>.`
      : "Bobae goals aren't open yet.");
    return;
  }
  // 1) Subject teacher (or HOD for department classes): my classes → SMART goals + status assessment + feedback
  const myClasses = groupClasses(allMarks().filter((r) => r.by === S.me));
  const d = deptCfg();
  const extraDeptClasses = d
    ? groupClasses(allMarks().filter((r) => r.by !== S.me && d.grades.includes(classGradeOf(r)) && deptMatch(d, r.f.Subject)))
    : [];
  const allTeachClasses = [...myClasses, ...extraDeptClasses];
  const teach = allTeachClasses.map((c) => {
    const rows = c.rows.map((r) => ({ r, st: studentById(r.f.StudentID)?.f, g: goalOf(r.f.StudentID, c.subject) })).filter((x) => x.st);
    const assessed = rows.filter((x) => x.g && parseGoalMeta(x.g.f).status !== "pending").length;
    return { c, rows, set: rows.filter((x) => x.g).length, assessed };
  }).filter((x) => x.rows.length && x.rows.some((y) => pdeSubjectsFor(y.st.Grade).includes(x.c.subject) || isPdeCoreName(x.c.subject)));

  // 2) Advisor / head / leader: grade overview; advisors of G1–G5 enter goals on behalf.
  const grades = viewGrades();
  if (!S.pdeGrade || !grades.includes(S.pdeGrade)) S.pdeGrade = grades[0] || "";
  const g = S.pdeGrade, roster = g ? rosterFor(g) : [], subs = pdeSubjectsFor(g);
  const onBehalf = PD().advisorEntryGrades.includes(g) && canAdvise(g);
  const mineOnly = headGrades().length && !S.pdeAllGrades;
  const ovGrades = mineOnly ? grades.filter((x) => headGrades().includes(x)) : grades;
  const overview = ovGrades.map((x) => {
    const r = rosterFor(x), sb = pdeSubjectsFor(x);
    const set = r.reduce((t, s) => t + sb.filter((y) => goalOf(s.f.Title, y)).length, 0);
    const assessed = r.reduce((t, s) => t + sb.filter((y) => { const gl = goalOf(s.f.Title, y); return gl && parseGoalMeta(gl.f).status !== "pending"; }).length, 0);
    return {
      g: x, n: r.length, subs: sb.length, set, assessed, slots: r.length * sb.length,
      full: r.filter((s) => sb.length && sb.every((y) => goalOf(s.f.Title, y))).length,
      targets: S.pde.goals.filter((gl) => gl.f.Grade === x && !isCvSubject(gl.f.Subject) && !blank(gl.f.TargetScore)).map((gl) => Number(gl.f.TargetScore)),
    };
  });
  const pct = (a, b) => (b ? Math.round((100 * a) / b) : 0);
  const overviewHtml = grades.length > 1 ? `
      <div class="row" style="align-items:center;margin-top:18px"><h3 style="margin:0">${mineOnly ? `Your grades (${esc(ovGrades[0])}–${esc(ovGrades[ovGrades.length - 1])})` : "All grades"} at a glance</h3>
        ${headGrades().length && grades.length > headGrades().length ? `<button class="btn small" id="pdeAll" style="margin-left:auto">${mineOnly ? "Show all grades" : "Show only my grades"}</button>` : ""}</div>
      <div class="table-wrap"><table><thead><tr><th>Grade</th><th>Advisor</th><th class="num">Bobaes</th><th class="num">Goals set</th><th class="num">Assessed</th><th style="width:20%">Progress</th><th class="num">All goals set</th><th class="num">Average target</th><th></th></tr></thead><tbody>
        ${overview.map((o) => `<tr ${o.g === g ? 'style="background:rgba(120,140,170,.12)"' : ""}><td><b>${esc(o.g)}</b></td><td class="small">${esc(advisorName(o.g))}</td><td class="num">${o.n}</td>
          <td class="num">${o.subs ? `${o.set} / ${o.slots}` : `<span class="muted small">No subjects set</span>`}</td>
          <td class="num">${o.set ? `${o.assessed} / ${o.set}` : "–"}</td>
          <td>${o.subs ? `<div class="bar" title="${pct(o.set, o.slots)}%"><i style="width:${pct(o.set, o.slots)}%"></i></div><span class="small muted">${pct(o.set, o.slots)}%</span>` : ""}</td>
          <td class="num">${o.full} / ${o.n}</td><td class="num">${o.targets.length ? Math.round(o.targets.reduce((a, b) => a + b, 0) / o.targets.length) + "%" : "–"}</td>
          <td><button class="btn small" data-pgrade="${esc(o.g)}">Open</button></td></tr>`).join("")}
      </tbody></table></div>` : "";

  const awardScopeGrades = g ? [g] : [...new Set(teach.map((x) => x.c.grade))];

  box.innerHTML = `
    <div class="row" style="justify-content:space-between; align-items:center">
      <div>
        <h2 style="margin:0">Bobae SMART goals</h2>
        <p class="small muted" style="margin:3px 0 0">${esc(P().semester)} ${esc(P().academicYear)} · G6–G12 and ZSA Bobaes build SMART goals and action plans; advisors enter goals for G1–G5.</p>
      </div>
    </div>
    ${teach.length ? `<h3 style="margin-top:16px">${d ? "Your classes &amp; department classes" : "Your classes"}</h3>${teach.map(({ c, rows, set, assessed }) => `
      <details class="card" ${teach.length === 1 ? "open" : ""}><summary><b>${esc(c.grade)} · ${esc(subjectDisplay({ Subject: c.subject, ClassLevel: c.level }))}</b> <span class="small muted" style="margin-left:8px">${set} of ${rows.length} set · ${assessed} assessed</span></summary>
        <div class="table-wrap" style="margin-top:10px; margin-bottom:0"><table><thead><tr><th>Bobae</th><th class="num">Target</th><th>SMART goal &amp; action plan</th><th style="width:145px">Assessment</th><th style="width:28%">Teacher feedback</th><th></th></tr></thead><tbody>
          ${rows.map(({ st, g: gl }) => {
            const meta = gl ? parseGoalMeta(gl.f) : null;
            const smartTxt = meta && meta.smart ? `${meta.smart.score}/5 SMART` : "";
            return `<tr data-gid="${gl ? esc(gl.id) : ""}">
              <td><b>${esc(st.CalledName || st.FullName)}</b><div class="small muted">${esc(st.Grade)}${meta ? ` · ${esc(meta.month)}` : ""}${smartTxt ? ` · ${esc(smartTxt)}` : ""}</div></td>
              <td class="num">${gl && !blank(gl.f.TargetScore) ? esc(gl.f.TargetScore) + "%" : "–"}</td>
              <td class="small">${gl ? `
                ${meta.goals.length ? meta.goals.map((it) => `<div>${it.group && it.group !== "Focus" ? `<b>${esc(it.group)}:</b> ` : ""}${esc(it.custom || it.eal || it.syllabus)}</div>`).join("") : `<div>${esc(gl.f.Goal || "")}</div>`}
                ${meta.cleanPlan ? `<div class="muted" style="margin-top:3px"><b>Plan:</b> ${esc(meta.cleanPlan)}</div>` : ""}
                ${meta.helpNeeded ? `<div class="muted"><b>Help:</b> ${esc(meta.helpNeeded)}</div>` : ""}
                ${meta.history.length ? `<details class="sg-hist" style="margin-top:4px"><summary>Past months (${meta.history.length})</summary>${meta.history.map((h) => `<div class="small muted">${esc(h.month)} (${esc(sgStatusObj(h.status).label)}): ${esc(sgSummarizeGoals(h.goals, 160))}</div>`).join("")}</details>` : ""}
              ` : `<span class="muted">Not set yet</span>`}</td>
              <td>${gl ? `<select class="sg-status" data-gid="${esc(gl.id)}" aria-label="Assessment status for ${esc(st.FullName)}">${SG_STATUSES.map((s) => `<option value="${esc(s.key)}" ${meta.status === s.key ? "selected" : ""}>${esc(s.label)}</option>`).join("")}</select>` : ""}</td>
              <td>${gl ? `<textarea class="fb" data-gid="${esc(gl.id)}" rows="2" maxlength="${PD().feedbackMax}" placeholder="One-line coaching note…">${esc(gl.f.TeacherFeedback || "")}</textarea>` : ""}</td>
              <td class="rowstate"></td>
            </tr>`;
          }).join("")}
        </tbody></table></div></details>`).join("")}` : ""}
    ${overviewHtml}
    ${grades.length ? `
      <h3 style="margin-top:18px" id="pdeGradeHead">${grades.length > 1 ? `${esc(g)}: each Bobae` : "Grade overview"}</h3>
      <div class="row" style="margin-bottom:10px"><label style="max-width:160px"><span>Grade</span><select id="pdeGrade">${grades.map((x) => `<option ${x === g ? "selected" : ""}>${esc(x)}</option>`).join("")}</select></label>
        <span class="small muted" style="padding-bottom:8px">${subs.length ? `Core subjects: ${subs.map(esc).join(", ")}` : "No core subjects set for this grade yet (Setup → 7)."}</span></div>
      <div class="table-wrap"><table class="matrix"><thead><tr><th class="sticky">Bobae</th>${subs.map((s) => `<th class="center small">${esc(s)}</th>`).join("")}<th class="num">Set</th>${onBehalf ? "<th></th>" : ""}</tr></thead><tbody>
        ${roster.map((s) => {
          const n = subs.filter((x) => goalOf(s.f.Title, x)).length;
          return `<tr><td class="sticky"><b>${esc(s.f.CalledName || s.f.FullName)}</b></td>
            ${subs.map((x) => {
              const gl = goalOf(s.f.Title, x);
              const meta = gl ? parseGoalMeta(gl.f) : null;
              const stTag = meta && meta.status !== "pending" ? ` · ${sgStatusObj(meta.status).label}` : "";
              return `<td class="cell ${gl ? "" : "missing"}" title="${gl ? esc((gl.f.Goal || "") + " — " + (meta.cleanPlan || "") + stTag) : "Not set"}">${gl ? (blank(gl.f.TargetScore) ? "✓" : esc(gl.f.TargetScore) + "%") : "·"}</td>`;
            }).join("")}
            <td class="num">${n}/${subs.length}</td>${onBehalf ? `<td><button class="btn small" data-enter="${esc(s.f.Title)}">Enter goals</button></td>` : ""}</tr>`;
        }).join("") || `<tr><td class="muted" colspan="${subs.length + 2}">No Bobaes.</td></tr>`}
      </tbody></table></div>
      <div id="enterBox"></div>
      ${cvAdvisorPanelHtml(g, roster, canAdvise(g) || isAdmin())}` : ""}
    ${sgRenderAwardHintsPanel(awardScopeGrades)}
    ${!teach.length && !grades.length ? `<p class="muted">Goals appear here for the classes you teach.</p>` : ""}`;

  const saveAssessRow = async (tr) => {
    const gid = tr.dataset.gid;
    const goalRow = S.pde.goals.find((x) => x.id === gid);
    if (!goalRow) return;
    const stEl = $(".rowstate", tr);
    const statusSel = $(".sg-status", tr);
    const fbTa = $(".fb", tr);
    stEl.className = "rowstate"; stEl.textContent = "Saving…";
    try {
      await sgSaveTeacherAssessment(goalRow, statusSel ? statusSel.value : "pending", fbTa ? fbTa.value : "");
      stEl.textContent = "Saved ✓";
    } catch (e) {
      stEl.className = "rowstate err"; stEl.textContent = "Not saved"; stEl.title = e.message;
    }
  };
  $$(".fb", box).forEach((ta) => { ta.onchange = () => saveAssessRow(ta.closest("tr")); });
  $$(".sg-status", box).forEach((sel) => { sel.onchange = () => saveAssessRow(sel.closest("tr")); });

  sgBindAwardHints(box, awardScopeGrades, () => { viewPdeGoals(box); flash("ok", "Added selected PDE goal awards to the official Awards list."); });

  cvBindAdvisorPanel(box, g, roster, () => viewPdeGoals(box));
  const gs = $("#pdeGrade", box); if (gs) gs.onchange = (e) => { S.pdeGrade = e.target.value; render(); };
  const pa = $("#pdeAll", box); if (pa) pa.onclick = () => { S.pdeAllGrades = !S.pdeAllGrades; render(); };
  $$("[data-pgrade]", box).forEach((b) => (b.onclick = () => { S.pdeGrade = b.dataset.pgrade; render(); const h = $("#pdeGradeHead"); if (h) h.scrollIntoView({ behavior: "smooth" }); }));
  $$("[data-enter]", box).forEach((b) => (b.onclick = () => {
    const st = studentById(b.dataset.enter).f;
    const drawEnter = () => {
      $("#enterBox", box).innerHTML = `<h3 style="margin-top:16px">Goals for ${esc(st.CalledName || st.FullName)} (entered by you as advisor)</h3>
        <div class="sg-grid">${subs.map((x) => goalCard(st, x, "advisor")).join("")}</div>
        ${cvBobaeCardHtml(st, "advisor")}`;
      bindGoalCards($("#enterBox", box), "Advisor: " + S.meName, drawEnter);
      cvBindBobaeCard($("#enterBox", box), "Advisor: " + S.meName, drawEnter);
    };
    drawEnter();
    $("#enterBox", box).scrollIntoView({ behavior: "smooth" });
  }));
}

// ── Behaviour cards (yellow / green) & Award Mapping ──────────
// Policy: Level 2 = 1 yellow card · Level 3 = 3 (HOD/leadership) · Level 4 = 5 (Principal/VP).
// Green = one positive card (or batch count). Advisor Final totals override individual logs for that card type.
const isFinalSummary = (c) => Boolean(c && /^Final semester total\b/i.test(String(c.f.Reason || "").trim()));
function cardCountOf(c) {
  if (!c || !c.f) return 0;
  if (!blank(c.f.CardCount) && Number.isFinite(Number(c.f.CardCount))) return Math.max(0, Math.round(Number(c.f.CardCount)));
  const m = String(c.f.Reason || "").match(/\[(?:Total|Count):\s*(\d+)\]/i);
  if (m) return Math.max(0, Number(m[1]));
  return c.f.CardType === "Yellow" ? (Number(c.f.Level) || 1) : 1;
}
function finalSummaryOf(sid, type) {
  const rows = S.pde.cards.filter((c) => c.f.StudentID === sid && c.f.CardType === type && isFinalSummary(c));
  if (!rows.length) return null;
  return rows.sort((a, b) => String(b.modified || "").localeCompare(String(a.modified || "")) || Number(b.id) - Number(a.id))[0];
}
function loggedTotalOf(sid, type) {
  return S.pde.cards.filter((c) => c.f.StudentID === sid && c.f.CardType === type && !isFinalSummary(c)).reduce((t, c) => t + cardCountOf(c), 0);
}
function totalCardsOf(sid, type) {
  const fin = finalSummaryOf(sid, type);
  return fin ? cardCountOf(fin) : loggedTotalOf(sid, type);
}
const yellowTotal = (sid) => totalCardsOf(sid, "Yellow");
const greenTotal = (sid) => totalCardsOf(sid, "Green");
const hasFinalTotal = (sid) => Boolean(finalSummaryOf(sid, "Green") || finalSummaryOf(sid, "Yellow"));
const cardMalpractice = (sid) => S.pde.cards.some((c) => c.f.StudentID === sid && c.f.CardType === "Yellow" && !isFinalSummary(c) && (Number(c.f.Level) || 1) >= 5);

const greenTiersList = () => [...(PD().greenTiers || [])].sort((a, b) => a.min - b.min);
const greenTierObj = (n) => {
  const list = greenTiersList();
  for (let i = list.length - 1; i >= 0; i--) if (n >= list[i].min) return list[i];
  return null;
};
const greenTier = (n) => greenTierObj(n)?.tier || null;
const greenNext = (n) => { const x = greenTiersList().find((t) => n < t.min); return x ? [x.min, x.tier] : null; };

const tokenRules = () => PD().tokenRules || {
  deductPerYellow: 1.5,
  tiers: [
    { min: 100, tier: "Gold", award: "English Token Award (Gold)" },
    { min: 98.01, tier: "Silver", award: "English Token Award (Silver)" },
    { min: 95.01, tier: "Bronze", award: "English Token Award (Bronze)" },
  ],
};
const tokenScoreFor = (y) => {
  const step = Number(tokenRules().deductPerYellow) || 1.5;
  return Math.max(0, Math.round((100 - Math.max(0, Number(y) || 0) * step) * 10) / 10);
};
const tokenTierObj = (y) => {
  const score = tokenScoreFor(y);
  const tiers = [...(tokenRules().tiers || [])].sort((a, b) => b.min - a.min);
  return tiers.find((t) => score >= t.min) || null;
};
const tokenTierFor = (y) => tokenTierObj(y)?.tier || null;

const cardFlags = (sid) => {
  const y = yellowTotal(sid), g = greenTotal(sid), out = [];
  if (cardMalpractice(sid)) out.push(`<span class="badge bad" title="A level 4 offence (5 yellow cards) this semester">Academic awards blocked</span>`);
  if (y >= 1) out.push(`<span class="badge warn" title="${y} yellow card(s) this semester">Excellent Behaviour: no</span>`);
  const gt = greenTier(g), nx = greenNext(g);
  out.push(gt ? `<span class="badge ok">Green: ${esc(gt)} (${g})</span>` : `<span class="badge">${g} green${nx ? ` · next ${nx[0]}` : ""}</span>`);
  const ts = tokenScoreFor(y), tt = tokenTierFor(y);
  out.push(tt ? `<span class="badge info">Token: ${esc(tt)} (${ts}%)</span>` : `<span class="badge">Token: ${ts}%</span>`);
  return out.join(" ");
};

// Share one card row with its bobae (read), keeping the list grants (owners + staff).
async function shareCardWithStudent(itemId, email) {
  if (!email) return;
  try {
    const api = (m, p, b, h) => spAt(S.pde.siteUrl, m, p, b, h);
    const u = await api("POST", "web/ensureuser", { logonName: claims(lc(email)) });
    const roles = (await api("GET", "web/roledefinitions?$select=Id,RoleTypeKind")).value;
    const rid = roles.find((r) => r.RoleTypeKind === 2).Id;
    const base = `web/lists(guid'${S.pde.lists[PD().lists.cards].id}')/items(${itemId})`;
    await api("POST", `${base}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)`);
    await api("POST", `${base}/roleassignments/addroleassignment(principalid=${u.Id},roledefid=${rid})`);
  } catch (_) { /* card still exists; non-fatal if student share fails */ }
}

// Resilient batch write for PDE Cards: sends CardCount, and if SharePoint hasn't added the CardCount column yet
// (HTTP 400 mentioning CardCount), automatically retries without CardCount (Reason preserves [Total: N] / [Count: N]).
async function saveCardsBatch(reqs) {
  if (!reqs.length) return [];
  const res = await batch(reqs);
  const retryIdx = [];
  for (let i = 0; i < res.length; i++) {
    const r = res[i];
    const msg = String(r?.body?.error?.message || "");
    if (r && r.status === 400 && /CardCount/i.test(msg)) retryIdx.push(i);
  }
  if (!retryIdx.length) return res;
  const fallbackReqs = retryIdx.map((i) => {
    const orig = reqs[i];
    if (orig.body && orig.body.fields) {
      const { CardCount: _drop, ...rest } = orig.body.fields;
      return { ...orig, body: { fields: rest } };
    }
    const { CardCount: _drop, ...rest } = orig.body || {};
    return { ...orig, body: rest };
  });
  const retryRes = await batch(fallbackReqs);
  retryIdx.forEach((origIdx, k) => { res[origIdx] = retryRes[k]; });
  return res;
}

const cleanCardReason = (r) => String(r || "").replace(/\s*\[(?:Total|Count):\s*\d+\]\s*/ig, " ").trim();

const myCardsHtml = (sid) => {
  const cs = S.pde.cards.filter((c) => c.f.StudentID === sid).sort((a, b) => String(b.f.CardDate || "").localeCompare(String(a.f.CardDate || "")));
  const y = yellowTotal(sid), g = greenTotal(sid);
  return `<div class="card" style="margin-top:16px"><h3>My behaviour cards this semester</h3>
    <p class="small">${cs.length ? `Yellow: <b>${y}</b> · Green: <b>${g}</b> · Token score: <b>${tokenScoreFor(y)}%</b>` : "No cards this semester."}</p>
    ${cs.length ? `<div class="table-wrap"><table><thead><tr><th>Date</th><th>Card</th><th class="num">Count</th><th>Reason</th></tr></thead><tbody>
      ${cs.map((c) => `<tr><td class="small">${esc(String(c.f.CardDate || "").slice(0, 10))}</td><td>${c.f.CardType === "Yellow" ? "🟨 Yellow" : "🟩 Green"}</td><td class="num">${cardCountOf(c)}</td><td class="small">${esc(cleanCardReason(c.f.Reason))}</td></tr>`).join("")}
    </tbody></table></div>` : ""}</div>`;
};

// Match a catalogue row for Green Card Award / English Token Award / Excellent Behaviour
function findCatalogueAward(name, categoryHints = []) {
  const pool = (S.catalogueAll && S.catalogueAll.length ? S.catalogueAll : S.catalogue) || [];
  const exact = pool.find((c) => lc(c.f.Title) === lc(name));
  if (exact) return { AwardName: exact.f.Title, Category: exact.f.Category, CertificateType: exact.f.CertificateType || "Certificate of Recognition" };
  // Fuzzy match by keywords inside parentheses + base name
  const m = String(name).match(/^(.+?)\s*\((.+?)\)$/);
  if (m) {
    const base = lc(m[1]), lvl = lc(m[2]);
    const hit = pool.find((c) => lc(c.f.Title).includes(lvl) && (lc(c.f.Title).includes(base.split(" ")[0]) || categoryHints.some((h) => lc(c.f.Category).includes(lc(h)))));
    if (hit) return { AwardName: hit.f.Title, Category: hit.f.Category, CertificateType: hit.f.CertificateType || "Certificate of Recognition" };
  }
  const catHit = pool.find((c) => categoryHints.some((h) => lc(c.f.Title).includes(lc(h)) || lc(c.f.Category).includes(lc(h))));
  return { AwardName: name, Category: catHit?.f.Category || categoryHints[0] || "Behaviour", CertificateType: catHit?.f.CertificateType || "Certificate of Recognition" };
}

function eligibleBehaviourAwardsFor(grade) {
  const roster = rosterFor(grade);
  const normName = (s) => lc(s).replace(/\s*\(midterm\)\s*$/, "");
  const out = [];
  for (const s of roster) {
    const f = s.f, sid = f.Title;
    const gTot = greenTotal(sid), yTot = yellowTotal(sid), mal = cardMalpractice(sid);
    const items = [];
    const gt = greenTierObj(gTot);
    if (gt) {
      const cat = findCatalogueAward(gt.award, ["Green Cards", "Green Card"]);
      items.push({ ...cat, why: `${gTot} green cards (${gt.tier})` });
    }
    const tt = tokenTierObj(yTot);
    if (tt && !mal) {
      const cat = findCatalogueAward(tt.award, ["English Token", "Token"]);
      items.push({ ...cat, why: `${tokenScoreFor(yTot)}% token (${yTot} yellow)` });
    }
    if (yTot === 0 && !mal) {
      const cat = findCatalogueAward("Excellent Behaviour", ["Excellent Behaviour", "Behaviour"]);
      items.push({ ...cat, why: "0 yellow cards this semester" });
    }
    for (const it of items) {
      const exists = S.awards.find((a) => a.f.StudentID === sid && normName(a.f.AwardName) === normName(it.AwardName));
      out.push({ sid, st: f, ...it, exists });
    }
  }
  return out;
}

// ── Staff view: Visual Behaviour Card Studio (inside the PDE tab) ──
function viewPdeCards(box) {
  if (S.pde.loading && !S.pde.loaded) {
    box.innerHTML = `<div class="card"><p class="small muted" style="margin:0">Loading behaviour cards…</p></div>`;
    return;
  }
  if (!S.pde.loaded || !S.pde.lists[PD().lists.cards]) {
    box.innerHTML = notice("warn", isAdmin()
      ? `The cards list isn't set up yet${S.pde.err ? ` (${esc(S.pde.err.message)})` : ""}. Use <b>Setup → 7 · PDE site → Create the PDE lists</b> to add it, then run <b>Sync bobaes and apply permissions</b> again.`
      : "Behaviour cards aren't open yet.");
    return;
  }
  const grades = P().grades.filter((g) => rosterFor(g).length);
  if (!S.pdeCardGrade || !grades.includes(S.pdeCardGrade)) {
    S.pdeCardGrade = advisorGrades().find((x) => grades.includes(x)) || viewGrades().find((x) => grades.includes(x)) || grades[0] || "";
  }
  const g = S.pdeCardGrade;
  const fullRoster = g ? rosterFor(g) : [];
  const canFinal = Boolean(g && (canAdvise(g) || isAdmin()));
  if (!canFinal && S.pdeCardMode === "final") S.pdeCardMode = "picker";
  const mode = S.pdeCardMode === "final" ? "final" : "picker";
  const today = new Date().toISOString().slice(0, 10);
  const F = S.pdeCardForm;
  if (!F.date) F.date = today;
  const q = lc(S.pdeCardSearch);
  const shownRoster = fullRoster.filter((s) => !q || lc(s.f.FullName + " " + (s.f.CalledName || "") + " " + s.f.Title).includes(q));
  const gradeCards = S.pde.cards.filter((c) => c.f.Grade === g).sort((a, b) => String(b.f.CardDate || "").localeCompare(String(a.f.CardDate || "")) || Number(b.id) - Number(a.id));
  const tr = tokenRules();

  const headerHtml = `
    <div class="pde-dash-head">
      <div>
        <h2 style="margin:0">Behaviour cards</h2>
        <p class="small muted" style="margin:3px 0 0">${esc(termLabel())} · Yellow Level 2 = 1 · Level 3 = 3 (HOD/leadership) · Level 4 = 5 (Principal/VP) · Token rule: −${esc(tr.deductPerYellow)}% per yellow card</p>
      </div>
      <div class="pde-controls">
        <select id="cardGrade" aria-label="Grade" style="width:auto;min-width:110px">${grades.map((x) => `<option value="${esc(x)}" ${x === g ? "selected" : ""}>${esc(x)}</option>`).join("")}</select>
        ${canFinal ? `
          <div class="flow-seg" role="tablist" aria-label="Card entry mode">
            <button type="button" role="tab" data-cmode="picker" aria-selected="${mode === "picker"}">Visual picker</button>
            <button type="button" role="tab" data-cmode="final" aria-selected="${mode === "final"}">Final totals (Advisor)</button>
          </div>` : `<span class="small muted">Advisor for ${esc(g)}: ${esc(advisorName(g) || "–")}</span>`}
      </div>
    </div>
    <div id="flash"></div>`;

  if (mode === "picker") {
    const isY = F.type === "Yellow";
    const greenPresets = ["English speaking", "Helping a classmate", "Class leadership", "Tidy classroom", "Outstanding effort"];
    const yellowPresets = ["Speaking Korean outside safe area", "Late to class", "Incomplete homework", "Classroom disruption"];
    box.innerHTML = `${headerHtml}
      <div class="two-col">
        <div>
          <div class="row" style="margin-bottom:10px;align-items:center">
            <label style="flex:1;min-width:170px;margin:0"><span class="small">Search ${esc(g)} bobaes</span><input id="cardSearch" value="${esc(S.pdeCardSearch)}" placeholder="Name or ID…"></label>
            <button type="button" class="btn small" id="cardAllBtn" style="margin-top:16px">Select all shown</button>
            <button type="button" class="btn small" id="cardClearBtn" style="margin-top:16px">Clear</button>
          </div>
          <div class="student-grid">
            ${shownRoster.map((s) => {
              const f = s.f, id = f.Title, sel = S.pdeCardSel.has(id);
              const gt = greenTotal(id), yt = yellowTotal(id), mal = cardMalpractice(id), fin = hasFinalTotal(id);
              return `<button type="button" class="stu ${sel ? "sel" : ""}" data-csid="${esc(id)}">
                ${photo(id, 46)}
                <div style="min-width:0;flex:1">
                  <div class="n">${esc(f.CalledName || f.FullName)}</div>
                  <div class="m">${esc(f.FullName)}</div>
                  <div class="stu-card-counts">
                    <span class="cg">G: ${gt}</span>
                    <span class="${mal ? "cb" : yt ? "cy" : ""}">Y: ${yt}${mal ? " · L4" : ""}</span>
                    ${fin ? `<span title="Final semester total saved by advisor">Final</span>` : ""}
                  </div>
                </div>
                <span class="tick">✓</span>
              </button>`;
            }).join("") || `<p class="muted small">No bobaes match.</p>`}
          </div>
        </div>
        <div class="card award-panel" style="margin:0">
          <div class="row" style="justify-content:space-between;align-items:center;margin-bottom:8px">
            <h3 style="margin:0">Issue behaviour card</h3>
            <div class="flow-seg" role="group" aria-label="Card type">
              <button type="button" data-ctype="Green" aria-pressed="${!isY}">Green</button>
              <button type="button" data-ctype="Yellow" aria-pressed="${isY}">Yellow</button>
            </div>
          </div>
          <p class="small muted" id="cardSelText" style="margin:0 0 10px"></p>
          ${!isY ? `
            <label><span>Number of Green Cards per selected bobae</span>
              <input id="cfCount" type="number" min="1" max="50" value="${esc(F.count || 1)}" style="max-width:120px">
            </label>
            <div class="pde-presets" aria-label="Quick count">
              <button type="button" data-cnum="1">+1</button>
              <button type="button" data-cnum="2">+2</button>
              <button type="button" data-cnum="5">+5</button>
              <button type="button" data-cnum="10">+10</button>
            </div>
          ` : `
            <label><span>Offence level (school policy)</span>
              <select id="cfLevel">
                <option value="1" ${Number(F.level) === 1 ? "selected" : ""}>Level 2 — 1 yellow card</option>
                <option value="3" ${Number(F.level) === 3 ? "selected" : ""}>Level 3 — 3 yellow cards (HOD / leadership)</option>
                <option value="5" ${Number(F.level) === 5 ? "selected" : ""}>Level 4 — 5 yellow cards (Principal / VP)</option>
              </select>
            </label>
          `}
          <label style="margin-top:10px"><span>Reason ${isY ? "(required)" : "(optional)"}</span>
            <input id="cfReason" maxlength="200" value="${esc(F.reason || "")}" placeholder="${isY ? "e.g. Speaking Korean outside safe area" : "e.g. Helped tidy the classroom"}">
          </label>
          <div class="pde-presets" aria-label="Quick reasons">
            ${(isY ? yellowPresets : greenPresets).map((p) => `<button type="button" data-cpreset="${esc(p)}">${esc(p)}</button>`).join("")}
          </div>
          <label style="margin-top:10px"><span>Date</span><input type="date" id="cfDate" value="${esc(F.date)}"></label>
          <p style="margin:12px 0 0;display:flex;align-items:center;gap:10px;flex-wrap:wrap">
            <button type="button" class="btn primary" id="cfSave" disabled>Save cards</button>
            <span class="small muted" id="cfState"></span>
          </p>
        </div>
      </div>

      <div class="pde-watch-head" style="margin-top:22px">
        <h3>Recent cards in ${esc(g)} <span class="small muted">(${gradeCards.length} entries this semester)</span></h3>
      </div>
      <div class="table-wrap"><table>
        <thead><tr><th>Date</th><th>Bobae</th><th>Card</th><th class="num">Count</th><th>Reason</th><th>Logged by</th><th></th></tr></thead>
        <tbody>${gradeCards.slice(0, 40).map((c) => {
          const canDel = c.by === S.me || isAdmin() || canAdvise(g);
          const isFin = isFinalSummary(c);
          return `<tr>
            <td class="small">${esc(String(c.f.CardDate || "").slice(0, 10))}</td>
            <td><b>${esc(c.f.CalledName || c.f.FullName)}</b></td>
            <td class="small">${c.f.CardType === "Yellow" ? "🟨 Yellow" : "🟩 Green"}${isFin ? ` · <b>Final</b>` : ""}</td>
            <td class="num">${cardCountOf(c)}</td>
            <td class="small">${esc(cleanCardReason(c.f.Reason))}</td>
            <td class="small muted">${esc(c.f.IssuedBy || c.byName || "")}</td>
            <td>${canDel ? `<button type="button" class="btn small danger" data-cdel="${esc(c.id)}">Delete</button>` : ""}</td>
          </tr>`;
        }).join("") || `<tr><td colspan="7" class="muted">No cards logged for ${esc(g)} yet.</td></tr>`}</tbody>
      </table></div>`;

    const updPicker = () => {
      const n = S.pdeCardSel.size;
      const names = [...S.pdeCardSel].map((id) => studentById(id)?.f.CalledName || id);
      $("#cardSelText", box).textContent = n ? `${n} selected: ${names.slice(0, 5).join(", ")}${n > 5 ? "…" : ""}` : "Select one or more bobaes on the left.";
      const reasonOk = !isY || $("#cfReason", box).value.trim().length > 0;
      const countOk = isY || (Number($("#cfCount", box)?.value) >= 1 && Number($("#cfCount", box)?.value) <= 50);
      const saveBtn = $("#cfSave", box);
      saveBtn.disabled = !(n > 0 && reasonOk && countOk);
      saveBtn.textContent = n > 0
        ? `Save ${isY ? `Yellow (×${$("#cfLevel", box).value})` : `${Number($("#cfCount", box).value) || 1} Green`} for ${n} bobae${n === 1 ? "" : "s"}`
        : "Save cards";
    };
    const search = $("#cardSearch", box);
    search.oninput = () => { S.pdeCardSearch = search.value; const pos = search.selectionStart; viewPdeCards(box); const s2 = $("#cardSearch", box); if (s2) { s2.focus(); s2.setSelectionRange(pos, pos); } };
    $("#cardAllBtn", box).onclick = () => { shownRoster.forEach((s) => S.pdeCardSel.add(s.f.Title)); viewPdeCards(box); };
    $("#cardClearBtn", box).onclick = () => { S.pdeCardSel.clear(); viewPdeCards(box); };
    $$("[data-csid]", box).forEach((b) => (b.onclick = () => {
      const id = b.dataset.csid;
      S.pdeCardSel.has(id) ? S.pdeCardSel.delete(id) : S.pdeCardSel.add(id);
      b.classList.toggle("sel", S.pdeCardSel.has(id));
      updPicker();
    }));
    $$("[data-ctype]", box).forEach((b) => (b.onclick = () => { F.type = b.dataset.ctype; viewPdeCards(box); }));
    $$("[data-cnum]", box).forEach((b) => (b.onclick = () => { F.count = Number(b.dataset.cnum); $("#cfCount", box).value = F.count; updPicker(); }));
    $$("[data-cpreset]", box).forEach((b) => (b.onclick = () => { F.reason = b.dataset.cpreset; $("#cfReason", box).value = F.reason; updPicker(); }));
    const cntEl = $("#cfCount", box); if (cntEl) cntEl.oninput = () => { F.count = Math.max(1, Math.min(50, Math.round(Number(cntEl.value) || 1))); updPicker(); };
    const lvlEl = $("#cfLevel", box); if (lvlEl) lvlEl.onchange = () => { F.level = Number(lvlEl.value); updPicker(); };
    $("#cfReason", box).oninput = (e) => { F.reason = e.target.value; updPicker(); };
    $("#cfDate", box).onchange = (e) => { F.date = e.target.value; };
    $("#cfSave", box).onclick = async () => {
      const btn = $("#cfSave", box), state = $("#cfState", box);
      const ids = [...S.pdeCardSel]; if (!ids.length) return;
      const reasonRaw = $("#cfReason", box).value.trim();
      if (isY && !reasonRaw) { state.textContent = "Please write a short reason for a yellow card."; return; }
      const count = isY ? Number($("#cfLevel", box).value) : Math.max(1, Math.min(50, Math.round(Number($("#cfCount", box).value) || 1)));
      const reasonStored = !isY && count > 1
        ? `${reasonRaw || "Green card"} [Count: ${count}]`
        : (reasonRaw || "Green card");
      const dateVal = $("#cfDate", box).value || today;
      btn.disabled = true; state.textContent = `Saving for ${ids.length} bobae${ids.length === 1 ? "" : "s"}…`;
      const url = pdeItems("cards");
      const reqs = ids.map((id) => {
        const st = studentById(id).f;
        return {
          method: "POST",
          url,
          body: {
            fields: {
              StudentID: st.Title, Email: lc(st.Email || ""), FullName: st.FullName, CalledName: st.CalledName || "",
              Grade: st.Grade, CardType: F.type, Level: isY ? count : 1, CardCount: count,
              Reason: reasonStored, CardDate: dateVal, IssuedBy: S.meName, ...term(),
            },
          },
        };
      });
      try {
        const res = await saveCardsBatch(reqs);
        const bad = batchFailures(res);
        // Share newly created items with their students in the background (non-blocking)
        res.forEach((r, idx) => {
          const itemId = r?.body?.id;
          const st = studentById(ids[idx])?.f;
          if (itemId && st?.Email) shareCardWithStudent(itemId, st.Email);
        });
        S.pde.cards = (await pdeRead("cards")).filter((x) => inTerm(x.f));
        S.pdeCardSel.clear(); F.reason = "";
        viewPdeCards(box);
        if (bad.length) flash("error", `${bad.length} card(s) could not be saved: ${bad[0]?.body?.error?.message || ""}`);
        else flash("ok", `Saved ${F.type} card${count > 1 ? ` (×${count})` : ""} for ${ids.length} bobae${ids.length === 1 ? "" : "s"}.`);
      } catch (e) {
        state.textContent = "Not saved: " + e.message;
        btn.disabled = false;
      }
    };
    $$("[data-cdel]", box).forEach((b) => (b.onclick = async () => {
      if (!confirm("Delete this behaviour card entry?")) return;
      try {
        await graph("DELETE", `${pdeItems("cards")}/${b.dataset.cdel}`);
        S.pde.cards = S.pde.cards.filter((c) => c.id !== b.dataset.cdel);
        viewPdeCards(box);
        flash("ok", "Card entry deleted.");
      } catch (e) { flash("error", e.message); }
    }));
    updPicker();
  } else {
    // ── Mode 2: Advisor Final Semester Totals Form ──────────────
    const rowData = fullRoster.map((s) => {
      const f = s.f, sid = f.Title;
      return {
        sid, f,
        logG: loggedTotalOf(sid, "Green"), logY: loggedTotalOf(sid, "Yellow"),
        curG: greenTotal(sid), curY: yellowTotal(sid),
        finG: finalSummaryOf(sid, "Green"), finY: finalSummaryOf(sid, "Yellow"),
        mal: cardMalpractice(sid),
      };
    });
    const renderEligibility = (gVal, yVal, mal) => {
      const gt = greenTierObj(gVal);
      const ts = tokenScoreFor(yVal), tt = tokenTierObj(yVal);
      return {
        green: gt ? `<span class="badge ok">${esc(gt.tier)} (${gVal})</span>` : `<span class="muted small">–</span>`,
        token: tt && !mal ? `<span class="badge info">${esc(tt.tier)} (${ts}%)</span>` : `<span class="muted small">${ts}%</span>`,
        beh: mal ? `<span class="badge bad">L4 block</span>` : yVal === 0 ? `<span class="badge ok">Excellent</span>` : `<span class="muted small">No (${yVal} Y)</span>`,
      };
    };
    box.innerHTML = `${headerHtml}
      ${isMidterm() ? notice("", `<b>Note:</b> The portal is currently in <b>Midterm</b>. Advisors can enter or test final semester totals here, and official Green Card / English Token / Excellent Behaviour awards are normally created at <b>Final</b>.`) : ""}
      <div class="card" style="margin-bottom:14px">
        <div class="row" style="justify-content:space-between;align-items:center">
          <div>
            <h3 style="margin:0">Advisor Final Semester Totals — ${esc(g)}</h3>
            <p class="small muted" style="margin:4px 0 0">Enter each bobae's final Green and Yellow card totals for ${esc(P().semester)} ${esc(P().academicYear)}. Only changed rows are saved. Token score deducts ${esc(tr.deductPerYellow)}% per yellow card.</p>
          </div>
          <div class="row" style="gap:8px;align-items:center">
            <button type="button" class="btn primary" id="finSave" disabled>Save Final Totals</button>
            <button type="button" class="btn" id="finReviewAwards">Review &amp; create eligible awards</button>
          </div>
        </div>
        <p class="small muted" id="finState" style="margin:8px 0 0"></p>
      </div>
      <div class="table-wrap"><table>
        <thead><tr>
          <th>Bobae</th>
          <th class="small">Logged (G / Y)</th>
          <th class="num">Final Green</th>
          <th class="num">Final Yellow</th>
          <th>Green Award</th>
          <th>English Token</th>
          <th>Behaviour</th>
        </tr></thead>
        <tbody>
          ${rowData.map((r) => {
            const el = renderEligibility(r.curG, r.curY, r.mal);
            return `<tr class="pde-final-row" data-fsid="${esc(r.sid)}" data-initg="${r.curG}" data-inity="${r.curY}" data-mal="${r.mal ? "1" : "0"}">
              <td><div class="who-cell">${photo(r.sid, 32)}<div><b>${esc(r.f.CalledName || r.f.FullName)}</b><div class="small muted">${esc(r.f.FullName)}</div></div></div></td>
              <td class="small muted" style="font-variant-numeric:tabular-nums">G: ${r.logG} · Y: ${r.logY}${r.finG || r.finY ? ` <b>(Final set)</b>` : ""}</td>
              <td class="num"><input type="number" min="0" max="500" class="pde-final-input fin-g" value="${r.curG}"></td>
              <td class="num"><input type="number" min="0" max="500" class="pde-final-input fin-y" value="${r.curY}"></td>
              <td class="fin-eg">${el.green}</td>
              <td class="fin-et">${el.token}</td>
              <td class="fin-eb">${el.beh}</td>
            </tr>`;
          }).join("")}
        </tbody>
      </table></div>
      <div id="finAwardsBox"></div>`;

    const dirtyRows = () => $$(".pde-final-row", box).filter((trEl) => {
      const gNow = Math.max(0, Math.round(Number($(".fin-g", trEl).value) || 0));
      const yNow = Math.max(0, Math.round(Number($(".fin-y", trEl).value) || 0));
      return gNow !== Number(trEl.dataset.initg) || yNow !== Number(trEl.dataset.inity);
    });
    const updFinalState = () => {
      const d = dirtyRows();
      const btn = $("#finSave", box);
      btn.disabled = d.length === 0;
      btn.textContent = d.length ? `Save Final Totals (${d.length} changed)` : "Save Final Totals";
    };
    $$(".pde-final-row", box).forEach((trEl) => {
      const sync = () => {
        const gVal = Math.max(0, Math.min(500, Math.round(Number($(".fin-g", trEl).value) || 0)));
        const yVal = Math.max(0, Math.min(500, Math.round(Number($(".fin-y", trEl).value) || 0)));
        const el = renderEligibility(gVal, yVal, trEl.dataset.mal === "1");
        $(".fin-eg", trEl).innerHTML = el.green;
        $(".fin-et", trEl).innerHTML = el.token;
        $(".fin-eb", trEl).innerHTML = el.beh;
        const isDirty = gVal !== Number(trEl.dataset.initg) || yVal !== Number(trEl.dataset.inity);
        trEl.classList.toggle("dirty", isDirty);
        updFinalState();
      };
      $(".fin-g", trEl).oninput = sync;
      $(".fin-y", trEl).oninput = sync;
    });

    $("#finSave", box).onclick = async () => {
      const changed = dirtyRows(); if (!changed.length) return;
      const btn = $("#finSave", box), state = $("#finState", box);
      btn.disabled = true; state.textContent = `Saving final totals for ${changed.length} bobae${changed.length === 1 ? "" : "s"}…`;
      const url = pdeItems("cards"), reqs = [], shareAfter = [];
      for (const trEl of changed) {
        const sid = trEl.dataset.fsid, st = studentById(sid).f;
        const gVal = Math.max(0, Math.min(500, Math.round(Number($(".fin-g", trEl).value) || 0)));
        const yVal = Math.max(0, Math.min(500, Math.round(Number($(".fin-y", trEl).value) || 0)));
        const initG = Number(trEl.dataset.initg), initY = Number(trEl.dataset.inity);
        const upsertType = (type, val) => {
          const existing = finalSummaryOf(sid, type);
          const fields = {
            CardType: type, Level: Math.min(10, val), CardCount: val,
            Reason: `Final semester total [Total: ${val}]`,
            CardDate: today, IssuedBy: S.meName, ...term(),
          };
          if (existing) {
            reqs.push({ method: "PATCH", url: `${url}/${existing.id}/fields`, body: fields });
          } else {
            reqs.push({
              method: "POST", url,
              body: { fields: { StudentID: st.Title, Email: lc(st.Email || ""), FullName: st.FullName, CalledName: st.CalledName || "", Grade: st.Grade, ...fields } },
            });
            shareAfter.push({ reqIdx: reqs.length - 1, email: st.Email });
          }
        };
        if (gVal !== initG) upsertType("Green", gVal);
        if (yVal !== initY) upsertType("Yellow", yVal);
      }
      try {
        const res = await saveCardsBatch(reqs);
        const bad = batchFailures(res);
        shareAfter.forEach(({ reqIdx, email }) => {
          const itemId = res[reqIdx]?.body?.id;
          if (itemId && email) shareCardWithStudent(itemId, email);
        });
        S.pde.cards = (await pdeRead("cards")).filter((x) => inTerm(x.f));
        viewPdeCards(box);
        if (bad.length) flash("error", `${bad.length} update(s) failed: ${bad[0]?.body?.error?.message || ""}`);
        else flash("ok", `Saved final semester totals for ${changed.length} bobae${changed.length === 1 ? "" : "s"}.`);
      } catch (e) {
        state.textContent = "Not saved: " + e.message;
        btn.disabled = false;
      }
    };

    $("#finReviewAwards", box).onclick = () => {
      if (dirtyRows().length && !confirm("You have unsaved final total changes. Save them first, or review using the currently saved totals?")) return;
      const items = eligibleBehaviourAwardsFor(g);
      const missing = items.filter((x) => !x.exists);
      const abox = $("#finAwardsBox", box);
      abox.innerHTML = `<div class="card" style="margin-top:16px">
        <div class="row" style="justify-content:space-between;align-items:center">
          <div>
            <h3 style="margin:0">Eligible Awards Preview — ${esc(g)}</h3>
            <p class="small muted" style="margin:3px 0 0">${missing.length} new award${missing.length === 1 ? "" : "s"} ready to create · ${items.length - missing.length} already in the Awards list. Nothing is written until you confirm below.</p>
          </div>
          <button type="button" class="btn small" id="finCloseAwards">Close</button>
        </div>
        ${items.length ? `
          <div class="table-wrap" style="margin-top:10px"><table>
            <thead><tr><th style="width:36px"><input type="checkbox" id="finAwAll" ${missing.length ? "checked" : ""}></th><th>Bobae</th><th>Award</th><th>Category</th><th>Based on</th><th>Status</th></tr></thead>
            <tbody>${items.map((it, idx) => `
              <tr>
                <td><input type="checkbox" class="fin-aw-cb" data-idx="${idx}" ${it.exists ? "disabled" : "checked"}></td>
                <td><b>${esc(it.st.CalledName || it.st.FullName)}</b></td>
                <td>${esc(it.AwardName)}</td>
                <td class="small muted">${esc(it.Category)}</td>
                <td class="small">${esc(it.why)}</td>
                <td class="small">${it.exists ? `<span class="badge ok">Already awarded</span>` : `<span class="badge info">New</span>`}</td>
              </tr>`).join("")}
            </tbody>
          </table></div>
          <p style="margin:12px 0 0;display:flex;align-items:center;gap:10px;flex-wrap:wrap">
            <button type="button" class="btn primary" id="finCreateAwards" ${missing.length ? "" : "disabled"}>Create ${missing.length} selected award${missing.length === 1 ? "" : "s"}</button>
            <span class="small muted" id="finAwState"></span>
          </p>
        ` : `<p class="small muted" style="margin-top:10px">No bobaes currently qualify for Green Card, English Token, or Excellent Behaviour awards.</p>`}
      </div>`;
      $("#finCloseAwards", abox).onclick = () => { abox.innerHTML = ""; };
      const allCb = $("#finAwAll", abox);
      const updAwBtn = () => {
        const chosen = $$(".fin-aw-cb:checked", abox).length;
        const b = $("#finCreateAwards", abox);
        if (b) { b.disabled = chosen === 0; b.textContent = `Create ${chosen} selected award${chosen === 1 ? "" : "s"}`; }
      };
      if (allCb) allCb.onchange = () => { $$(".fin-aw-cb:not(:disabled)", abox).forEach((c) => { c.checked = allCb.checked; }); updAwBtn(); };
      $$(".fin-aw-cb", abox).forEach((c) => (c.onchange = updAwBtn));
      const createBtn = $("#finCreateAwards", abox);
      if (createBtn) createBtn.onclick = async () => {
        const chosen = $$(".fin-aw-cb:checked", abox).map((c) => items[Number(c.dataset.idx)]);
        if (!chosen.length) return;
        createBtn.disabled = true;
        $("#finAwState", abox).textContent = `Creating ${chosen.length} award${chosen.length === 1 ? "" : "s"}…`;
        const url = itemsUrl(L.awards);
        const reqs = chosen.map((it) => ({
          method: "POST", url,
          body: {
            fields: {
              Title: it.sid, StudentID: it.sid, FullName: it.st.FullName, CalledName: it.st.CalledName || "",
              Grade: it.st.Grade, Category: it.Category, AwardName: it.AwardName, CertificateType: it.CertificateType,
              Points: "", ...term(), AwardDate: today + "T00:00:00Z", AwardedBy: S.meName,
              Detail: "", NoPrint: false, Printed: false,
            },
          },
        }));
        try {
          const res = await batch(reqs);
          const bad = batchFailures(res);
          await loadAwards();
          viewPdeCards(box);
          if (bad.length) flash("error", `${bad.length} award(s) could not be created: ${bad[0]?.body?.error?.message || ""}`);
          else flash("ok", `Created ${chosen.length} award${chosen.length === 1 ? "" : "s"} in the official Awards list.`);
        } catch (e) {
          $("#finAwState", abox).textContent = "Failed: " + e.message;
          createBtn.disabled = false;
        }
      };
      abox.scrollIntoView({ behavior: "smooth" });
    };
  }

  $("#cardGrade", box).onchange = (e) => { S.pdeCardGrade = e.target.value; S.pdeCardSel.clear(); viewPdeCards(box); };
  $$("[data-cmode]", box).forEach((b) => (b.onclick = () => { S.pdeCardMode = b.dataset.cmode; viewPdeCards(box); }));
}

// ── Visual Airtable-Style PDE Analytics Dashboard ────────────
// Shown on Leadership Dashboard (viewReview) and PDE → Analytics tab.
function pdeDivisionOf(g) {
  if (["G1", "G2", "G3", "G4", "G5"].includes(g)) return "primary";
  if (["G6", "G7", "G8"].includes(g)) return "middle";
  if (g === "ZSA") return "zsa";
  return "high";
}

function mountPdeAnalytics(box, opts = {}) {
  if (!box) return;
  const ctx = opts.context || "pde";
  if (S.pde.loading && !S.pde.loaded) {
    box.innerHTML = `<section class="pde-dash"><div class="card"><p class="small muted" style="margin:0">Loading PDE analytics…</p></div></section>`;
    return;
  }
  if (!S.pde.loaded) {
    box.innerHTML = ctx === "pde"
      ? notice("warn", isAdmin()
          ? `The PDE site isn't set up yet${S.pde.err ? ` (${esc(S.pde.err.message)})` : ""}. Use <b>Setup → 7 · PDE site</b>.`
          : "PDE analytics aren't open yet.")
      : "";
    return;
  }
  const scopeGrades = (isLeader() ? P().grades
    : headGrades().length ? headGrades()
    : deptCfg() ? deptCfg().grades
    : viewGrades()).filter((g) => rosterFor(g).length);
  if (!scopeGrades.length) {
    box.innerHTML = ctx === "pde" ? `<p class="muted">No grades with bobaes to display yet.</p>` : "";
    return;
  }

  const divDefs = [
    ["all", "All"],
    ["primary", "Primary"],
    ["middle", "Middle"],
    ["high", "High School"],
    ["zsa", "ZSA"],
  ].filter(([k]) => k === "all" || scopeGrades.some((g) => pdeDivisionOf(g) === k));
  if (!divDefs.some(([k]) => k === S.pdeDashDiv)) S.pdeDashDiv = "all";
  const divGrades = S.pdeDashDiv === "all" ? scopeGrades : scopeGrades.filter((g) => pdeDivisionOf(g) === S.pdeDashDiv);
  if (S.pdeDashGrade && !divGrades.includes(S.pdeDashGrade)) S.pdeDashGrade = "";
  const activeGrades = S.pdeDashGrade ? [S.pdeDashGrade] : divGrades;

  const pct = (a, b) => (b ? Math.round((100 * a) / b) : 0);
  const avg = (arr) => (arr.length ? Math.round((arr.reduce((a, b) => a + b, 0) / arr.length) * 10) / 10 : null);

  const metricsFor = (g) => {
    const r = rosterFor(g), sb = pdeSubjectsFor(g);
    const set = r.reduce((t, s) => t + sb.filter((y) => goalOf(s.f.Title, y)).length, 0);
    const full = r.filter((s) => sb.length && sb.every((y) => goalOf(s.f.Title, y))).length;
    const targets = S.pde.goals.filter((gl) => gl.f.Grade === g && !isCvSubject(gl.f.Subject) && !blank(gl.f.TargetScore)).map((gl) => Number(gl.f.TargetScore));
    const coreMarks = (S.marks[g] || []).filter((m) => !blank(m.f.Score) && (!sb.length || sb.includes(m.f.Subject))).map((m) => Number(m.f.Score));
    const green = r.reduce((t, s) => t + greenTotal(s.f.Title), 0);
    const yellow = r.reduce((t, s) => t + yellowTotal(s.f.Title), 0);
    const gCards = S.pde.cards.filter((c) => c.f.Grade === g && c.f.CardType === "Yellow" && !isFinalSummary(c));
    const l2 = gCards.filter((c) => (Number(c.f.Level) || 1) <= 1).length;
    const l3 = gCards.filter((c) => Number(c.f.Level) === 3).length;
    const l4 = gCards.filter((c) => Number(c.f.Level) >= 5).length;
    const finalCount = r.filter((s) => hasFinalTotal(s.f.Title)).length;
    const attn = r.filter((s) => yellowTotal(s.f.Title) > 0 || cardMalpractice(s.f.Title) || (sb.length && sb.filter((y) => goalOf(s.f.Title, y)).length < Math.ceil(sb.length / 2))).length;
    return {
      g, n: r.length, subs: sb.length, slots: r.length * sb.length, set, full, goalPct: pct(set, r.length * sb.length),
      targets, avgT: avg(targets), coreMarks, avgCur: avg(coreMarks),
      green, yellow, l2, l3, l4, finalCount, attn,
    };
  };

  const chartRows = divGrades.map(metricsFor);
  const kpiRows = activeGrades.map(metricsFor);
  const sum = (arr, k) => arr.reduce((t, x) => t + x[k], 0);
  const totStu = sum(kpiRows, "n");
  const totSet = sum(kpiRows, "set"), totSlots = sum(kpiRows, "slots"), totFull = sum(kpiRows, "full");
  const goalPct = pct(totSet, totSlots);
  const allTargets = kpiRows.flatMap((r) => r.targets);
  const allCurrent = kpiRows.flatMap((r) => r.coreMarks);
  const avgT = avg(allTargets), avgCur = avg(allCurrent);
  const delta = avgT !== null && avgCur !== null ? Math.round((avgCur - avgT) * 10) / 10 : null;
  const totGreen = sum(kpiRows, "green"), totYellow = sum(kpiRows, "yellow");
  const totL2 = sum(kpiRows, "l2"), totL3 = sum(kpiRows, "l3"), totL4 = sum(kpiRows, "l4");
  const totFinal = sum(kpiRows, "finalCount"), totAttn = sum(kpiRows, "attn");

  // Award & Token pipeline counts across activeGrades
  const activeStudents = activeGrades.flatMap((g) => rosterFor(g).map((s) => ({ st: s.f, g })));
  const gTiers = greenTiersList();
  const greenCounts = Object.fromEntries(gTiers.map((t) => [t.tier, 0]));
  const tokCounts = { Gold: 0, Silver: 0, Bronze: 0 };
  let exBehCount = 0, notExBehCount = 0, l4BlockCount = 0;
  for (const { st } of activeStudents) {
    const gt = greenTier(greenTotal(st.Title));
    if (gt && greenCounts[gt] !== undefined) greenCounts[gt]++;
    const y = yellowTotal(st.Title), mal = cardMalpractice(st.Title);
    if (mal) l4BlockCount++;
    if (y === 0 && !mal) exBehCount++; else notExBehCount++;
    const tt = !mal ? tokenTierFor(y) : null;
    if (tt && tokCounts[tt] !== undefined) tokCounts[tt]++;
  }
  const greenQualified = Object.values(greenCounts).reduce((a, b) => a + b, 0);
  const maxCardVal = Math.max(1, ...chartRows.map((r) => Math.max(r.green, r.yellow)));
  const tr = tokenRules();

  // Watchlist students
  const watchRaw = activeStudents.map(({ st, g }) => {
    const sb = pdeSubjectsFor(g);
    const setN = sb.filter((y) => goalOf(st.Title, y)).length;
    const gN = greenTotal(st.Title), yN = yellowTotal(st.Title), mal = cardMalpractice(st.Title);
    const missingGoals = sb.length > 0 && setN < Math.ceil(sb.length / 2);
    return { st, g, sbLen: sb.length, setN, gN, yN, mal, missingGoals, token: tokenScoreFor(yN) };
  }).filter((x) => x.yN > 0 || x.mal || x.missingGoals);

  const wq = lc(S.pdeWatchSearch);
  const watchFiltered = watchRaw.filter((x) => {
    if (S.pdeWatchFilter === "yellow" && x.yN === 0) return false;
    if (S.pdeWatchFilter === "goals" && !x.missingGoals) return false;
    if (S.pdeWatchFilter === "l4" && !x.mal) return false;
    if (wq && !lc(x.st.FullName + " " + (x.st.CalledName || "") + " " + x.g + " " + advisorName(x.g)).includes(wq)) return false;
    return true;
  }).sort((a, b) => (b.mal - a.mal) || (b.yN - a.yN) || (a.setN - b.setN));
  const watchShown = S.pdeWatchAll ? watchFiltered : watchFiltered.slice(0, 25);

  const fillCls = (p) => (p >= 85 ? "ok" : p >= 50 ? "accent" : "warn");

  box.innerHTML = `
    <section class="pde-dash" aria-label="PDE Analytics Dashboard">
      <div class="pde-dash-head">
        <div>
          <h2 style="margin:0">PDE Overview <span class="small muted" style="font-weight:500">· ${esc(termLabel())}</span></h2>
          <p class="small muted" style="margin:3px 0 0">${S.pdeDashGrade ? `Filtered to ${esc(S.pdeDashGrade)} (click grade bar again to show all)` : `Live goals, target vs. current scores, behaviour cards & award readiness across ${activeGrades.length} grade${activeGrades.length === 1 ? "" : "s"}`}</p>
        </div>
        <div class="pde-controls">
          ${divDefs.length > 2 ? `
            <div class="flow-seg" role="group" aria-label="Division filter">
              ${divDefs.map(([k, lbl]) => `<button type="button" data-pdiv="${k}" aria-pressed="${S.pdeDashDiv === k}">${esc(lbl)}</button>`).join("")}
            </div>` : ""}
          ${divGrades.length > 1 ? `
            <select id="pdeDashGrade" aria-label="Grade filter" style="width:auto;min-width:120px">
              <option value="">All grades (${divGrades.length})</option>
              ${divGrades.map((g) => `<option value="${esc(g)}" ${S.pdeDashGrade === g ? "selected" : ""}>${esc(g)}</option>`).join("")}
            </select>` : ""}
        </div>
      </div>

      <div class="pde-kpi-grid">
        <div class="pde-kpi">
          <div class="k">Goals completed</div>
          <div class="v ${goalPct >= 80 ? "c-ok" : goalPct < 40 && totSlots ? "c-warn" : ""}">${totSlots ? goalPct + "%" : "–"}</div>
          <div class="s">${totSet} / ${totSlots} subject goals · ${totFull}/${totStu} full</div>
        </div>
        <div class="pde-kpi">
          <div class="k">Avg target vs current</div>
          <div class="v">${avgT !== null ? avgT + "%" : "–"}</div>
          <div class="s">${avgCur !== null ? `Current ${avgCur}% (${delta >= 0 ? "+" : ""}${delta}%)` : "No core marks entered yet"}</div>
        </div>
        <div class="pde-kpi">
          <div class="k">Green cards</div>
          <div class="v c-ok">${totGreen}</div>
          <div class="s">${greenQualified} bobae${greenQualified === 1 ? "" : "s"} at Bronze+ (≥${gTiers[0]?.min || 25})</div>
        </div>
        <div class="pde-kpi">
          <div class="k">Yellow cards</div>
          <div class="v ${totL4 ? "c-bad" : totYellow ? "c-warn" : ""}">${totYellow}</div>
          <div class="s">L2: ${totL2} · L3: ${totL3} · L4: ${totL4}</div>
        </div>
        <div class="pde-kpi">
          <div class="k">Needs attention</div>
          <div class="v ${totAttn ? "c-warn" : "c-ok"}">${totAttn}</div>
          <div class="s">of ${totStu} bobae${totStu === 1 ? "" : "s"} in view</div>
        </div>
      </div>

      <div class="pde-viz-grid">
        <div class="pde-viz-card">
          <div class="pde-viz-head">
            <h3>Goal completion by grade</h3>
            <span class="small muted">Click a grade to filter</span>
          </div>
          <div class="pde-bar-list">
            ${chartRows.map((r) => `
              <button type="button" class="pde-bar-row ${S.pdeDashGrade === r.g ? "selected" : ""}" data-pbar="${esc(r.g)}" title="${esc(r.g)} (${esc(advisorName(r.g))}): ${r.set} of ${r.slots} goals set">
                <span class="pde-bar-lbl">${esc(r.g)}</span>
                <div class="pde-track"><div class="pde-fill ${fillCls(r.goalPct)}" style="width:${r.slots ? r.goalPct : 0}%"></div></div>
                <span class="pde-bar-val">${r.slots ? `${r.goalPct}% (${r.full}/${r.n})` : "No subj"}</span>
              </button>`).join("")}
          </div>
        </div>

        <div class="pde-viz-card">
          <div class="pde-viz-head">
            <h3>Target vs. current score</h3>
            <div class="pde-viz-legend">
              <span><i class="pde-swatch" style="background:#1e40af"></i>Target</span>
              <span><i class="pde-swatch" style="background:#1d7a46"></i>Current avg</span>
            </div>
          </div>
          <div class="pde-bar-list">
            ${chartRows.map((r) => {
              const tW = r.avgT !== null ? Math.min(100, Math.max(0, r.avgT)) : 0;
              const cW = r.avgCur !== null ? Math.min(100, Math.max(0, r.avgCur)) : 0;
              const gapCls = r.avgCur !== null && r.avgT !== null && r.avgCur + 5 < r.avgT ? "warn" : "ok";
              return `<button type="button" class="pde-bar-row ${S.pdeDashGrade === r.g ? "selected" : ""}" data-pbar="${esc(r.g)}" title="${esc(r.g)}: Target ${r.avgT ?? "–"}% · Current ${r.avgCur ?? "–"}%">
                <span class="pde-bar-lbl">${esc(r.g)}</span>
                <div class="pde-paired-track">
                  <div class="pde-track"><div class="pde-fill accent" style="width:${tW}%"></div></div>
                  <div class="pde-track"><div class="pde-fill ${gapCls}" style="width:${cW}%"></div></div>
                </div>
                <span class="pde-bar-val">${r.avgT !== null ? Math.round(r.avgT) + "%" : "–"} / ${r.avgCur !== null ? Math.round(r.avgCur) + "%" : "–"}</span>
              </button>`;
            }).join("")}
          </div>
        </div>

        <div class="pde-viz-card">
          <div class="pde-viz-head">
            <h3>Behaviour card balance</h3>
            <div class="pde-viz-legend">
              <span><i class="pde-swatch" style="background:#1d7a46"></i>Green</span>
              <span><i class="pde-swatch" style="background:#d97706"></i>Yellow</span>
            </div>
          </div>
          <div class="pde-bar-list">
            ${chartRows.map((r) => {
              const gW = r.green ? Math.max(4, Math.round((100 * r.green) / maxCardVal)) : 0;
              const yW = r.yellow ? Math.max(4, Math.round((100 * r.yellow) / maxCardVal)) : 0;
              return `<button type="button" class="pde-bar-row ${S.pdeDashGrade === r.g ? "selected" : ""}" data-pbar="${esc(r.g)}" title="${esc(r.g)}: ${r.green} Green · ${r.yellow} Yellow">
                <span class="pde-bar-lbl">${esc(r.g)}</span>
                <div class="pde-bal-track">
                  <div class="pde-bal-side left">
                    <span class="pde-bal-num">${r.green || ""}</span>
                    ${gW ? `<div class="pde-bal-bar green" style="width:${gW}%"></div>` : ""}
                  </div>
                  <div class="pde-bal-side right">
                    ${yW ? `<div class="pde-bal-bar yellow" style="width:${yW}%"></div>` : ""}
                    <span class="pde-bal-num">${r.yellow || ""}</span>
                  </div>
                </div>
                <span class="pde-bar-val">${r.green}G · ${r.yellow}Y</span>
              </button>`;
            }).join("")}
          </div>
          <div class="pde-level-strip">
            <span>Level 2 (×1): <b>${totL2}</b></span>
            <span>Level 3 (×3): <b>${totL3}</b></span>
            <span>Level 4 (×5): <b>${totL4}</b></span>
            ${totFinal ? `<span>Final totals set: <b>${totFinal}</b> bobaes</span>` : ""}
          </div>
        </div>

        <div class="pde-viz-card">
          <div class="pde-viz-head">
            <h3>Awards &amp; token readiness</h3>
            <span class="small muted">Rule: −${esc(tr.deductPerYellow)}% / yellow</span>
          </div>
          <div class="pde-funnel">
            <div class="pde-funnel-box">
              <div class="ft">Green Card Award</div>
              ${gTiers.map((t) => `<div class="fr"><span>${esc(t.tier)} (≥${t.min})</span><b>${greenCounts[t.tier] || 0}</b></div>`).join("")}
            </div>
            <div class="pde-funnel-box">
              <div class="ft">English Token Award</div>
              <div class="fr"><span>Gold (100%)</span><b>${tokCounts.Gold}</b></div>
              <div class="fr"><span>Silver (&gt;98%)</span><b>${tokCounts.Silver}</b></div>
              <div class="fr"><span>Bronze (&gt;95%)</span><b>${tokCounts.Bronze}</b></div>
            </div>
            <div class="pde-funnel-box">
              <div class="ft">Excellent Behaviour</div>
              <div class="fr"><span>Eligible (0 yellow)</span><b>${exBehCount}</b></div>
              <div class="fr"><span>Not eligible</span><b>${notExBehCount}</b></div>
            </div>
            <div class="pde-funnel-box">
              <div class="ft">Academic Award Standing</div>
              <div class="fr"><span>Clear</span><b>${totStu - l4BlockCount}</b></div>
              <div class="fr"><span>Level 4 blocked</span><b style="${l4BlockCount ? "color:var(--bad)" : ""}">${l4BlockCount}</b></div>
            </div>
          </div>
        </div>
      </div>

      <div class="pde-watch-head">
        <h3>Bobaes needing attention <span class="small muted">(${watchFiltered.length}${watchFiltered.length !== watchRaw.length ? ` of ${watchRaw.length}` : ""})</span></h3>
        <div class="pde-controls">
          <div class="flow-seg" role="group" aria-label="Attention filter">
            <button type="button" data-pwf="all" aria-pressed="${S.pdeWatchFilter === "all"}">All</button>
            <button type="button" data-pwf="yellow" aria-pressed="${S.pdeWatchFilter === "yellow"}">Yellow cards</button>
            <button type="button" data-pwf="goals" aria-pressed="${S.pdeWatchFilter === "goals"}">Missing goals</button>
            <button type="button" data-pwf="l4" aria-pressed="${S.pdeWatchFilter === "l4"}">Level 4</button>
          </div>
          <input id="pdeWatchSearch" value="${esc(S.pdeWatchSearch)}" placeholder="Filter bobae or advisor…" style="width:190px">
        </div>
      </div>
      <div class="table-wrap"><table>
        <thead><tr><th>Bobae</th><th>Grade</th><th>Advisor</th><th class="num">Goals</th><th class="num">Green</th><th class="num">Yellow</th><th class="num">Token %</th><th></th></tr></thead>
        <tbody>
          ${watchShown.map((w) => `<tr>
            <td><div class="who-cell">${photo(w.st.Title, 30)}<div><b>${esc(w.st.CalledName || w.st.FullName)}</b>${w.mal ? ` <span class="badge bad">L4</span>` : ""}</div></div></td>
            <td><b>${esc(w.g)}</b></td>
            <td class="small muted">${esc(advisorName(w.g))}</td>
            <td class="num" style="font-variant-numeric:tabular-nums">${w.sbLen ? `${w.setN}/${w.sbLen}` : "–"}</td>
            <td class="num" style="font-variant-numeric:tabular-nums">${w.gN || ""}</td>
            <td class="num" style="font-variant-numeric:tabular-nums;${w.yN ? "color:var(--warn);font-weight:600" : ""}">${w.yN || ""}</td>
            <td class="num" style="font-variant-numeric:tabular-nums">${w.token}%</td>
            <td style="white-space:nowrap">
              <button type="button" class="btn small" data-jump-cards="${esc(w.g)}">Cards →</button>
              <button type="button" class="btn small" data-jump-goals="${esc(w.g)}">Goals →</button>
            </td>
          </tr>`).join("") || `<tr><td colspan="8" class="muted">No bobaes match this filter.</td></tr>`}
        </tbody>
      </table></div>
      ${watchFiltered.length > 25 ? `<p style="margin-top:8px"><button type="button" class="btn small" id="pdeWatchMore">${S.pdeWatchAll ? "Show top 25" : `Show all ${watchFiltered.length}`}</button></p>` : ""}
    </section>`;

  $$("[data-pdiv]", box).forEach((b) => (b.onclick = () => { S.pdeDashDiv = b.dataset.pdiv; S.pdeDashGrade = ""; S.pdeWatchAll = false; mountPdeAnalytics(box, opts); }));
  const dg = $("#pdeDashGrade", box); if (dg) dg.onchange = (e) => { S.pdeDashGrade = e.target.value; S.pdeWatchAll = false; mountPdeAnalytics(box, opts); };
  $$("[data-pbar]", box).forEach((b) => (b.onclick = () => { S.pdeDashGrade = S.pdeDashGrade === b.dataset.pbar ? "" : b.dataset.pbar; S.pdeWatchAll = false; mountPdeAnalytics(box, opts); }));
  $$("[data-pwf]", box).forEach((b) => (b.onclick = () => { S.pdeWatchFilter = b.dataset.pwf; S.pdeWatchAll = false; mountPdeAnalytics(box, opts); }));
  const ws = $("#pdeWatchSearch", box);
  if (ws) ws.oninput = () => { S.pdeWatchSearch = ws.value; const pos = ws.selectionStart; mountPdeAnalytics(box, opts); const w2 = $("#pdeWatchSearch", box); if (w2) { w2.focus(); w2.setSelectionRange(pos, pos); } };
  const wm = $("#pdeWatchMore", box); if (wm) wm.onclick = () => { S.pdeWatchAll = !S.pdeWatchAll; mountPdeAnalytics(box, opts); };
  $$("[data-jump-cards]", box).forEach((b) => (b.onclick = () => { S.pdeCardGrade = b.dataset.jumpCards; S.pdeSec = "cards"; go("pde"); }));
  $$("[data-jump-goals]", box).forEach((b) => (b.onclick = () => { S.pdeGrade = b.dataset.jumpGoals; S.pdeSec = "goals"; go("pde"); }));
}

// Legacy hook kept for backward compatibility; viewReview now mounts mountPdeAnalytics directly.
function pdeLeaderBlock() { return ""; }

// ── Setup → 7 · PDE site ─────────────────────────────────────
function pdeListSpecs() {
  const l = PD().lists;
  return [
    { name: l.goals, kind: "goals", cols: [T("StudentID"), T("Email"), T("FullName"), T("CalledName"), T("Grade"), T("Subject"), N("TargetScore", 0, 100, "one"),
      T("Goal", true), T("ActionPlan", true), T("GoalMeta", true), T("Semester"), { ...T("AcademicYear"), indexed: true }, T("TeacherFeedback", true), T("FeedbackBy"), { name: "FeedbackAt", dateTime: { format: "dateTime" } }, T("EnteredBy")] },
    { name: l.students, kind: "roster", cols: [T("Email"), T("FullName"), T("CalledName"), T("Grade"), T("PermsFor")] },
    { name: l.cards, kind: "cards", cols: [T("StudentID"), T("Email"), T("FullName"), T("CalledName"), T("Grade"), CH("CardType", ["Yellow", "Green"]), N("Level", 0, 10, "one"), N("CardCount", 0, 500, "zero"), T("Reason", true), D("CardDate"), T("IssuedBy"), T("Semester"), { ...T("AcademicYear"), indexed: true }] },
    { name: l.settings, kind: "read", cols: [T("Json", true)] },
  ];
}
function defaultCoreSubjects() {
  const rx = new RegExp(PD().coreSubjects, "i"), out = {};
  for (const g of P().grades) {
    const hidden = new Set(S.subjects.filter((s) => s.f.Grade === g && s.f.PrintsOnCard === false).map((s) => lc(s.f.Title)));
    const fromSubj = S.subjects.filter((s) => s.f.Grade === g && s.f.PrintsOnCard !== false && s.f.SubjectType !== "II" && rx.test(s.f.Title)).map((s) => s.f.Title);
    const fromMarks = (typeof allMarks === "function" ? allMarks() : []).filter((r) => classGradeOf(r) === g && rx.test(r.f.Subject) && !hidden.has(lc(r.f.Subject))).map((r) => r.f.Subject);
    out[g] = [...new Set([...fromSubj, ...fromMarks])];
  }
  return out;
}
function pdeSetupCard() {
  const ok = S.pde.siteId, specs = pdeListSpecs(), missing = specs.filter((s) => !S.pde.lists[s.name]);
  const liveCore = defaultCoreSubjects();
  const subj = Object.keys(S.pde.subjects).length ? S.pde.subjects : liveCore;
  const outOfSync = Object.keys(S.pde.subjects).length > 0 && P().grades.some((g) => {
    const a = [...(S.pde.subjects[g] || [])].map(lc).sort().join("|");
    const b = [...(liveCore[g] || [])].map(lc).sort().join("|");
    return a !== b;
  });
  const upper = selfEntryGrades().flatMap(rosterFor).filter((s) => s.f.Email);
  return `<div class="card"><h3>7 · PDE site (bobae goals &amp; behaviour cards)</h3>
    ${!ok ? notice("warn", `Create a <b>Private Team site</b> named <b>WZFS PDE</b> at <code>${esc(PD().sitePath)}</code> (Owners: you and leadership; no members). Then refresh this page.${S.pde.err ? `<br><span class="small">${esc(S.pde.err.message)}</span>` : ""}`) : `
      <p class="small">Site: <a href="${esc(S.pde.siteUrl)}" target="_blank" rel="noopener">${esc(S.pde.siteUrl)}</a> · ${specs.length - missing.length} of ${specs.length} lists · ${S.pde.students.length} bobaes synced · ${S.pde.goals.length} goals · ${S.pde.cards.length} cards this semester</p>
      <p><button class="btn ${missing.length ? "primary" : ""}" id="pdeLists">${missing.length ? "a) Create the PDE lists" : "a) Check PDE lists for new columns"}</button></p>
      <h3 style="margin-top:12px">b) Core subjects per grade</h3>
      ${outOfSync ? notice("warn", "Your live Subjects list has renamed or new core subjects (e.g. Maths) not yet saved to PDE Settings. Click <b>Sync from live Subjects &amp; save</b> so Bobaes see the updated list when they sign in.") : ""}
      <p class="small muted">Bobaes set a goal for each subject listed for their grade. Suggested from the live Subjects list &amp; active classes; edit freely, one grade per line: <code>G7: English Language; Maths; Science; Chinese</code></p>
      <textarea id="pdeSubjects" rows="8" style="font-family:Consolas,monospace;font-size:12.5px">${esc(P().grades.map((g) => `${g}: ${(subj[g] || []).join("; ")}`).join("\n"))}</textarea>
      <p class="row" style="gap:8px">
        <button class="btn" id="pdeSaveSubjects">Save core subjects</button>
        <button class="btn ${outOfSync ? "primary" : ""}" id="pdeSyncSubjects">Sync from live Subjects &amp; save</button>
      </p>
      <h3 style="margin-top:12px">c) Bobaes and permissions</h3>
      <p class="small">Copies the ${upper.length} G6–G12 / ZSA bobaes with a school email to <b>PDE Students</b>, shares each row with that bobae only, puts them in the <b>${esc(PD().studentGroup)}</b> group, and sets:
        <b>PDE Goals</b>: bobaes Contribute with item-level privacy (own goals only), staff Design (read all, write feedback) · <b>PDE Settings</b>: everyone Read (HODs Contribute).
        Needs the SharePoint AllSites.FullControl permission, like step 4. Safe to run again; only new bobaes are processed.</p>
      <p><button class="btn primary" id="pdeSync">Sync bobaes and apply permissions</button></p>`}
    <pre id="pdeLog" class="small" style="white-space:pre-wrap"></pre></div>`;
}
function bindPdeSetup() {
  const log = $("#pdeLog"); if (!log) return;
  const out = (s) => { log.textContent += s + "\n"; };
  const b1 = $("#pdeLists");
  if (b1) b1.onclick = async () => {
    b1.disabled = true; log.textContent = "";
    for (const s of pdeListSpecs()) {
      try {
        if (!S.pde.lists[s.name]) { await graph("POST", `/sites/${S.pde.siteId}/lists`, { displayName: s.name, list: { template: "genericList" }, columns: s.cols }, SETUP_SCOPES); out(`Created ${s.name}`); }
        else {
          const colsRes = (await graph("GET", `/sites/${S.pde.siteId}/lists/${S.pde.lists[s.name].id}/columns?$select=id,name,indexed`, null, SETUP_SCOPES)).value || [];
          const haveByName = new Map(colsRes.map((c) => [c.name, c]));
          const add = s.cols.filter((c) => !haveByName.has(c.name));
          for (const c of add) await graph("POST", `/sites/${S.pde.siteId}/lists/${S.pde.lists[s.name].id}/columns`, c, SETUP_SCOPES);
          const idxNotes = [];
          for (const c of s.cols.filter((x) => x.indexed)) {
            const cur = haveByName.get(c.name);
            if (cur && !cur.indexed) {
              try {
                await graph("PATCH", `/sites/${S.pde.siteId}/lists/${S.pde.lists[s.name].id}/columns/${cur.id}`, { indexed: true }, SETUP_SCOPES);
                idxNotes.push(`indexed ${c.name}`);
              } catch (_) {}
            }
          }
          const notes = [...(add.length ? ["added " + add.map((c) => c.name).join(", ")] : []), ...idxNotes];
          out(`${s.name}: ${notes.length ? notes.join("; ") : "up to date"}`);
        }
      } catch (e) { out(`${s.name}: FAILED ${e.message}`); }
    }
    clearPdeMetaCache();
    await loadPde(true); out("Done."); setTimeout(render, 1200);
  };
  const b2 = $("#pdeSaveSubjects");
  if (b2) b2.onclick = async () => {
    const subjects = {};
    for (const line of $("#pdeSubjects").value.split("\n")) {
      const i = line.indexOf(":"); if (i < 0) continue;
      const g = line.slice(0, i).trim().toUpperCase(); if (!P().grades.includes(g)) continue;
      subjects[g] = [...new Set(line.slice(i + 1).split(";").map((x) => x.replace(/\s+/g, " ").trim()).filter(Boolean))];
    }
    try { await savePdeSettings(subjects); await loadPde(); flash("ok", `Saved core subjects for ${Object.keys(subjects).length} grades.`); render(); }
    catch (e) { flash("error", e.message); }
  };
  const b2s = $("#pdeSyncSubjects");
  if (b2s) b2s.onclick = async () => {
    const live = defaultCoreSubjects();
    $("#pdeSubjects").value = P().grades.map((g) => `${g}: ${(live[g] || []).join("; ")}`).join("\n");
    b2s.disabled = true; b2s.textContent = "Saving…";
    try { await savePdeSettings(live); await loadPde(); flash("ok", "Synced live core subjects (including Maths) to PDE Settings."); render(); }
    catch (e) { flash("error", e.message); b2s.disabled = false; b2s.textContent = "Sync from live Subjects & save"; }
  };
  const b3 = $("#pdeSync");
  if (b3) b3.onclick = async () => {
    b3.disabled = true; log.textContent = "";
    try { await pdeSyncAndPermissions(out); out("Done. Test with a bobae's account, or Setup → View as → A bobae."); }
    catch (e) { out("FAILED: " + e.message); }
    b3.disabled = false; await loadPde();
  };
}
// Core subjects + the current term, which bobaes need because they can't read the marks site's settings.
async function savePdeSettings(subjects = S.pde.subjects) {
  if (!S.pde.lists[PD().lists.settings]) return;
  const body = { Json: JSON.stringify({ grades: subjects, academicYear: P().academicYear, semester: P().semester }) };
  if (S.pde.settingsItem) await graph("PATCH", `${pdeItems("settings")}/${S.pde.settingsItem.id}/fields`, body);
  else await graph("POST", pdeItems("settings"), { fields: { Title: "subjects", ...body } });
}
async function pdeSyncAndPermissions(out) {
  const site = S.pde.siteUrl, api = (m, p, b, h) => spAt(site, m, p, b, h);
  // 1. Roster copy (Graph): add/update one row per G6–G12 / ZSA bobae with an email.
  const upper = selfEntryGrades().flatMap(rosterFor).filter((s) => s.f.Email);
  const recs = upper.map((s) => ({ Title: s.f.Title, Email: lc(s.f.Email), FullName: s.f.FullName, CalledName: s.f.CalledName || "", Grade: s.f.Grade }));
  const existing = new Map(S.pde.students.map((x) => [x.f.Title, x]));
  const reqs = [];
  for (const r of recs) { const cur = existing.get(r.Title);
    if (!cur) reqs.push({ method: "POST", url: pdeItems("students"), body: { fields: r } });
    else if (["Email", "FullName", "CalledName", "Grade"].some((k) => String(cur.f[k] || "") !== String(r[k]))) reqs.push({ method: "PATCH", url: `${pdeItems("students")}/${cur.id}/fields`, body: { ...r, PermsFor: "" } }); }
  const res = await batch(reqs); out(`Roster: ${recs.length} bobaes, ${reqs.length} added/updated, ${batchFailures(res).length} failed.`);
  await loadPde();
  // 2. Groups (SharePoint REST, PDE site).
  const roles = (await api("GET", "web/roledefinitions?$select=Id,RoleTypeKind")).value, role = (k) => roles.find((r) => r.RoleTypeKind === k).Id;
  const owners = await api("GET", "web/associatedownergroup?$select=Id");
  const group = async (title, desc) => (await api("GET", `web/sitegroups/getbyname('${encodeURIComponent(title)}')?$select=Id`).catch(() => null))
    || await api("POST", "web/sitegroups", { __metadata: { type: "SP.Group" }, Title: title, Description: desc });
  const staffG = await group(C.staffGroup, "Teachers and advisors: read bobae goals and write feedback");
  const stuG = await group(PD().studentGroup, "Bobaes (G6–G12, ZSA): enter their own goals");
  const hodG = await group("PDE Department Heads", "HODs: manage subject SMART goal banks in PDE Settings");
  const hodEmails = Object.keys(P().departmentHeads || {}).map(lc).filter(Boolean);
  const staff = [...new Set([...(P().staff || []), ...P().grades.flatMap(advisorEmails), ...(P().reportTeam || []), ...(P().transcriptTeam || []), ...P().admins, ...Object.keys(P().divisionHeads || {}), ...hodEmails].map(lc))];
  const syncGroup = async (g, emails, label, prune = false) => {
    const want = new Set(emails.map(lc).filter(Boolean));
    const cur = (await api("GET", `web/sitegroups(${g.Id})/users?$select=Id,Email,LoginName`).catch(() => ({ value: [] }))).value || [];
    const emailOf = (u) => lc(u.Email || String(u.LoginName || "").split("|").pop());
    const have = new Set(cur.map(emailOf).filter(Boolean));
    let added = 0, bad = 0, removed = 0;
    for (const e of want) {
      if (have.has(e)) continue;
      try { await api("POST", `web/sitegroups(${g.Id})/users`, { __metadata: { type: "SP.User" }, LoginName: claims(e) }); added++; } catch (_) { bad++; }
    }
    if (prune) {
      const keep = new Set([...P().admins.map(lc), S.realMe]);
      for (const u of cur) {
        const em = emailOf(u);
        if (!em || want.has(em) || keep.has(em)) continue;
        try { await api("POST", `web/sitegroups(${g.Id})/users/removebyid(${u.Id})`); removed++; } catch (_) {}
      }
    }
    out(`${label}: ${want.size} active (${added} added${removed ? `, ${removed} removed` : ""}${bad ? `, ${bad} could not be added` : ""}).`);
  };
  await syncGroup(staffG, staff, C.staffGroup, true);
  await syncGroup(hodG, hodEmails, "PDE Department Heads", true);
  await syncGroup(stuG, recs.map((r) => r.Email), PD().studentGroup, false);
  // 3. List permissions.
  const lists = PD().lists;
  const setList = async (name, grants, itemLevel) => {
    const base = `web/lists(guid'${S.pde.lists[name].id}')`;
    await api("POST", `${base}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
    for (const [pid, rid] of [[owners.Id, role(5)], ...grants]) await api("POST", `${base}/roleassignments/addroleassignment(principalid=${pid},roledefid=${rid})`);
    await api("POST", base, { __metadata: { type: "SP.List" }, EnableVersioning: true, ...(itemLevel ? { ReadSecurity: 2, WriteSecurity: 2 } : {}) }, { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" });
    return base;
  };
  await setList(lists.goals, [[stuG.Id, role(3)], [staffG.Id, role(4)]], true); out(`✓ ${lists.goals}: bobaes Contribute (own goals only), staff Design`);
  await setList(lists.settings, [[stuG.Id, role(2)], [staffG.Id, role(2)], [hodG.Id, role(3)]], false); out(`✓ ${lists.settings}: everyone Read, HODs Contribute (Goal Bank)`);
  if (S.pde.lists[lists.cards]) { await setList(lists.cards, [[staffG.Id, role(4)]], false); out(`✓ ${lists.cards}: staff Design; each card shared with its bobae`); }
  const rbase = await setList(lists.students, [[staffG.Id, role(2)]], false); out(`✓ ${lists.students}: staff Read; each row shared with its own bobae…`);
  // 4. Each roster row: visible to that bobae only (plus owners and staff).
  const todo = S.pde.students.filter((x) => lc(x.f.PermsFor) !== lc(x.f.Email) && x.f.Email);
  let done = 0;
  for (const x of todo) {
    try {
      const u = await api("POST", "web/ensureuser", { logonName: claims(lc(x.f.Email)) });
      const ib = `${rbase}/items(${x.id})`;
      await api("POST", `${ib}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
      for (const [pid, rid] of [[owners.Id, role(5)], [staffG.Id, role(2)], [u.Id, role(2)]]) await api("POST", `${ib}/roleassignments/addroleassignment(principalid=${pid},roledefid=${rid})`);
      await graph("PATCH", `${pdeItems("students")}/${x.id}/fields`, { PermsFor: lc(x.f.Email) });
      done++; if (done % 10 === 0) out(`  …${done} of ${todo.length}`);
    } catch (e) { out(`  ! ${x.f.FullName}: ${e.message}`); }
  }
  out(`Roster rows shared: ${done} of ${todo.length} needed${todo.length ? "" : " (all already done)"}.`);
}
