"use strict";
// ─────────────────────────────────────────────────────────────
//  WZFS Executive Leadership Pulse Dashboard
//  Lazy-loaded on demand for Leadership (Moody, Daniel, Andy, Roger),
//  Principal (Arsenio), Division Heads, and Admins.
//  Zero external libraries: crisp inline SVG charts, A4 boardroom print,
//  and live SharePoint aggregation across Report Cards/PTC, Awards &
//  Certificates, High School Transcripts (G9-12), and PDE.
// ─────────────────────────────────────────────────────────────

const ED = {
  seg: "overview",       // "overview" | "reports" | "awards" | "transcripts" | "pde"
  div: "all",            // "all" | "primary" | "middle" | "high" | "zsa"
  grade: "",             // selected grade for drill-down
  stuFilter: "all",      // "all" | "concerns" | "missing"
  stuSearch: "",
  trState: "idle",       // "idle" | "loading" | "ready" | "restricted" | "error"
  trErr: "",
  trKey: "",
  trPromise: null,
};

// ── Division & Scope Helpers ─────────────────────────────────
function edDivOf(g) {
  if (typeof pdeDivisionOf === "function") return pdeDivisionOf(g);
  const s = String(g || "").toUpperCase();
  if (s === "ZSA") return "zsa";
  const m = /^G(\d+)/.exec(s);
  if (!m) return "high";
  const n = Number(m[1]);
  if (n <= 5) return "primary";
  if (n <= 8) return "middle";
  return "high";
}

function edScopeGrades() {
  const dashOnly = !reviewGrades().length && isLeader();
  const base = dashOnly ? P().grades : reviewGrades();
  return base.filter((g) => rosterFor(g).length > 0);
}

const edPct = (a, b) => (b > 0 ? Math.round((100 * a) / b) : 0);
const edAvg = (arr) => (arr.length ? Math.round((arr.reduce((x, y) => x + y, 0) / arr.length) * 10) / 10 : null);
const edFmt = (v, d = 1) => (v === null || v === undefined || !Number.isFinite(v) ? "–" : v.toFixed(d));

// ── Lazy Transcript Loader (reuses transcript.js engine) ─────
function edCanReadTranscripts() {
  return isLeader() || isPrincipal() || isAdmin() || canTranscript();
}

function edEnsureTranscripts(main, force = false) {
  if (!edCanReadTranscripts()) {
    ED.trState = "restricted";
    return Promise.resolve();
  }
  if (!S.lists[L.transcriptInfo] || !S.lists[L.history]) {
    ED.trState = "restricted";
    ED.trErr = "Transcript lists are not set up yet.";
    return Promise.resolve();
  }
  if (ED.trState === "ready" && !force && typeof TR !== "undefined" && TR.loaded) return Promise.resolve();
  if (ED.trPromise && !force) return ED.trPromise;
  ED.trState = "loading";
  ED.trErr = "";
  ED.trPromise = loadTranscriptStudio()
    .then(() => ensureTranscriptData(force))
    .then(() => {
      ED.trState = "ready";
      ED.trPromise = null;
      if (S.tab === "review" && main) viewExecutiveDashboard(main);
    })
    .catch((e) => {
      ED.trPromise = null;
      const msg = String(e?.message || "");
      if (/401|403|access|denied|permission/i.test(msg)) {
        ED.trState = "restricted";
        ED.trErr = "Transcript History and Transcript Info are private to Leadership (Owners), Admin team, and Transcripts team.";
      } else {
        ED.trState = "error";
        ED.trErr = msg || "Couldn't load transcript records.";
      }
      if (S.tab === "review" && main) viewExecutiveDashboard(main);
    });
  return ED.trPromise;
}

// ── Unified Data Aggregator (Read-only, Scoped by Division) ──
function edAggregate(grades) {
  const gradeSet = new Set(grades);
  const allStudents = grades.flatMap((g) => rosterFor(g).map((s) => ({ g, st: s })));
  const stuIds = new Set(allStudents.map((x) => x.st.f.Title));
  const midMode = isMidterm();
  const hasMidCompare = !midMode && grades.some((g) => ((S.midMarks || {})[g] || []).some((r) => !blank(r.f.Score)));

  // 1. Report Cards / PTC & Academic Pulse
  const behCounts = { 1: 0, 2: 0, 3: 0, 4: 0 };
  const concernItems = [];
  const byGrade = grades.map((g) => {
    const sum = gradeSummary(g);
    const rows = S.marks[g] || [];
    const midRows = (S.midMarks || {})[g] || [];
    const scores = rows.filter((r) => !blank(r.f.Score)).map((r) => Number(r.f.Score));
    const midScores = midRows.filter((r) => !blank(r.f.Score)).map((r) => Number(r.f.Score));
    const passCount = scores.filter((v) => v >= 60).length;
    for (const r of rows) {
      const b = Number(r.f.Behaviour);
      if (b >= 1 && b <= 4) behCounts[b]++;
      if (r.f.Concern) {
        concernItems.push({
          g,
          sid: r.f.StudentID,
          name: r.f.CalledName || r.f.FullName || r.f.StudentID,
          fullName: r.f.FullName || r.f.StudentID,
          subject: subjectDisplay(r.f),
          score: blank(r.f.Score) ? null : Number(r.f.Score),
          beh: blank(r.f.Behaviour) ? null : Number(r.f.Behaviour),
          remark: r.f.Remark || "",
          teacher: r.byName || r.f.TeacherName || "",
        });
      }
    }
    const classesTotal = sum.c.classes;
    const classesSub = Math.max(0, classesTotal - sum.c.open.length);
    const subPct = classesTotal ? edPct(classesSub, classesTotal) : 0;
    const cmtPct = sum.n ? edPct(sum.c.comments, sum.n) : 0;
    const avgScore = edAvg(scores);
    const midAvg = edAvg(midScores);
    const delta = avgScore !== null && midAvg !== null ? Math.round((avgScore - midAvg) * 10) / 10 : null;

    // Grade-level Awards & Service Points
    const gAwards = sum.aw;
    const gService = gAwards.filter((a) => a.f.Points || a.f.CertificateType === "Service Points");
    const gCerts = gAwards.filter((a) => !a.f.Points && a.f.CertificateType !== "Service Points");

    // Grade-level PDE metrics (if loaded)
    let pde = null;
    if (S.pde && S.pde.loaded && typeof pdeSubjectsFor === "function") {
      const r = rosterFor(g);
      const sb = pdeSubjectsFor(g);
      const slots = r.length * sb.length;
      const set = r.reduce((t, s) => t + sb.filter((y) => goalOf(s.f.Title, y)).length, 0);
      const targets = (S.pde.goals || []).filter((gl) => gl.f.Grade === g && !blank(gl.f.TargetScore)).map((gl) => Number(gl.f.TargetScore));
      const coreMarks = rows.filter((m) => !blank(m.f.Score) && (!sb.length || sb.includes(m.f.Subject))).map((m) => Number(m.f.Score));
      const green = r.reduce((t, s) => t + greenTotal(s.f.Title), 0);
      const yellow = r.reduce((t, s) => t + yellowTotal(s.f.Title), 0);
      const yCards = (S.pde.cards || []).filter((c) => c.f.Grade === g && c.f.CardType === "Yellow" && !isFinalSummary(c));
      const l2 = yCards.filter((c) => (Number(c.f.Level) || 1) <= 1).length;
      const l3 = yCards.filter((c) => Number(c.f.Level) === 3).length;
      const l4 = yCards.filter((c) => Number(c.f.Level) >= 5).length;
      const attn = r.filter((s) => yellowTotal(s.f.Title) > 0 || cardMalpractice(s.f.Title) || (sb.length && sb.filter((y) => goalOf(s.f.Title, y)).length < Math.ceil(sb.length / 2))).length;
      pde = {
        slots, set, goalPct: edPct(set, slots),
        avgT: edAvg(targets), avgCur: edAvg(coreMarks),
        green, yellow, l2, l3, l4, attn,
      };
    }

    return {
      ...sum,
      advisor: advisorName(g),
      classesTotal, classesSub, subPct, cmtPct,
      scoresCount: scores.length,
      avgScore, midAvg, delta,
      passRate: scores.length ? edPct(passCount, scores.length) : null,
      gAwards, gService, gCerts,
      pde,
    };
  });

  const totStudents = allStudents.length;
  const gradesReady = byGrade.filter((x) => x.ready).length;
  const gradesApproved = byGrade.filter((x) => x.ok).length;
  const totClasses = byGrade.reduce((t, x) => t + x.classesTotal, 0);
  const totSubClasses = byGrade.reduce((t, x) => t + x.classesSub, 0);
  const totBlank = byGrade.reduce((t, x) => t + x.c.missing, 0);
  const totComments = byGrade.reduce((t, x) => t + x.c.comments, 0);
  const totConcerns = concernItems.length;
  const allScores = byGrade.flatMap((x) => (S.marks[x.g] || []).filter((r) => !blank(r.f.Score)).map((r) => Number(r.f.Score)));
  const allMidScores = hasMidCompare ? byGrade.flatMap((x) => ((S.midMarks || {})[x.g] || []).filter((r) => !blank(r.f.Score)).map((r) => Number(r.f.Score))) : [];
  const schoolAvg = edAvg(allScores);
  const schoolMidAvg = edAvg(allMidScores);
  const schoolDelta = schoolAvg !== null && schoolMidAvg !== null ? Math.round((schoolAvg - schoolMidAvg) * 10) / 10 : null;
  const schoolPassRate = allScores.length ? edPct(allScores.filter((v) => v >= 60).length, allScores.length) : null;
  const totBeh = behCounts[1] + behCounts[2] + behCounts[3] + behCounts[4];
  const goodBehPct = totBeh ? edPct(behCounts[1] + behCounts[2], totBeh) : null;

  // Overall reporting completion ring: weighted 50% classes submitted + 50% advisor comments
  const reportingPct = (totClasses || totStudents)
    ? Math.round((edPct(totSubClasses, totClasses || 1) + edPct(totComments, totStudents || 1)) / 2)
    : 0;

  // 2. Awards, Service Points & Certificates
  const scopedAwards = S.awards.filter((a) => gradeSet.has(a.f.Grade) || stuIds.has(a.f.StudentID));
  const serviceAwards = scopedAwards.filter((a) => a.f.Points || a.f.CertificateType === "Service Points");
  const certAwards = scopedAwards.filter((a) => !a.f.Points && a.f.CertificateType !== "Service Points");
  let certPrinted = 0, certReady = 0, certWaiting = 0, certPrepared = 0;
  for (const a of certAwards) {
    if (a.f.NoPrint) { certPrepared++; continue; }
    if (a.f.Printed) { certPrinted++; continue; }
    const dept = deptOfCat(a.f.Category);
    if (dept === "School" || a.f.Verified) certReady++;
    else certWaiting++;
  }
  const certPrintableTotal = certPrinted + certReady + certWaiting;
  const certPrintPct = certPrintableTotal ? edPct(certPrinted, certPrintableTotal) : (certAwards.length ? 100 : 0);

  const catMap = new Map();
  const coreValMap = new Map();
  for (const a of scopedAwards) {
    const cat = a.f.Category || "Uncategorised";
    catMap.set(cat, (catMap.get(cat) || 0) + 1);
    const nm = String(a.f.AwardName || "");
    if (/core\s+value/i.test(nm) || /core\s+value/i.test(cat)) {
      const m = /\(([^)]+)\)/.exec(nm);
      const val = m ? m[1].trim() : nm.replace(/core\s+value\s*(award)?\s*(of\s+the\s+month)?\s*[-–:]?\s*/i, "").trim() || "Core Value";
      coreValMap.set(val, (coreValMap.get(val) || 0) + 1);
    }
  }
  const topCats = [...catMap.entries()].sort((a, b) => b[1] - a[1]).slice(0, 8);
  const coreValues = [...coreValMap.entries()].sort((a, b) => b[1] - a[1]);

  // 3. High School Transcripts (G9-G12, focus G10-G12)
  const hsGrades = grades.filter((g) => (trGradeNum(g) || 0) >= 9).sort((a, b) => (trGradeNum(b) || 0) - (trGradeNum(a) || 0));
  let trSummary = null;
  if (hsGrades.length && ED.trState === "ready" && typeof trStudentSummary === "function" && typeof trSettings === "function") {
    const T0 = trSettings();
    const trByGrade = hsGrades.map((g) => {
      const roster = rosterFor(g);
      const list = roster.map((st) => trStudentSummary(st, g, T0));
      const ready = list.filter((x) => x.ready).length;
      const missPrior = list.filter((x) => x.missingPrior.length > 0).length;
      const missFix = list.filter((x) => !x.ready && x.missingPrior.length === 0 && (x.missingCredits.length > 0 || x.detailGaps.length > 0)).length;
      const gpas = list.map((x) => x.cumGpa).filter((v) => v !== null && v !== undefined);
      const avgGpa = gpas.length ? gpas.reduce((a, b) => a + b, 0) / gpas.length : null;
      return { g, n: list.length, ready, missPrior, missFix, other: Math.max(0, list.length - ready - missPrior - missFix), avgGpa, list };
    });
    const focus = trByGrade.filter((x) => (trGradeNum(x.g) || 0) >= 10);
    const pool = focus.length ? focus : trByGrade;
    const totHs = pool.reduce((t, x) => t + x.n, 0);
    const totReady = pool.reduce((t, x) => t + x.ready, 0);
    const totMissPrior = pool.reduce((t, x) => t + x.missPrior, 0);
    const totMissFix = pool.reduce((t, x) => t + x.missFix, 0);
    const allGpas = pool.flatMap((x) => x.list.map((s) => s.cumGpa).filter((v) => v !== null && v !== undefined));
    const avgCumGpa = allGpas.length ? allGpas.reduce((a, b) => a + b, 0) / allGpas.length : null;
    const gpaBands = [
      { label: "3.50 – 4.00", count: allGpas.filter((v) => v >= 3.5).length, color: "var(--ok)" },
      { label: "3.00 – 3.49", count: allGpas.filter((v) => v >= 3.0 && v < 3.5).length, color: "var(--accent)" },
      { label: "2.50 – 2.99", count: allGpas.filter((v) => v >= 2.5 && v < 3.0).length, color: "var(--warn)" },
      { label: "Below 2.50", count: allGpas.filter((v) => v < 2.5).length, color: "var(--bad)" },
    ];
    const bySid = new Map();
    for (const grp of trByGrade) for (const item of grp.list) bySid.set(item.sid, item);
    trSummary = {
      hsGrades, trByGrade, focusLabel: focus.length ? "G10–G12" : "G9–G12",
      totHs, totReady, readyPct: edPct(totReady, totHs), totMissPrior, totMissFix,
      avgCumGpa, gpaCount: allGpas.length, gpaBands, bySid, gpaMode: T0.gpaMode,
    };
  }

  // 4. PDE Aggregates
  let pdeSummary = null;
  if (S.pde && S.pde.loaded && typeof greenTiersList === "function") {
    const pRows = byGrade.filter((x) => x.pde);
    const slots = pRows.reduce((t, x) => t + x.pde.slots, 0);
    const set = pRows.reduce((t, x) => t + x.pde.set, 0);
    const green = pRows.reduce((t, x) => t + x.pde.green, 0);
    const yellow = pRows.reduce((t, x) => t + x.pde.yellow, 0);
    const l2 = pRows.reduce((t, x) => t + x.pde.l2, 0);
    const l3 = pRows.reduce((t, x) => t + x.pde.l3, 0);
    const l4 = pRows.reduce((t, x) => t + x.pde.l4, 0);
    const allTargets = pRows.flatMap((x) => (S.pde.goals || []).filter((gl) => gl.f.Grade === x.g && !blank(gl.f.TargetScore)).map((gl) => Number(gl.f.TargetScore)));
    const allCur = pRows.flatMap((x) => {
      const sb = pdeSubjectsFor(x.g);
      return (S.marks[x.g] || []).filter((m) => !blank(m.f.Score) && (!sb.length || sb.includes(m.f.Subject))).map((m) => Number(m.f.Score));
    });
    const avgT = edAvg(allTargets), avgCur = edAvg(allCur);
    const gTiers = greenTiersList();
    const greenCounts = Object.fromEntries(gTiers.map((t) => [t.tier, 0]));
    const tokCounts = { Gold: 0, Silver: 0, Bronze: 0 };
    let exBeh = 0, l4Blocked = 0;
    const watch = [];
    for (const { g, st } of allStudents) {
      const sid = st.f.Title;
      const gn = greenTotal(sid), yn = yellowTotal(sid), mal = cardMalpractice(sid);
      const gt = greenTier(gn);
      if (gt && greenCounts[gt] !== undefined) greenCounts[gt]++;
      if (mal) l4Blocked++;
      if (yn === 0 && !mal) exBeh++;
      const tt = !mal ? tokenTierFor(yn) : null;
      if (tt && tokCounts[tt] !== undefined) tokCounts[tt]++;
      const sb = pdeSubjectsFor(g);
      const gSet = sb.filter((y) => goalOf(sid, y)).length;
      if (mal || yn > 0 || (sb.length && gSet < Math.ceil(sb.length / 2))) {
        watch.push({
          g, sid, name: st.f.CalledName || st.f.FullName, fullName: st.f.FullName,
          green: gn, yellow: yn, mal, gSet, gTot: sb.length,
          prio: (mal ? 100 : 0) + yn * 10 + (sb.length && gSet === 0 ? 5 : 1),
        });
      }
    }
    watch.sort((a, b) => b.prio - a.prio || a.g.localeCompare(b.g));
    const greenQualified = Object.values(greenCounts).reduce((a, b) => a + b, 0);
    const tokenQualified = tokCounts.Gold + tokCounts.Silver + tokCounts.Bronze;
    pdeSummary = {
      slots, set, goalPct: edPct(set, slots),
      avgT, avgCur, delta: avgT !== null && avgCur !== null ? Math.round((avgCur - avgT) * 10) / 10 : null,
      green, yellow, l2, l3, l4, exBeh, exBehPct: edPct(exBeh, totStudents), l4Blocked,
      greenCounts, greenQualified, tokCounts, tokenQualified, watch,
    };
  }

  // 5. Items in Progress (Constructive overview of current term milestones)
  const bottlenecks = [];
  if (totConcerns > 0) {
    const topConcernGrade = [...byGrade].sort((a, b) => b.concerns - a.concerns)[0];
    bottlenecks.push({
      sev: "bad",
      title: `${totConcerns} academic support note${totConcerns === 1 ? "" : "s"} flagged`,
      meta: `Most in ${topConcernGrade.g} (${topConcernGrade.concerns}) · view teacher remarks`,
      seg: "reports", grade: topConcernGrade.g, filter: "concerns",
    });
  }
  const openGrades = byGrade.filter((x) => x.c.open.length > 0).sort((a, b) => b.c.open.length - a.c.open.length);
  if (openGrades.length) {
    const totalOpen = openGrades.reduce((t, x) => t + x.c.open.length, 0);
    bottlenecks.push({
      sev: "warn",
      title: `${totalOpen} class${totalOpen === 1 ? "" : "es"} still in progress`,
      meta: `${openGrades.slice(0, 3).map((x) => `${x.g} (${x.c.open.length})`).join(", ")}${openGrades.length > 3 ? ` +${openGrades.length - 3} more` : ""}`,
      seg: "reports", grade: openGrades[0].g, filter: "all",
    });
  }
  if (totBlank > 0) {
    const gBlank = [...byGrade].sort((a, b) => b.c.missing - a.c.missing)[0];
    bottlenecks.push({
      sev: "warn",
      title: `${totBlank} score or behaviour entr${totBlank === 1 ? "y" : "ies"} remaining`,
      meta: `Most in ${gBlank.g} (${gBlank.c.missing}) · to finish before report cards`,
      seg: "reports", grade: gBlank.g, filter: "missing",
    });
  }
  const missCmtGrades = byGrade.filter((x) => x.c.comments < x.n);
  if (missCmtGrades.length && totStudents - totComments > 0) {
    const gCmt = [...missCmtGrades].sort((a, b) => (b.n - b.c.comments) - (a.n - a.c.comments))[0];
    bottlenecks.push({
      sev: "warn",
      title: `${totStudents - totComments} advisor comment${totStudents - totComments === 1 ? "" : "s"} in progress`,
      meta: `${missCmtGrades.length} grade${missCmtGrades.length === 1 ? "" : "s"} underway · ${gCmt.g} has ${gCmt.n - gCmt.c.comments} left`,
      seg: "reports", grade: gCmt.g, filter: "all",
    });
  }
  if (certWaiting > 0) {
    bottlenecks.push({
      sev: "warn",
      title: `${certWaiting} certificate${certWaiting === 1 ? "" : "s"} awaiting department check`,
      meta: `${certReady} verified & ready to print · ${certPrinted} printed so far`,
      seg: "awards", grade: "", filter: "all",
    });
  }
  if (trSummary && (trSummary.totMissPrior > 0 || trSummary.totMissFix > 0)) {
    const gTr = trSummary.trByGrade.find((x) => x.missPrior > 0 || x.missFix > 0) || trSummary.trByGrade[0];
    bottlenecks.push({
      sev: trSummary.totMissPrior > 0 ? "warn" : "bad",
      title: `${trSummary.totMissPrior + trSummary.totMissFix} ${trSummary.focusLabel} transcript${trSummary.totMissPrior + trSummary.totMissFix === 1 ? "" : "s"} to complete`,
      meta: `${trSummary.totMissPrior} awaiting prior years · ${trSummary.totMissFix} awaiting details or credits`,
      seg: "transcripts", grade: gTr ? gTr.g : "", filter: "all",
    });
  }
  if (pdeSummary && pdeSummary.l4Blocked > 0) {
    const gL4 = byGrade.find((x) => x.pde && x.pde.l4 > 0);
    bottlenecks.push({
      sev: "bad",
      title: `${pdeSummary.l4Blocked} student${pdeSummary.l4Blocked === 1 ? "" : "s"} with a PDE Level 4 note`,
      meta: `Level 4 records pause English Token award eligibility`,
      seg: "pde", grade: gL4 ? gL4.g : "", filter: "all",
    });
  }
  if (!midMode && gradesApproved < grades.length && gradesReady > gradesApproved) {
    const gWait = byGrade.find((x) => x.ready && !x.ok);
    bottlenecks.push({
      sev: "ok",
      title: `${gradesReady - gradesApproved} complete grade${gradesReady - gradesApproved === 1 ? "" : "s"} ready for Principal go-ahead`,
      meta: `Next ready: ${gWait ? gWait.g : ""}`,
      seg: "reports", grade: gWait ? gWait.g : "", filter: "all",
    });
  }

  return {
    grades, byGrade, totStudents, midMode, hasMidCompare,
    gradesReady, gradesApproved, totClasses, totSubClasses, totBlank, totComments, totConcerns,
    schoolAvg, schoolMidAvg, schoolDelta, schoolPassRate, reportingPct,
    behCounts, totBeh, goodBehPct, concernItems,
    scopedAwards, serviceAwards, certAwards, certPrinted, certReady, certWaiting, certPrepared, certPrintableTotal, certPrintPct,
    topCats, coreValues,
    hsGrades, trSummary, pdeSummary, bottlenecks,
  };
}

// ── Inline SVG Chart Builders (Zero dependencies, vector crisp) ──
function edRingSvg(pctVal, color, label) {
  const p = Math.max(0, Math.min(100, Number(pctVal) || 0));
  const r = 23, c = 2 * Math.PI * r;
  const off = c - (p / 100) * c;
  return `<svg class="ed-pillar-ring" viewBox="0 0 58 58" aria-label="${esc(label || `${p}%`)}">
    <circle cx="29" cy="29" r="${r}" fill="none" stroke="var(--surface-2)" stroke-width="5.5"></circle>
    <circle cx="29" cy="29" r="${r}" fill="none" stroke="${color}" stroke-width="5.5" stroke-linecap="round"
      stroke-dasharray="${c.toFixed(1)}" stroke-dashoffset="${off.toFixed(1)}" transform="rotate(-90 29 29)"></circle>
    <text x="29" y="33" text-anchor="middle" font-size="12.5" font-weight="650" fill="var(--text)">${p}%</text>
  </svg>`;
}

function edDonutSvg(segments, centerTop, centerSub) {
  const total = segments.reduce((t, s) => t + s.value, 0);
  const r = 46, c = 2 * Math.PI * r;
  let acc = 0;
  const arcs = total > 0 ? segments.filter((s) => s.value > 0).map((s) => {
    const len = (s.value / total) * c;
    const dash = `${len.toFixed(2)} ${(c - len).toFixed(2)}`;
    const rot = -90 + (acc / total) * 360;
    acc += s.value;
    return `<circle cx="64" cy="64" r="${r}" fill="none" stroke="${s.color}" stroke-width="14" stroke-dasharray="${dash}" transform="rotate(${rot.toFixed(2)} 64 64)"><title>${esc(s.label)}: ${s.value}</title></circle>`;
  }).join("") : `<circle cx="64" cy="64" r="${r}" fill="none" stroke="var(--surface-2)" stroke-width="14"></circle>`;
  return `<svg width="128" height="128" viewBox="0 0 128 128" style="flex:none" aria-label="${esc(centerTop)} ${esc(centerSub)}">
    <circle cx="64" cy="64" r="${r}" fill="none" stroke="var(--surface-2)" stroke-width="14"></circle>
    ${arcs}
    <text x="64" y="61" text-anchor="middle" font-size="18" font-weight="700" fill="var(--text)">${esc(centerTop)}</text>
    <text x="64" y="77" text-anchor="middle" font-size="11" fill="var(--muted)">${esc(centerSub)}</text>
  </svg>`;
}

function edAcademicChartSvg(byGrade, hasMidCompare, selectedGrade) {
  const rows = byGrade.filter((x) => x.avgScore !== null || x.midAvg !== null);
  if (!rows.length) return `<p class="small muted">No scored marks entered in this division yet.</p>`;
  const W = Math.max(540, rows.length * 56 + 64);
  const H = 228, padL = 36, padR = 16, padT = 22, padB = 34;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const yOf = (v) => padT + plotH - (Math.max(0, Math.min(100, v)) / 100) * plotH;
  const slotW = plotW / rows.length;
  const grid = [0, 40, 60, 80, 100].map((v) => {
    const y = yOf(v);
    const isPass = v === 60;
    return `<line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" stroke="${isPass ? "var(--warn)" : "var(--border)"}" stroke-dasharray="${isPass ? "4 3" : "none"}" stroke-width="${isPass ? "1.2" : "1"}" opacity="${isPass ? "0.75" : "0.7"}"></line>
      <text x="${padL - 6}" y="${(y + 3.5).toFixed(1)}" text-anchor="end" font-size="10.5" fill="${isPass ? "var(--warn)" : "var(--muted)"}">${v}</text>`;
  }).join("");

  const bars = rows.map((x, i) => {
    const cx = padL + i * slotW + slotW / 2;
    const bw = hasMidCompare ? Math.min(18, slotW * 0.32) : Math.min(28, slotW * 0.52);
    const sel = x.g === selectedGrade;
    let shapes = "";
    if (hasMidCompare) {
      if (x.midAvg !== null) {
        const y = yOf(x.midAvg), h = Math.max(2, padT + plotH - y);
        shapes += `<rect x="${(cx - bw - 1.5).toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${h.toFixed(1)}" rx="3" fill="var(--muted)" opacity="0.4"><title>${esc(x.g)} Midterm avg: ${x.midAvg.toFixed(1)}%</title></rect>`;
      }
      if (x.avgScore !== null) {
        const y = yOf(x.avgScore), h = Math.max(2, padT + plotH - y);
        const col = x.avgScore < 60 ? "var(--bad)" : sel ? "var(--ok)" : "var(--accent)";
        shapes += `<rect x="${(cx + 1.5).toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${h.toFixed(1)}" rx="3" fill="${col}"><title>${esc(x.g)} Final avg: ${x.avgScore.toFixed(1)}%${x.delta !== null ? ` (${x.delta >= 0 ? "+" : ""}${x.delta.toFixed(1)} vs Midterm)` : ""}</title></rect>`;
        shapes += `<text x="${(cx + 1.5 + bw / 2).toFixed(1)}" y="${(y - 5).toFixed(1)}" text-anchor="middle" font-size="10.5" font-weight="600" fill="var(--text)">${x.avgScore.toFixed(0)}</text>`;
      }
    } else if (x.avgScore !== null) {
      const y = yOf(x.avgScore), h = Math.max(2, padT + plotH - y);
      const col = x.avgScore < 60 ? "var(--bad)" : sel ? "var(--ok)" : "var(--accent)";
      shapes += `<rect x="${(cx - bw / 2).toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${h.toFixed(1)}" rx="3" fill="${col}"><title>${esc(x.g)} avg: ${x.avgScore.toFixed(1)}% · Pass rate: ${x.passRate ?? "–"}%</title></rect>`;
      shapes += `<text x="${cx.toFixed(1)}" y="${(y - 5).toFixed(1)}" text-anchor="middle" font-size="10.5" font-weight="600" fill="var(--text)">${x.avgScore.toFixed(1)}</text>`;
    }
    return `<g class="ed-clickbar" data-ed-grade="${esc(x.g)}">
      ${sel ? `<rect x="${(padL + i * slotW + 2).toFixed(1)}" y="${padT}" width="${(slotW - 4).toFixed(1)}" height="${plotH}" rx="4" fill="var(--accent-soft)" opacity="0.55"></rect>` : ""}
      ${shapes}
      <text x="${cx.toFixed(1)}" y="${H - 12}" text-anchor="middle" font-size="11.5" font-weight="${sel ? "700" : "500"}" fill="${sel ? "var(--accent)" : "var(--text)"}">${esc(x.g)}</text>
    </g>`;
  }).join("");

  return `<div class="ed-chart-wrap"><svg class="ed-svg" viewBox="0 0 ${W} ${H}" role="img" aria-label="Academic averages by grade">${grid}${bars}</svg></div>
    <div class="ed-legend">
      ${hasMidCompare ? `<span><i style="background:var(--muted);opacity:.45"></i>Midterm avg</span><span><i style="background:var(--accent)"></i>Final avg</span>` : `<span><i style="background:var(--accent)"></i>Current period average</span>`}
      <span><i style="background:var(--warn)"></i>60% WZFS pass benchmark</span>
      <span style="margin-left:auto">Click any grade bar to inspect students</span>
    </div>`;
}

function edStackedGradeChartSvg(items, seriesA, seriesB, selectedGrade, ariaLabel) {
  const maxVal = Math.max(1, ...items.map((x) => (x.a || 0) + (x.b || 0)));
  const W = Math.max(520, items.length * 52 + 56);
  const H = 205, padL = 34, padR = 14, padT = 20, padB = 32;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const slotW = plotW / Math.max(1, items.length);
  const bw = Math.min(26, slotW * 0.54);
  const yOf = (v) => padT + plotH - (v / maxVal) * plotH;
  const ticks = [0, Math.ceil(maxVal / 2), maxVal];
  const grid = [...new Set(ticks)].map((v) => {
    const y = yOf(v);
    return `<line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" stroke="var(--border)" stroke-width="1" opacity="0.7"></line>
      <text x="${padL - 6}" y="${(y + 3.5).toFixed(1)}" text-anchor="end" font-size="10.5" fill="var(--muted)">${v}</text>`;
  }).join("");
  const bars = items.map((x, i) => {
    const cx = padL + i * slotW + slotW / 2;
    const tot = (x.a || 0) + (x.b || 0);
    const sel = x.g === selectedGrade;
    const hA = (x.a / maxVal) * plotH;
    const hB = (x.b / maxVal) * plotH;
    const yA = padT + plotH - hA;
    const yB = yA - hB;
    return `<g class="ed-clickbar" data-ed-grade="${esc(x.g)}">
      ${x.a ? `<rect x="${(cx - bw / 2).toFixed(1)}" y="${yA.toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(1, hA).toFixed(1)}" rx="2" fill="${seriesA.color}"><title>${esc(x.g)} ${esc(seriesA.label)}: ${x.a}</title></rect>` : ""}
      ${x.b ? `<rect x="${(cx - bw / 2).toFixed(1)}" y="${yB.toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(1, hB).toFixed(1)}" rx="2" fill="${seriesB.color}"><title>${esc(x.g)} ${esc(seriesB.label)}: ${x.b}</title></rect>` : ""}
      ${tot ? `<text x="${cx.toFixed(1)}" y="${(Math.min(yA, yB) - 5).toFixed(1)}" text-anchor="middle" font-size="10.5" font-weight="600" fill="var(--text)">${tot}</text>` : ""}
      <text x="${cx.toFixed(1)}" y="${H - 11}" text-anchor="middle" font-size="11.5" font-weight="${sel ? "700" : "500"}" fill="${sel ? "var(--accent)" : "var(--text)"}">${esc(x.g)}</text>
    </g>`;
  }).join("");
  return `<div class="ed-chart-wrap"><svg class="ed-svg" viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(ariaLabel)}">${grid}${bars}</svg></div>
    <div class="ed-legend">
      <span><i style="background:${seriesA.color}"></i>${esc(seriesA.label)}</span>
      <span><i style="background:${seriesB.color}"></i>${esc(seriesB.label)}</span>
    </div>`;
}

function edPdeCardsChartSvg(byGrade, selectedGrade) {
  const rows = byGrade.filter((x) => x.pde);
  if (!rows.length) return `<p class="small muted">No PDE card data available yet.</p>`;
  const maxVal = Math.max(1, ...rows.map((x) => Math.max(x.pde.green, x.pde.yellow)));
  const W = Math.max(520, rows.length * 54 + 56);
  const H = 205, padL = 36, padR = 14, padT = 20, padB = 32;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const slotW = plotW / rows.length;
  const bw = Math.min(16, slotW * 0.3);
  const yOf = (v) => padT + plotH - (v / maxVal) * plotH;
  const ticks = [...new Set([0, Math.ceil(maxVal / 2), maxVal])];
  const grid = ticks.map((v) => {
    const y = yOf(v);
    return `<line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" stroke="var(--border)" stroke-width="1" opacity="0.7"></line>
      <text x="${padL - 6}" y="${(y + 3.5).toFixed(1)}" text-anchor="end" font-size="10.5" fill="var(--muted)">${v}</text>`;
  }).join("");
  const bars = rows.map((x, i) => {
    const cx = padL + i * slotW + slotW / 2;
    const sel = x.g === selectedGrade;
    const gH = (x.pde.green / maxVal) * plotH, yH = (x.pde.yellow / maxVal) * plotH;
    const gY = padT + plotH - gH, yY = padT + plotH - yH;
    return `<g class="ed-clickbar" data-ed-grade="${esc(x.g)}">
      ${x.pde.green ? `<rect x="${(cx - bw - 1.5).toFixed(1)}" y="${gY.toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(2, gH).toFixed(1)}" rx="2" fill="var(--ok)"><title>${esc(x.g)} Green cards: ${x.pde.green}</title></rect>` : ""}
      ${x.pde.yellow ? `<rect x="${(cx + 1.5).toFixed(1)}" y="${yY.toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(2, yH).toFixed(1)}" rx="2" fill="var(--warn)"><title>${esc(x.g)} Yellow cards: ${x.pde.yellow} (L2:${x.pde.l2}, L3:${x.pde.l3}, L4:${x.pde.l4})</title></rect>` : ""}
      <text x="${cx.toFixed(1)}" y="${H - 11}" text-anchor="middle" font-size="11.5" font-weight="${sel ? "700" : "500"}" fill="${sel ? "var(--accent)" : "var(--text)"}">${esc(x.g)}</text>
    </g>`;
  }).join("");
  return `<div class="ed-chart-wrap"><svg class="ed-svg" viewBox="0 0 ${W} ${H}" role="img" aria-label="Green and Yellow cards by grade">${grid}${bars}</svg></div>
    <div class="ed-legend">
      <span><i style="background:var(--ok)"></i>Green cards</span>
      <span><i style="background:var(--warn)"></i>Yellow cards</span>
      <span style="margin-left:auto">Click a grade to inspect students</span>
    </div>`;
}

function edPdeGoalsChartSvg(byGrade, selectedGrade) {
  const rows = byGrade.filter((x) => x.pde && (x.pde.avgT !== null || x.pde.avgCur !== null));
  if (!rows.length) return `<p class="small muted">No PDE targets or core scores entered yet.</p>`;
  const W = Math.max(520, rows.length * 56 + 56);
  const H = 205, padL = 36, padR = 14, padT = 20, padB = 32;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const slotW = plotW / rows.length;
  const bw = Math.min(16, slotW * 0.3);
  const yOf = (v) => padT + plotH - (Math.max(0, Math.min(100, v)) / 100) * plotH;
  const grid = [0, 50, 75, 100].map((v) => {
    const y = yOf(v);
    return `<line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" stroke="var(--border)" stroke-width="1" opacity="0.7"></line>
      <text x="${padL - 6}" y="${(y + 3.5).toFixed(1)}" text-anchor="end" font-size="10.5" fill="var(--muted)">${v}</text>`;
  }).join("");
  const bars = rows.map((x, i) => {
    const cx = padL + i * slotW + slotW / 2;
    const sel = x.g === selectedGrade;
    let sh = "";
    if (x.pde.avgT !== null) {
      const y = yOf(x.pde.avgT), h = Math.max(2, padT + plotH - y);
      sh += `<rect x="${(cx - bw - 1.5).toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${h.toFixed(1)}" rx="2" fill="var(--muted)" opacity="0.45"><title>${esc(x.g)} Avg Target: ${x.pde.avgT.toFixed(1)}%</title></rect>`;
    }
    if (x.pde.avgCur !== null) {
      const y = yOf(x.pde.avgCur), h = Math.max(2, padT + plotH - y);
      const col = x.pde.avgT !== null && x.pde.avgCur >= x.pde.avgT ? "var(--ok)" : "var(--accent)";
      sh += `<rect x="${(cx + 1.5).toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${h.toFixed(1)}" rx="2" fill="${col}"><title>${esc(x.g)} Current Core Avg: ${x.pde.avgCur.toFixed(1)}%</title></rect>`;
    }
    return `<g class="ed-clickbar" data-ed-grade="${esc(x.g)}">
      ${sh}
      <text x="${cx.toFixed(1)}" y="${H - 11}" text-anchor="middle" font-size="11.5" font-weight="${sel ? "700" : "500"}" fill="${sel ? "var(--accent)" : "var(--text)"}">${esc(x.g)}</text>
    </g>`;
  }).join("");
  return `<div class="ed-chart-wrap"><svg class="ed-svg" viewBox="0 0 ${W} ${H}" role="img" aria-label="PDE Target vs Current Score by grade">${grid}${bars}</svg></div>
    <div class="ed-legend">
      <span><i style="background:var(--muted);opacity:.45"></i>Student Goal Target avg</span>
      <span><i style="background:var(--accent)"></i>Current Core avg</span>
      <span><i style="background:var(--ok)"></i>Meeting / exceeding target</span>
    </div>`;
}

// ── Segment Renderers ────────────────────────────────────────
function edCellBar(pctVal, text, color) {
  const p = Math.max(0, Math.min(100, pctVal || 0));
  return `<div class="ed-cell-bar"><span class="ed-cell-track"><i style="width:${p}%;background:${color}"></i></span><span>${esc(text)}</span></div>`;
}

function edApprovalCell(s) {
  if (isMidterm()) return `<span class="small muted">Final period</span>`;
  const status = !s.ok
    ? `<span class="small muted">Not yet</span>`
    : `<span class="small ed-sev-ok"><b>Approved ✓</b></span><div class="small muted">${esc(s.ok.byName)} · ${esc(s.ok.at.slice(0, 10))}</div>${s.changed ? `<div class="small ed-sev-warn">Changed since</div>` : ""}`;
  if (!canApproveGrade(s.g)) return status;
  const btn = s.ok && !s.changed
    ? `<button type="button" class="btn small no-print" data-ed-undo="${esc(s.g)}" style="margin-top:4px">Withdraw</button>`
    : `<button type="button" class="btn small ${s.ready ? "primary" : ""} no-print" data-ed-ok="${esc(s.g)}" style="margin-top:4px">${s.ok ? "Give again" : "Give go-ahead"}</button>`;
  return `${status}<div>${btn}</div>`;
}

function edRenderOverview(data) {
  const radarHtml = data.bottlenecks.length
    ? `<ul class="ed-radar">${data.bottlenecks.map((b) => `
        <li>
          <div>
            <div class="ed-radar-title ${b.sev === "bad" ? "ed-sev-bad" : b.sev === "warn" ? "ed-sev-warn" : "ed-sev-ok"}">${esc(b.title)}</div>
            <div class="ed-radar-meta">${esc(b.meta)}</div>
          </div>
          <button type="button" class="btn small no-print" data-radar-seg="${esc(b.seg)}" data-radar-g="${esc(b.grade)}" data-radar-f="${esc(b.filter)}">View →</button>
        </li>`).join("")}</ul>`
    : `<p class="small ed-sev-ok" style="margin:0"><b>Everything is on track.</b> No pending items or follow-ups in this scope.</p>`;

  const matrixHtml = `
    <div class="table-wrap" style="margin-bottom:0">
      <table class="ed-matrix">
        <thead>
          <tr>
            <th>Grade</th>
            <th class="num">Bobaes</th>
            <th>Subjects in</th>
            <th>Comments</th>
            <th class="num">Avg / ⚑</th>
            <th class="num">Awards</th>
            <th>PDE</th>
            <th>Go-ahead</th>
          </tr>
        </thead>
        <tbody>
          ${data.byGrade.map((s) => {
            const subCol = !s.classesTotal ? "var(--muted)" : s.c.open.length ? "var(--warn)" : "var(--ok)";
            const cmtCol = s.c.comments === s.n && s.n > 0 ? "var(--ok)" : s.c.comments > 0 ? "var(--accent)" : "var(--muted)";
            const trG = data.trSummary ? data.trSummary.trByGrade.find((t) => t.g === s.g) : null;
            const pdeTxt = s.pde ? `${s.pde.goalPct}% · ${s.pde.green}G/${s.pde.yellow}Y` : "–";
            return `<tr data-ed-grade="${esc(s.g)}" class="${ED.grade === s.g ? "ed-row-sel" : ""}">
              <td><b>${esc(s.g)}</b><div class="small muted">${esc(s.advisor || "No advisor")}</div></td>
              <td class="num">${s.n}</td>
              <td>${edCellBar(s.subPct, s.classesTotal ? `${s.classesSub}/${s.classesTotal}` : "0", subCol)}${s.c.missing ? `<div class="small ed-sev-warn">${s.c.missing} blank</div>` : ""}</td>
              <td>${edCellBar(s.cmtPct, `${s.c.comments}/${s.n}`, cmtCol)}</td>
              <td class="num">
                <b>${s.avgScore !== null ? `${s.avgScore.toFixed(1)}%` : "–"}</b>
                ${s.delta !== null ? `<div class="small ${s.delta >= 0 ? "ed-sev-ok" : "ed-sev-warn"}">${s.delta >= 0 ? "+" : ""}${s.delta.toFixed(1)} vs Mid</div>` : ""}
                ${s.concerns ? `<div class="small ed-sev-bad">⚑ ${s.concerns}</div>` : ""}
              </td>
              <td class="num">${s.gAwards.length}${s.gService.length ? `<div class="small muted">${s.gService.length} svc</div>` : ""}</td>
              <td class="small">${esc(pdeTxt)}${trG ? `<div class="small muted">Tr: ${trG.ready}/${trG.n}</div>` : ""}</td>
              <td>${edApprovalCell(s)}</td>
            </tr>`;
          }).join("")}
        </tbody>
      </table>
    </div>`;

  return `
    <div class="ed-grid-main">
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>School Readiness &amp; Health Matrix</h2>
          <span class="ed-panel-sub">Click any grade row to inspect students</span>
        </div>
        ${matrixHtml}
      </section>
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Items in Progress</h2>
          <span class="ed-panel-sub">${data.bottlenecks.length} item${data.bottlenecks.length === 1 ? "" : "s"} underway</span>
        </div>
        ${radarHtml}
      </section>
    </div>

    <div class="ed-grid-2">
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Academic Pulse by Grade</h2>
          <span class="ed-panel-sub">${data.hasMidCompare ? "Midterm vs. Final average shift" : `Current ${esc(P().period)} average`}</span>
        </div>
        ${edAcademicChartSvg(data.byGrade, data.hasMidCompare, ED.grade)}
      </section>
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Awards &amp; Service Points by Grade</h2>
          <span class="ed-panel-sub">${data.certAwards.length} certificates · ${data.serviceAwards.length} service points</span>
        </div>
        ${edStackedGradeChartSvg(
          data.byGrade.map((x) => ({ g: x.g, a: x.gCerts.length, b: x.gService.length })),
          { label: "Certificate awards", color: "var(--accent)" },
          { label: "Service points", color: "var(--ok)" },
          ED.grade,
          "Awards and service points by grade"
        )}
      </section>
    </div>`;
}

function edRenderReports(data) {
  const behLabels = [
    [1, "1 · Excellent", "var(--ok)"],
    [2, "2 · Good", "var(--accent)"],
    [3, "3 · Satisfactory", "var(--warn)"],
    [4, "4 · Needs Improvement", "var(--bad)"],
  ];
  return `
    <div class="ed-stat-strip">
      <div class="ed-stat"><div class="k">School Average</div><div class="v">${data.schoolAvg !== null ? `${data.schoolAvg.toFixed(1)}%` : "–"}</div><div class="s">${data.schoolDelta !== null ? `${data.schoolDelta >= 0 ? "+" : ""}${data.schoolDelta.toFixed(1)} pts vs Midterm` : `${esc(P().period)} period`}</div></div>
      <div class="ed-stat"><div class="k">Pass Rate (≥ 60%)</div><div class="v">${data.schoolPassRate !== null ? `${data.schoolPassRate}%` : "–"}</div><div class="s">${data.totClasses} classes tracked</div></div>
      <div class="ed-stat"><div class="k">Good / Excellent Behaviour</div><div class="v">${data.goodBehPct !== null ? `${data.goodBehPct}%` : "–"}</div><div class="s">${data.totBeh} rated marks</div></div>
      <div class="ed-stat"><div class="k">Flagged Concerns</div><div class="v ${data.totConcerns ? "ed-sev-bad" : "ed-sev-ok"}">${data.totConcerns}</div><div class="s">${data.totBlank} blank cells remaining</div></div>
      <div class="ed-stat"><div class="k">Principal Go-Ahead</div><div class="v">${data.gradesApproved} / ${data.grades.length}</div><div class="s">${data.gradesReady} complete &amp; ready</div></div>
    </div>

    <div class="ed-grid-2">
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>${data.hasMidCompare ? "Midterm vs. Final Grade Averages" : "Grade Averages & Pass Benchmark"}</h2>
          <span class="ed-panel-sub">Click any bar to drill into the grade</span>
        </div>
        ${edAcademicChartSvg(data.byGrade, data.hasMidCompare, ED.grade)}
      </section>
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Behaviour Rating Distribution (1–4)</h2>
          <span class="ed-panel-sub">${data.totBeh} entries across active scope</span>
        </div>
        ${data.totBeh ? behLabels.map(([k, lbl, col]) => {
          const cnt = data.behCounts[k] || 0;
          const pct = edPct(cnt, data.totBeh);
          return `<div class="ed-hbar-row">
            <span class="ed-hbar-label">${esc(lbl)}</span>
            <div class="ed-hbar-track"><div class="ed-hbar-fill" style="width:${pct}%;background:${col}"></div></div>
            <span class="ed-hbar-val">${pct}%</span>
          </div>`;
        }).join("") : `<p class="small muted">No behaviour ratings entered yet.</p>`}
        <p class="small muted" style="margin:10px 0 0">Counts: ${behLabels.map(([k, l]) => `${l.split(" · ")[1]} ${data.behCounts[k] || 0}`).join(" · ")}</p>
      </section>
    </div>

    <section class="ed-panel">
      <div class="ed-panel-head">
        <h2>Grade Completion &amp; Principal Go-Ahead</h2>
        <span class="ed-panel-sub">${data.midMode ? "Midterm PTC progress — Go-ahead opens at Final" : "Give go-ahead once a grade's classes, marks, and comments are complete"}</span>
      </div>
      <div class="table-wrap" style="margin-bottom:0">
        <table class="ed-matrix">
          <thead><tr><th>Grade</th><th class="num">Bobaes</th><th>Classes Submitted</th><th class="num">Blank</th><th>Advisor Comments</th><th class="num">Avg</th><th class="num">Pass %</th><th>Go-ahead</th></tr></thead>
          <tbody>
            ${data.byGrade.map((s) => `<tr data-ed-grade="${esc(s.g)}" class="${ED.grade === s.g ? "ed-row-sel" : ""}">
              <td><b>${esc(s.g)}</b><div class="small muted">${esc(s.advisor || "–")}</div></td>
              <td class="num">${s.n}</td>
              <td>${edCellBar(s.subPct, `${s.classesSub}/${s.classesTotal}`, !s.classesTotal ? "var(--muted)" : s.c.open.length ? "var(--warn)" : "var(--ok)")}</td>
              <td class="num ${s.c.missing ? "ed-sev-warn" : ""}">${s.c.missing}</td>
              <td>${edCellBar(s.cmtPct, `${s.c.comments}/${s.n}`, s.c.comments === s.n && s.n ? "var(--ok)" : "var(--accent)")}</td>
              <td class="num"><b>${s.avgScore !== null ? `${s.avgScore.toFixed(1)}%` : "–"}</b></td>
              <td class="num">${s.passRate !== null ? `${s.passRate}%` : "–"}</td>
              <td>${edApprovalCell(s)}</td>
            </tr>`).join("")}
          </tbody>
        </table>
      </div>
    </section>

    <section class="ed-panel">
      <div class="ed-panel-head">
        <h2>Flagged Academic Concerns (⚑)</h2>
        <span class="ed-panel-sub">${data.concernItems.length} flagged across active scope</span>
      </div>
      ${data.concernItems.length ? `<div class="table-wrap" style="margin-bottom:0">
        <table class="ed-matrix">
          <thead><tr><th>Grade</th><th>Bobae</th><th>Subject</th><th class="num">Score / Beh</th><th>Teacher Remark</th><th>Teacher</th></tr></thead>
          <tbody>
            ${data.concernItems.slice(0, 40).map((c) => `<tr data-ed-grade="${esc(c.g)}" data-ed-filter="concerns">
              <td><b>${esc(c.g)}</b></td>
              <td><b>${esc(c.name)}</b><div class="small muted">${esc(c.fullName)}</div></td>
              <td>${esc(c.subject)}</td>
              <td class="num">${c.score !== null ? c.score : "–"} / ${c.beh !== null ? c.beh : "–"}</td>
              <td class="small">${esc(c.remark || "No remark entered")}</td>
              <td class="small muted">${esc(c.teacher)}</td>
            </tr>`).join("")}
          </tbody>
        </table>
      </div>${data.concernItems.length > 40 ? `<p class="small muted" style="margin:8px 0 0">Showing first 40 of ${data.concernItems.length} flagged concerns. Filter by division or click a grade above to view all.</p>` : ""}`
        : `<p class="small ed-sev-ok" style="margin:0">No academic concerns flagged in this scope.</p>`}
    </section>`;
}

function edRenderAwards(data) {
  const maxCat = Math.max(1, ...data.topCats.map(([, n]) => n));
  const maxCv = Math.max(1, ...data.coreValues.map(([, n]) => n));
  const pipeSegs = [
    { label: "Printed", value: data.certPrinted, color: "var(--ok)" },
    { label: "Verified & ready", value: data.certReady, color: "var(--accent)" },
    { label: "Awaiting dept rep", value: data.certWaiting, color: "var(--warn)" },
    { label: "Already prepared", value: data.certPrepared, color: "var(--muted)" },
  ];
  return `
    <div class="ed-stat-strip">
      <div class="ed-stat"><div class="k">Total Awards Given</div><div class="v">${data.scopedAwards.length}</div><div class="s">${P().semester} ${P().academicYear}</div></div>
      <div class="ed-stat"><div class="k">Certificate Awards</div><div class="v">${data.certAwards.length}</div><div class="s">${data.certPrepared} already prepared on paper</div></div>
      <div class="ed-stat"><div class="k">Service Points Entries</div><div class="v">${data.serviceAwards.length}</div><div class="s">Printed in report card service section</div></div>
      <div class="ed-stat"><div class="k">Certificates Printed</div><div class="v">${data.certPrintPct}%</div><div class="s">${data.certPrinted} of ${data.certPrintableTotal} printable</div></div>
      <div class="ed-stat"><div class="k">Awaiting Dept Verification</div><div class="v ${data.certWaiting ? "ed-sev-warn" : "ed-sev-ok"}">${data.certWaiting}</div><div class="s">${data.certReady} verified &amp; ready to print</div></div>
    </div>

    <div class="ed-grid-2">
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Awards &amp; Service Points by Grade</h2>
          <span class="ed-panel-sub">Click any grade bar to view recipients</span>
        </div>
        ${edStackedGradeChartSvg(
          data.byGrade.map((x) => ({ g: x.g, a: x.gCerts.length, b: x.gService.length })),
          { label: "Certificate awards", color: "var(--accent)" },
          { label: "Service points", color: "var(--ok)" },
          ED.grade,
          "Awards and service points by grade"
        )}
      </section>
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Certificate Printing Pipeline</h2>
          <span class="ed-panel-sub">${data.certAwards.length} total certificate awards</span>
        </div>
        <div style="display:flex; align-items:center; gap:20px; flex-wrap:wrap">
          ${edDonutSvg(pipeSegs, `${data.certPrintPct}%`, "Printed")}
          <div style="flex:1; min-width:190px">
            ${pipeSegs.map((s) => `<div class="ed-hbar-row" style="grid-template-columns: 125px 1fr 44px">
              <span class="ed-hbar-label">${esc(s.label)}</span>
              <div class="ed-hbar-track"><div class="ed-hbar-fill" style="width:${edPct(s.value, Math.max(1, data.certAwards.length))}%;background:${s.color}"></div></div>
              <span class="ed-hbar-val">${s.value}</span>
            </div>`).join("")}
          </div>
        </div>
      </section>
    </div>

    <div class="ed-grid-2">
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Top Award Categories</h2>
          <span class="ed-panel-sub">Distribution across ${data.topCats.length} active categories</span>
        </div>
        ${data.topCats.length ? data.topCats.map(([cat, n]) => `<div class="ed-hbar-row">
          <span class="ed-hbar-label" title="${esc(cat)}">${esc(cat)}</span>
          <div class="ed-hbar-track"><div class="ed-hbar-fill" style="width:${edPct(n, maxCat)}%;background:var(--accent)"></div></div>
          <span class="ed-hbar-val">${n}</span>
        </div>`).join("") : `<p class="small muted">No awards given yet this semester.</p>`}
      </section>
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Core Value Awards Breakdown</h2>
          <span class="ed-panel-sub">${data.coreValues.reduce((t, [, n]) => t + n, 0)} Core Value recognitions</span>
        </div>
        ${data.coreValues.length ? data.coreValues.map(([val, n]) => `<div class="ed-hbar-row">
          <span class="ed-hbar-label" title="${esc(val)}">${esc(val)}</span>
          <div class="ed-hbar-track"><div class="ed-hbar-fill" style="width:${edPct(n, maxCv)}%;background:var(--ok)"></div></div>
          <span class="ed-hbar-val">${n}</span>
        </div>`).join("") : `<p class="small muted">No Core Value awards recorded yet in this scope.</p>`}
      </section>
    </div>`;
}

function edRenderTranscripts(data) {
  if (!data.hsGrades.length) {
    return `<section class="ed-panel"><p class="small muted" style="margin:0">High School Transcripts apply to Grades 9–12. Switch the division filter to <b>All</b> or <b>High School</b> to view transcript readiness.</p></section>`;
  }
  if (ED.trState === "loading" || ED.trState === "idle") {
    return `<section class="ed-panel"><p class="small muted" style="margin:0">Loading Grade 9–12 transcript history, credit rules, and GPA summary from SharePoint…</p></section>`;
  }
  if (ED.trState === "restricted") {
    return `<section class="ed-panel"><h2 style="margin-top:0">High School Transcripts (Restricted)</h2><p class="small muted" style="margin:0">${esc(ED.trErr || "Transcript lists are restricted to Leadership (Site Owners), Admin team, and Transcripts team.")}</p></section>`;
  }
  if (ED.trState === "error" || !data.trSummary) {
    return `<section class="ed-panel">${notice("error", esc(ED.trErr || "Couldn't load transcript records."))}<button type="button" class="btn small" id="edRetryTr">Retry loading transcripts</button></section>`;
  }
  const T = data.trSummary;
  const donutSegs = [
    { label: "Ready to print", value: T.totReady, color: "var(--ok)" },
    { label: "Missing prior years", value: T.totMissPrior, color: "var(--warn)" },
    { label: "Missing details / credits", value: T.totMissFix, color: "var(--bad)" },
  ];
  const maxBand = Math.max(1, ...T.gpaBands.map((b) => b.count));

  return `
    <div class="ed-stat-strip">
      <div class="ed-stat"><div class="k">${esc(T.focusLabel)} Students</div><div class="v">${T.totHs}</div><div class="s">High School transcript cohort</div></div>
      <div class="ed-stat"><div class="k">Ready to Print</div><div class="v ${T.readyPct === 100 ? "ed-sev-ok" : ""}">${T.totReady} / ${T.totHs}</div><div class="s">${T.readyPct}% complete</div></div>
      <div class="ed-stat"><div class="k">Missing Prior Years</div><div class="v ${T.totMissPrior ? "ed-sev-warn" : "ed-sev-ok"}">${T.totMissPrior}</div><div class="s">Need pre-2026 G9–G11 history</div></div>
      <div class="ed-stat"><div class="k">Missing Details / Credits</div><div class="v ${T.totMissFix ? "ed-sev-bad" : "ed-sev-ok"}">${T.totMissFix}</div><div class="s">Gender, grad date, or credit rules</div></div>
      <div class="ed-stat"><div class="k">Mean Cumulative GPA</div><div class="v">${T.avgCumGpa !== null ? T.avgCumGpa.toFixed(2) : "–"}</div><div class="s">${T.gpaMode === "banded" ? "Banded 4.0 scale" : "Linear 4.0 scale"} · ${T.gpaCount} computed</div></div>
    </div>

    <div class="ed-grid-2">
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Transcript Readiness (${esc(T.focusLabel)})</h2>
          ${canTranscript() ? `<button type="button" class="btn small no-print" id="edOpenTrStudio">Open Transcript Studio →</button>` : `<span class="ed-panel-sub">Read-only overview</span>`}
        </div>
        <div style="display:flex; align-items:center; gap:20px; flex-wrap:wrap; margin-bottom:14px">
          ${edDonutSvg(donutSegs, `${T.readyPct}%`, "Ready")}
          <div style="flex:1; min-width:190px">
            ${donutSegs.map((s) => `<div class="ed-hbar-row" style="grid-template-columns: 145px 1fr 44px">
              <span class="ed-hbar-label">${esc(s.label)}</span>
              <div class="ed-hbar-track"><div class="ed-hbar-fill" style="width:${edPct(s.value, Math.max(1, T.totHs))}%;background:${s.color}"></div></div>
              <span class="ed-hbar-val">${s.value}</span>
            </div>`).join("")}
          </div>
        </div>
        <div class="table-wrap" style="margin-bottom:0">
          <table class="ed-matrix">
            <thead><tr><th>Grade</th><th class="num">Students</th><th class="num">Ready</th><th class="num">Missing Yrs</th><th class="num">Fix Details</th><th class="num">Avg GPA</th></tr></thead>
            <tbody>
              ${T.trByGrade.map((r) => `<tr data-ed-grade="${esc(r.g)}" class="${ED.grade === r.g ? "ed-row-sel" : ""}">
                <td><b>${esc(r.g)}</b></td>
                <td class="num">${r.n}</td>
                <td class="num ed-sev-ok"><b>${r.ready}</b></td>
                <td class="num ${r.missPrior ? "ed-sev-warn" : ""}">${r.missPrior}</td>
                <td class="num ${r.missFix ? "ed-sev-bad" : ""}">${r.missFix}</td>
                <td class="num"><b>${r.avgGpa !== null ? r.avgGpa.toFixed(2) : "–"}</b></td>
              </tr>`).join("")}
            </tbody>
          </table>
        </div>
      </section>
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Cumulative GPA Distribution (4.0 Scale)</h2>
          <span class="ed-panel-sub">${T.gpaCount} student${T.gpaCount === 1 ? "" : "s"} with computed GPA</span>
        </div>
        ${T.gpaCount ? T.gpaBands.map((b) => `<div class="ed-hbar-row" style="grid-template-columns: 110px 1fr 72px">
          <span class="ed-hbar-label">${esc(b.label)}</span>
          <div class="ed-hbar-track"><div class="ed-hbar-fill" style="width:${edPct(b.count, maxBand)}%;background:${b.color}"></div></div>
          <span class="ed-hbar-val">${b.count} (${edPct(b.count, T.gpaCount)}%)</span>
        </div>`).join("") : `<p class="small muted">No final High School marks or historical records computed yet. Reminder: Midterm scores do not count toward transcripts until Final marks are entered.</p>`}
        <p class="small muted" style="margin:12px 0 0">Click any High School grade on the left to inspect each student's transcript status and GPA.</p>
      </section>
    </div>`;
}

function edRenderPde(data) {
  if (S.pde && S.pde.loading && !S.pde.loaded) {
    return `<section class="ed-panel"><p class="small muted" style="margin:0">Loading PDE goals and behaviour cards…</p></section>`;
  }
  if (!data.pdeSummary) {
    return `<section class="ed-panel"><p class="small muted" style="margin:0">PDE data is not available for this account or site yet.</p></section>`;
  }
  const Pde = data.pdeSummary;
  const gTiers = greenTiersList();
  return `
    <div class="ed-stat-strip">
      <div class="ed-stat"><div class="k">Goals Set</div><div class="v">${Pde.goalPct}%</div><div class="s">${Pde.set} / ${Pde.slots} subject goals</div></div>
      <div class="ed-stat"><div class="k">Target vs. Current</div><div class="v">${Pde.avgCur !== null ? `${Pde.avgCur.toFixed(1)}%` : "–"}</div><div class="s">${Pde.avgT !== null ? `Target ${Pde.avgT.toFixed(1)}%${Pde.delta !== null ? ` (${Pde.delta >= 0 ? "+" : ""}${Pde.delta.toFixed(1)})` : ""}` : "No targets yet"}</div></div>
      <div class="ed-stat"><div class="k">Green Cards</div><div class="v ed-sev-ok">${Pde.green}</div><div class="s">${Pde.greenQualified} students at award tier</div></div>
      <div class="ed-stat"><div class="k">Yellow Cards</div><div class="v ${Pde.yellow ? "ed-sev-warn" : "ed-sev-ok"}">${Pde.yellow}</div><div class="s">L2: ${Pde.l2} · L3: ${Pde.l3} · L4: ${Pde.l4}</div></div>
      <div class="ed-stat"><div class="k">Zero-Yellow Behaviour</div><div class="v">${Pde.exBehPct}%</div><div class="s">${Pde.tokenQualified} English Token qualified</div></div>
    </div>

    <div class="ed-grid-2">
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Goal Target vs. Current Core Average</h2>
          <span class="ed-panel-sub">Green bars meet or exceed student goals</span>
        </div>
        ${edPdeGoalsChartSvg(data.byGrade, ED.grade)}
      </section>
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>Green vs. Yellow Cards by Grade</h2>
          <span class="ed-panel-sub">Positive recognition vs. behaviour interventions</span>
        </div>
        ${edPdeCardsChartSvg(data.byGrade, ED.grade)}
      </section>
    </div>

    <div class="ed-grid-2">
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>PDE Award &amp; English Token Pipeline</h2>
          ${tabsFor().some(([k]) => k === "pde") ? `<button type="button" class="btn small no-print" id="edOpenPdeTab">Open full PDE →</button>` : ""}
        </div>
        <p class="small muted" style="margin:0 0 8px"><b>Green Card Tiers:</b> ${gTiers.map((t) => `${t.tier} (≥${t.min}): <b>${Pde.greenCounts[t.tier] || 0}</b>`).join(" · ")}</p>
        <p class="small muted" style="margin:0 0 8px"><b>English Token Tiers:</b> Gold: <b>${Pde.tokCounts.Gold}</b> · Silver: <b>${Pde.tokCounts.Silver}</b> · Bronze: <b>${Pde.tokCounts.Bronze}</b>${Pde.l4Blocked ? ` · <span class="ed-sev-bad">${Pde.l4Blocked} blocked by L4</span>` : ""}</p>
        <p class="small muted" style="margin:0"><b>Core Value Recognitions:</b> ${data.coreValues.length ? data.coreValues.map(([v, n]) => `${esc(v)} (${n})`).join(" · ") : "None recorded yet this semester"}</p>
      </section>
      <section class="ed-panel">
        <div class="ed-panel-head">
          <h2>PDE Watchlist</h2>
          <span class="ed-panel-sub">${Pde.watch.length} student${Pde.watch.length === 1 ? "" : "s"} needing follow-up</span>
        </div>
        ${Pde.watch.length ? `<div class="table-wrap" style="margin-bottom:0; max-height:240px; overflow-y:auto">
          <table class="ed-matrix">
            <thead><tr><th>Grade</th><th>Bobae</th><th class="num">Goals</th><th class="num">Cards</th><th>Signal</th></tr></thead>
            <tbody>
              ${Pde.watch.slice(0, 20).map((w) => `<tr data-ed-grade="${esc(w.g)}">
                <td><b>${esc(w.g)}</b></td>
                <td>${esc(w.name)}</td>
                <td class="num">${w.gSet}/${w.gTot}</td>
                <td class="num">${w.green}G / ${w.yellow}Y</td>
                <td class="small ${w.mal ? "ed-sev-bad" : w.yellow ? "ed-sev-warn" : "muted"}">${w.mal ? "Level 4 alert" : w.yellow ? `${w.yellow} Yellow` : "Goals low"}</td>
              </tr>`).join("")}
            </tbody>
          </table>
        </div>` : `<p class="small ed-sev-ok" style="margin:0">No students currently on the PDE watchlist.</p>`}
      </section>
    </div>`;
}

// ── Unified Grade & Student Drill-Down Panel ─────────────────
function edRenderDrillDown(data, g) {
  const sum = data.byGrade.find((x) => x.g === g);
  if (!sum) return "";
  const rows = S.marks[g] || [];
  const midRows = (S.midMarks || {})[g] || [];
  const order = (r) => { const x = S.subjects.find((s) => s.f.Grade === g && s.f.Title === r.f.Subject); return x ? (x.f.SortOrder ?? 999) : 999; };
  const scale = (v) => (blank(v) ? "–" : esc(v));
  const q = lc(ED.stuSearch);
  const canEditComment = canAdvise(g);
  const showTrCol = Boolean(data.trSummary && (trGradeNum(g) || 0) >= 9);
  const showPdeCol = Boolean(S.pde && S.pde.loaded && typeof greenTotal === "function");

  const students = rosterFor(g).filter((st) => {
    const id = st.f.Title;
    if (q && !lc(`${st.f.FullName} ${st.f.CalledName} ${id}`).includes(q)) return false;
    const mine = rows.filter((r) => r.f.StudentID === id);
    if (ED.stuFilter === "concerns") return mine.some((r) => r.f.Concern);
    if (ED.stuFilter === "missing") return mine.some((r) => blank(r.f.Score) || blank(r.f.Behaviour)) || !S.comments.some((c) => c.f.StudentID === id && c.f.Grade === g && (c.f.Comment || "").trim());
    return true;
  });

  return `
    <section class="ed-panel" id="edDrillDown">
      <div class="ed-panel-head">
        <div>
          <h2 style="margin:0">${esc(g)} · ${esc(sum.advisor || "No advisor")}</h2>
          <div class="ed-meta" style="margin-top:3px">
            <span><b>${sum.n}</b> bobaes</span>
            <span aria-hidden="true">·</span>
            <span>Avg <b>${sum.avgScore !== null ? `${sum.avgScore.toFixed(1)}%` : "–"}</b></span>
            <span aria-hidden="true">·</span>
            <span>Classes <b>${sum.classesSub}/${sum.classesTotal}</b> in</span>
            <span aria-hidden="true">·</span>
            <span>Comments <b>${sum.c.comments}/${sum.n}</b></span>
            ${sum.concerns ? `<span aria-hidden="true">·</span><span class="ed-sev-bad"><b>⚑ ${sum.concerns} concerns</b></span>` : ""}
          </div>
        </div>
        <div class="tr-actions-bar no-print">
          ${canApproveGrade(g) && !isMidterm() ? (sum.ok && !sum.changed
            ? `<button type="button" class="btn small" data-ed-undo="${esc(g)}">Withdraw go-ahead</button>`
            : `<button type="button" class="btn small ${sum.ready ? "primary" : ""}" data-ed-ok="${esc(g)}">${sum.ok ? "Give go-ahead again" : "Give go-ahead"}</button>`) : ""}
          ${tabsFor().some(([k]) => k === "advisor") ? `<button type="button" class="btn small" id="edOpenAdv">${canEditComment ? "Open Advisor view →" : "Advisor view →"}</button>` : ""}
          <button type="button" class="btn small" id="edCloseDrill">Close</button>
        </div>
      </div>

      <div class="row no-print" style="margin-bottom:10px; align-items:center">
        <div class="ed-tabs" role="group" aria-label="Filter students">
          <button type="button" data-ed-sf="all" aria-pressed="${ED.stuFilter === "all"}">All (${sum.n})</button>
          <button type="button" data-ed-sf="concerns" aria-pressed="${ED.stuFilter === "concerns"}">Flagged ⚑ (${new Set(rows.filter((r) => r.f.Concern).map((r) => r.f.StudentID)).size})</button>
          <button type="button" data-ed-sf="missing" aria-pressed="${ED.stuFilter === "missing"}">Missing marks / comment</button>
        </div>
        <input type="search" id="edStuSearch" placeholder="Find student in ${esc(g)}…" value="${esc(ED.stuSearch)}" style="max-width:240px; margin-left:auto">
      </div>

      <div class="table-wrap" style="margin-bottom:0">
        <table>
          <thead>
            <tr>
              <th style="width:190px">Bobae</th>
              <th>Marks (Score / Beh${data.hasMidCompare ? " · Mid" : ""})</th>
              <th style="width:28%">Advisor Comment</th>
              <th>Awards</th>
              ${showPdeCol ? `<th>PDE</th>` : ""}
              ${showTrCol ? `<th>Transcript</th>` : ""}
              ${canEditComment ? `<th></th>` : ""}
            </tr>
          </thead>
          <tbody>
            ${students.map((st) => {
              const id = st.f.Title;
              const mine = rows.filter((r) => r.f.StudentID === id).sort((a, b) => order(a) - order(b));
              const midMap = new Map(midRows.filter((r) => r.f.StudentID === id && !blank(r.f.Score)).map((r) => [subjectDisplay(r.f), Number(r.f.Score)]));
              const cm = S.comments.find((c) => c.f.StudentID === id && c.f.Grade === g);
              const aw = S.awards.filter((a) => a.f.StudentID === id);
              const sb = showPdeCol ? pdeSubjectsFor(g) : [];
              const pdeSet = showPdeCol ? sb.filter((y) => goalOf(id, y)).length : 0;
              const trRec = showTrCol ? data.trSummary.bySid.get(id) : null;
              return `<tr data-sid="${esc(id)}">
                <td><div class="who-cell">${photo(id, 36)}<div><b>${esc(st.f.CalledName || st.f.FullName)}</b><div class="small muted">${esc(st.f.FullName)}</div></div></div></td>
                <td class="small" style="line-height:1.7">${mine.map((r) => {
                  const sub = subjectDisplay(r.f);
                  const mv = data.hasMidCompare && midMap.has(sub) ? ` <span class="muted">(${midMap.get(sub)})</span>` : "";
                  const cls = r.f.Concern ? "ed-sev-bad" : (blank(r.f.Score) || blank(r.f.Behaviour)) ? "ed-sev-warn" : "";
                  return `<span class="${cls}" title="${esc(r.byName)}${r.f.Remark ? " — " + esc(r.f.Remark) : ""}" style="display:inline-block;margin-right:10px"><b>${esc(sub)}</b> ${scale(r.f.Score)}/${scale(r.f.Behaviour)}${mv}${r.f.Concern ? " ⚑" : ""}</span>`;
                }).join("") || `<span class="muted">No marks yet</span>`}</td>
                <td class="small">${canEditComment
                  ? `<textarea class="cmt" rows="2" maxlength="1200">${esc(cm?.f.Comment || "")}</textarea>`
                  : (cm?.f.Comment ? esc(cm.f.Comment) : `<span class="muted">No comment yet</span>`)}</td>
                <td class="small">${aw.map((a) => esc(a.f.AwardName) + (a.f.Points ? ` (${esc(a.f.Points)})` : "")).join("<br>") || `<span class="muted">–</span>`}</td>
                ${showPdeCol ? `<td class="small" style="white-space:nowrap">Goals ${pdeSet}/${sb.length}<div class="muted">${greenTotal(id)}G / ${yellowTotal(id)}Y${cardMalpractice(id) ? ` · <span class="ed-sev-bad">L4</span>` : ""}</div></td>` : ""}
                ${showTrCol ? `<td class="small" style="white-space:nowrap">${trRec ? (trRec.ready ? `<span class="ed-sev-ok"><b>Ready</b></span>` : trRec.missingPrior.length ? `<span class="ed-sev-warn">Miss G${trRec.missingPrior.join(",G")}</span>` : `<span class="ed-sev-bad">Fix details</span>`) + (trRec.cumGpa !== null ? `<div class="muted">GPA ${trRec.cumGpa.toFixed(2)}</div>` : "") : "–"}</td>` : ""}
                ${canEditComment ? `<td class="rowstate"></td>` : ""}
              </tr>`;
            }).join("") || `<tr><td colspan="7" class="muted">No students match this filter.</td></tr>`}
          </tbody>
        </table>
      </div>
    </section>`;
}

// ── Main Executive Dashboard Entry Point ─────────────────────
function viewExecutiveDashboard(main) {
  const allScope = edScopeGrades();
  if (!allScope.length) {
    main.innerHTML = `<p class="muted">No grades with students are assigned to your view yet.</p>`;
    return;
  }

  // Reset transcript state if active user (View As) or term changed
  const curTrKey = `${S.me}|${P().academicYear}|${P().semester}`;
  if (ED.trKey !== curTrKey) {
    ED.trKey = curTrKey;
    ED.trState = edCanReadTranscripts() ? "idle" : "restricted";
    ED.trErr = "";
  }

  // Trigger background Transcript load if HS grades exist in scope
  const hasAnyHs = allScope.some((g) => (trGradeNum(g) || 0) >= 9);
  if (hasAnyHs && ED.trState === "idle" && edCanReadTranscripts()) {
    edEnsureTranscripts(main);
  }

  const divDefs = [
    ["all", "All School"],
    ["primary", "Primary (G1–5)"],
    ["middle", "Middle (G6–8)"],
    ["high", "High School (G9–12)"],
    ["zsa", "ZSA"],
  ].filter(([k]) => k === "all" || allScope.some((g) => edDivOf(g) === k));
  if (!divDefs.some(([k]) => k === ED.div)) ED.div = "all";
  const activeGrades = ED.div === "all" ? allScope : allScope.filter((g) => edDivOf(g) === ED.div);
  if (ED.grade && !activeGrades.includes(ED.grade)) ED.grade = "";

  const data = edAggregate(activeGrades);
  const readOnlyLeader = !reviewGrades().length && isLeader();
  const titleText = readOnlyLeader
    ? "School Leadership Dashboard"
    : canApprove()
      ? "Executive Dashboard & Principal Review"
      : `Division Dashboard · ${activeGrades[0] || ""}–${activeGrades[activeGrades.length - 1] || ""}`;
  const scopeLabel = divDefs.find(([k]) => k === ED.div)?.[1] || "All School";
  const todayStr = new Date().toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" });

  // Top 4-Pillar Pulse Cards
  const p1Col = data.reportingPct >= 95 ? "var(--ok)" : data.reportingPct >= 60 ? "var(--accent)" : "var(--warn)";
  const p2Col = data.certPrintPct >= 90 ? "var(--ok)" : "var(--accent)";
  const trRingVal = data.trSummary ? data.trSummary.readyPct : 0;
  const trValText = !data.hsGrades.length
    ? "G9–G12 only"
    : ED.trState === "loading" ? "Loading…"
    : ED.trState === "restricted" ? "Restricted"
    : data.trSummary ? `${data.trSummary.totReady} / ${data.trSummary.totHs}` : "–";
  const trSubText = !data.hsGrades.length
    ? "Switch to High School or All"
    : data.trSummary
      ? `GPA ${data.trSummary.avgCumGpa !== null ? data.trSummary.avgCumGpa.toFixed(2) : "–"} · ${data.trSummary.totMissPrior} missing yrs`
      : ED.trState === "loading" ? "Reading SharePoint history…" : "View details";

  const pdeRingVal = data.pdeSummary ? data.pdeSummary.goalPct : 0;
  const pdeValText = S.pde && S.pde.loading && !S.pde.loaded
    ? "Loading…"
    : data.pdeSummary ? `${data.pdeSummary.green}G / ${data.pdeSummary.yellow}Y` : "Not open";
  const pdeSubText = data.pdeSummary
    ? `Goals ${data.pdeSummary.goalPct}% · ${data.pdeSummary.exBehPct}% zero-yellow`
    : S.pde && S.pde.loading ? "Syncing PDE site…" : "PDE site unavailable";

  const segTabs = [
    ["overview", "Overview"],
    ["reports", data.midMode ? "PTC & Academics" : "Report Cards & Academics"],
    ["awards", "Awards & Certificates"],
    ...(hasAnyHs ? [["transcripts", "Transcripts (G9–12)"]] : []),
    ["pde", "PDE & Behaviour"],
  ];
  if (!segTabs.some(([k]) => k === ED.seg)) ED.seg = "overview";

  const activeCanvas = ED.seg === "reports" ? edRenderReports(data)
    : ED.seg === "awards" ? edRenderAwards(data)
    : ED.seg === "transcripts" ? edRenderTranscripts(data)
    : ED.seg === "pde" ? edRenderPde(data)
    : edRenderOverview(data);

  main.innerHTML = `
    <div class="ed-print-wrap">
      <div class="ed-print-only" style="margin-bottom:14px; padding-bottom:8px; border-bottom:2px solid #0b1046">
        <div style="font-size:18px; font-weight:700; color:#0b1046">${esc(C.schoolName)} — Executive Leadership Brief</div>
        <div style="font-size:12px; color:#555; margin-top:2px">${esc(termLabel())} · Scope: ${esc(scopeLabel)} (${data.grades.length} grades, ${data.totStudents} bobaes) · Printed ${esc(todayStr)}</div>
      </div>

      <div class="ed-head no-print">
        <div>
          <h1>${esc(titleText)}</h1>
          <div class="ed-meta">
            <span><b>${esc(termLabel())}</b></span>
            <span aria-hidden="true">·</span>
            <span>${data.grades.length} grades</span>
            <span aria-hidden="true">·</span>
            <span>${data.totStudents} bobaes</span>
            <span aria-hidden="true">·</span>
            <span>${readOnlyLeader ? "Read-only executive pulse" : canApprove() ? "Live oversight & Principal go-ahead" : "Division oversight"}</span>
          </div>
        </div>
        <div class="tr-actions-bar">
          <button type="button" class="btn primary" id="edPrintBrief">Print / Save PDF Brief</button>
        </div>
      </div>

      <div id="flash" class="no-print"></div>

      <div class="ed-toolbar no-print">
        <div class="ed-tabs" role="tablist" aria-label="Dashboard segments">
          ${segTabs.map(([k, lbl]) => `<button type="button" role="tab" data-ed-seg="${k}" aria-selected="${ED.seg === k}">${esc(lbl)}</button>`).join("")}
        </div>
        ${divDefs.length > 2 ? `<div class="ed-tabs" role="group" aria-label="Division filter">
          ${divDefs.map(([k, lbl]) => `<button type="button" data-ed-div="${k}" aria-pressed="${ED.div === k}">${esc(lbl)}</button>`).join("")}
        </div>` : ""}
      </div>

      <section class="ed-pulse" aria-label="Four segment pulse overview">
        <button type="button" class="ed-pillar" data-ed-seg="reports" aria-current="${ED.seg === "reports"}">
          ${edRingSvg(data.reportingPct, p1Col, `Reporting ${data.reportingPct}%`)}
          <div class="ed-pillar-body">
            <div class="ed-pillar-k">${data.midMode ? "PTC & Academic Pulse" : "Report Cards & Academics"}</div>
            <div class="ed-pillar-v">${data.schoolAvg !== null ? `${data.schoolAvg.toFixed(1)}%` : `${data.reportingPct}%`}</div>
            <div class="ed-pillar-sub">${data.midMode ? `${data.totSubClasses}/${data.totClasses} classes in · ⚑ ${data.totConcerns}` : `Go-ahead ${data.gradesApproved}/${data.grades.length} · ⚑ ${data.totConcerns}`}</div>
          </div>
        </button>

        <button type="button" class="ed-pillar" data-ed-seg="awards" aria-current="${ED.seg === "awards"}">
          ${edRingSvg(data.certPrintPct, p2Col, `Certificates printed ${data.certPrintPct}%`)}
          <div class="ed-pillar-body">
            <div class="ed-pillar-k">Awards &amp; Certificates</div>
            <div class="ed-pillar-v">${data.scopedAwards.length}</div>
            <div class="ed-pillar-sub">${data.serviceAwards.length} service pts · ${data.certWaiting} awaiting rep</div>
          </div>
        </button>

        <button type="button" class="ed-pillar" data-ed-seg="transcripts" aria-current="${ED.seg === "transcripts"}">
          ${edRingSvg(trRingVal, trRingVal >= 90 ? "var(--ok)" : "var(--warn)", `Transcripts ready ${trRingVal}%`)}
          <div class="ed-pillar-body">
            <div class="ed-pillar-k">Transcripts (${data.trSummary ? esc(data.trSummary.focusLabel) : "G9–12"})</div>
            <div class="ed-pillar-v">${esc(trValText)}</div>
            <div class="ed-pillar-sub">${esc(trSubText)}</div>
          </div>
        </button>

        <button type="button" class="ed-pillar" data-ed-seg="pde" aria-current="${ED.seg === "pde"}">
          ${edRingSvg(pdeRingVal, pdeRingVal >= 80 ? "var(--ok)" : "var(--accent)", `PDE goals ${pdeRingVal}%`)}
          <div class="ed-pillar-body">
            <div class="ed-pillar-k">PDE &amp; Behaviour</div>
            <div class="ed-pillar-v">${esc(pdeValText)}</div>
            <div class="ed-pillar-sub">${esc(pdeSubText)}</div>
          </div>
        </button>
      </section>

      ${activeCanvas}
      ${ED.grade ? edRenderDrillDown(data, ED.grade) : ""}
    </div>`;

  // ── Event Wiring ───────────────────────────────────────────
  $$("[data-ed-seg]", main).forEach((b) => {
    b.onclick = () => {
      ED.seg = b.dataset.edSeg;
      if (ED.seg === "transcripts" && hasAnyHs && ED.trState === "idle") edEnsureTranscripts(main);
      viewExecutiveDashboard(main);
    };
  });
  $$("[data-ed-div]", main).forEach((b) => {
    b.onclick = () => {
      ED.div = b.dataset.edDiv;
      viewExecutiveDashboard(main);
    };
  });
  const printBtn = $("#edPrintBrief", main);
  if (printBtn) printBtn.onclick = () => window.print();

  $$("[data-ed-grade]", main).forEach((el) => {
    el.onclick = (e) => {
      if (e.target.closest("button, input, textarea, select, a")) return;
      const g = el.dataset.edGrade;
      ED.grade = ED.grade === g ? "" : g;
      ED.stuFilter = el.dataset.edFilter || "all";
      ED.stuSearch = "";
      viewExecutiveDashboard(main);
      if (ED.grade) setTimeout(() => { const d = $("#edDrillDown", main); if (d) d.scrollIntoView({ behavior: "smooth", block: "start" }); }, 30);
    };
  });

  $$("[data-radar-seg]", main).forEach((b) => {
    b.onclick = () => {
      ED.seg = b.dataset.radarSeg || "overview";
      ED.grade = b.dataset.radarG || "";
      ED.stuFilter = b.dataset.radarF || "all";
      ED.stuSearch = "";
      viewExecutiveDashboard(main);
      if (ED.grade) setTimeout(() => { const d = $("#edDrillDown", main); if (d) d.scrollIntoView({ behavior: "smooth", block: "start" }); }, 30);
    };
  });

  $$("[data-ed-ok]", main).forEach((b) => {
    b.onclick = async (e) => {
      e.stopPropagation();
      const s = data.byGrade.find((x) => x.g === b.dataset.edOk);
      if (!s) return;
      if (!s.ready && !confirm(`${s.g} isn't complete yet (${s.c.open.length} subjects waiting, ${s.c.missing} blank marks, ${s.c.comments}/${s.n} comments). Give the go-ahead anyway?`)) return;
      b.disabled = true; b.textContent = "Saving…";
      try {
        await setApproval(s.g, true);
        viewExecutiveDashboard(main);
        flash("ok", `Go-ahead given for ${s.g}. The Admin team can now generate its report cards.`);
      } catch (err) {
        flash("error", err.message);
        b.disabled = false;
      }
    };
  });
  $$("[data-ed-undo]", main).forEach((b) => {
    b.onclick = async (e) => {
      e.stopPropagation();
      const g = b.dataset.edUndo;
      if (!confirm(`Withdraw the go-ahead for ${g}?`)) return;
      try {
        await setApproval(g, false);
        viewExecutiveDashboard(main);
        flash("ok", `Go-ahead withdrawn for ${g}.`);
      } catch (err) { flash("error", err.message); }
    };
  });

  const retryTr = $("#edRetryTr", main);
  if (retryTr) retryTr.onclick = () => { edEnsureTranscripts(main, true); viewExecutiveDashboard(main); };
  const openTr = $("#edOpenTrStudio", main);
  if (openTr) openTr.onclick = () => go("transcript");
  const openPde = $("#edOpenPdeTab", main);
  if (openPde) openPde.onclick = () => go("pde");

  // Drill-down controls
  const closeDrill = $("#edCloseDrill", main);
  if (closeDrill) closeDrill.onclick = () => { ED.grade = ""; viewExecutiveDashboard(main); };
  const openAdv = $("#edOpenAdv", main);
  if (openAdv) openAdv.onclick = () => { S.advGrade = ED.grade; go("advisor"); };
  $$("[data-ed-sf]", main).forEach((b) => {
    b.onclick = () => { ED.stuFilter = b.dataset.edSf; viewExecutiveDashboard(main); };
  });
  const stuSearch = $("#edStuSearch", main);
  if (stuSearch) {
    stuSearch.oninput = () => {
      ED.stuSearch = stuSearch.value;
      const pos = stuSearch.selectionStart;
      viewExecutiveDashboard(main);
      const s2 = $("#edStuSearch", main);
      if (s2) { s2.focus(); s2.setSelectionRange(pos, pos); }
    };
  }
  if (ED.grade && canAdvise(ED.grade)) {
    for (const tr of $$("#edDrillDown tr[data-sid]", main)) {
      const ta = $(".cmt", tr);
      if (ta) ta.onchange = () => saveComment(ED.grade, tr.dataset.sid, ta.value, $(".rowstate", tr));
    }
  }
}
