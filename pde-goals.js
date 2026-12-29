"use strict";
// ─────────────────────────────────────────────────────────────
//  WZFS SMART Goals Engine, Cambridge Science AO1–AO3 & Core
//  Subject Goal Banks, Guided EAL Builder, HOD Goal Bank Studio,
//  Staff Goal Assessment & PDE Award Eligibility Hints.
//  Loaded after app.js and before pde.js. Zero external CDNs.
// ─────────────────────────────────────────────────────────────

// ── Assessment Status Definitions ────────────────────────────
const SG_STATUSES = [
  { key: "pending",     label: "Awaiting review", cls: "" },
  { key: "approved",    label: "Approved",        cls: "ok" },
  { key: "in_progress", label: "On track",        cls: "info" },
  { key: "revise",      label: "Needs revision",  cls: "warn" },
  { key: "met",         label: "Goal met",        cls: "ok" },
  { key: "exceeded",    label: "Exceeded",        cls: "ok" },
];
const sgStatusObj = (k) => SG_STATUSES.find((s) => s.key === k) || SG_STATUSES[0];

const SG_MONTHS = ["Month 1", "Month 2", "Month 3", "Month 4", "Full Semester"];
const SG_TIMEFRAMES = [
  "End of Month 1",
  "End of Month 2",
  "End of Month 3",
  "End of Month 4",
  "By Midterm",
  "By Final Exam",
];

// ── EAL Sentence & Study-Habit Starters ──────────────────────
const SG_GOAL_STARTERS = [
  "I will improve my understanding of [topic] so I can explain it clearly",
  "I will practise [skill] each week to raise my score",
  "I will learn key terms, symbols, and formulas for [topic]",
  "I will solve exam-style questions on [topic] step by step",
];

const SG_ACTION_STARTERS = [
  "Review class notes for 15 minutes after every lesson",
  "Complete 2 practice or past-paper questions every week",
  "Make a key words and formulas list for each chapter",
  "Check quiz mistakes and rewrite the correct steps",
  "Ask my teacher one question after class when stuck",
  "Practise reading graphs, tables, and diagrams weekly",
];

const SG_HELP_STARTERS = [
  "Check my practice answers and tell me what to fix",
  "Explain difficult steps again during extra help",
  "Share extra practice questions for my weak topic",
];

// ── Built-in Cambridge Science AO1–AO3 & Core Subject Banks ──
// Exact Assessment Objectives from the 6 Cambridge Syllabus PDFs
// (IGCSE 0610/0620/0625 for 2026–28; AS & A-Level 9700/9701/9702 for 2025–27),
// each paired with clear EAL-friendly plain English for Bobaes.
const SG_IGCSE_AO1 = [
  { eal: "Remember and explain key facts, laws, definitions, and theories", syllabus: "Scientific phenomena, facts, laws, definitions, concepts and theories" },
  { eal: "Use correct science words, symbols, quantities, and units", syllabus: "Scientific vocabulary, terminology and conventions (including symbols, quantities and units)" },
  { eal: "Know how to choose, use, and handle lab apparatus safely", syllabus: "Scientific instruments and apparatus, including techniques of operation and aspects of safety" },
  { eal: "Explain how science connects to everyday life, society, and the environment", syllabus: "Scientific and technological applications with their social, economic and environmental implications" },
];
const SG_IGCSE_AO2 = [
  { eal: "Find, pick, and organise scientific information clearly", syllabus: "Locate, select, organise and present information from a variety of sources" },
  { eal: "Change information between words, tables, graphs, and diagrams", syllabus: "Translate information from one form to another" },
  { eal: "Calculate accurately and handle numbers and data", syllabus: "Manipulate numerical and other data" },
  { eal: "Spot patterns and trends in data and write clear conclusions", syllabus: "Use information to identify patterns, report trends and form conclusions" },
  { eal: "Give clear, logical reasons to explain patterns and results", syllabus: "Present reasoned explanations for phenomena, patterns and relationships" },
  { eal: "Make sensible predictions using patterns and scientific rules", syllabus: "Make predictions based on relationships and patterns" },
  { eal: "Solve word and calculation problems step by step", syllabus: "Solve problems, including some of a quantitative nature" },
];
const SG_IGCSE_AO3 = [
  { eal: "Select the right lab equipment and follow safety steps carefully", syllabus: "Demonstrate knowledge of how to select and safely use techniques, apparatus and materials (including following a sequence of instructions where appropriate)" },
  { eal: "Plan a fair experiment with clear steps and variables", syllabus: "Plan experiments and investigations" },
  { eal: "Take careful measurements and record observations neatly", syllabus: "Make and record observations, measurements and estimates" },
  { eal: "Read and explain lab results and experimental data", syllabus: "Interpret and evaluate experimental observations and data" },
  { eal: "Spot mistakes in an experiment and suggest how to improve it", syllabus: "Evaluate methods and suggest possible improvements" },
];

const SG_ALEVEL_AO1 = (includeReasoned = false) => [
  { eal: "Master key phenomena, laws, definitions, concepts, and theories", syllabus: "Scientific phenomena, facts, laws, definitions, concepts and theories" },
  { eal: "Use precise scientific vocabulary, symbols, quantities, and units", syllabus: "Scientific vocabulary, terminology and conventions (including symbols, quantities and units)" },
  { eal: "Explain how lab instruments work and follow safety techniques", syllabus: "Scientific instruments and apparatus, including techniques of operation and aspects of safety" },
  { eal: "Understand scientific quantities and how they are determined", syllabus: "Scientific quantities and their determination" },
  { eal: "Discuss social, economic, and environmental impacts of science", syllabus: "Scientific and technological applications with their social, economic and environmental implications" },
  ...(includeReasoned ? [{ eal: "Give reasoned explanations for chemical phenomena, patterns, and relationships", syllabus: "Reasoned explanations for phenomena, patterns and relationships" }] : []),
];
const SG_ALEVEL_AO2 = (domainWord, applyNewText) => [
  { eal: "Select, organise, and present information clearly from multiple sources", syllabus: "Locate, select, organise and present information from a variety of sources" },
  { eal: "Convert information smoothly between text, symbols, tables, and graphs", syllabus: "Translate information from one form to another" },
  { eal: "Manipulate numerical and experimental data accurately", syllabus: "Manipulate numerical and other data" },
  { eal: "Identify patterns, describe trends, and draw valid conclusions", syllabus: "Use information to identify patterns, report trends and draw conclusions" },
  { eal: "Write logical, step-by-step explanations for patterns and relationships", syllabus: "Give reasoned explanations for phenomena, patterns and relationships" },
  { eal: "Make predictions and build strong arguments to support hypotheses", syllabus: "Make predictions and construct arguments to support hypotheses" },
  { eal: "Apply scientific principles to unfamiliar exam questions", syllabus: applyNewText },
  { eal: "Evaluate evidence, information, and scientific hypotheses critically", syllabus: domainWord === "biological" ? "Evaluate information and hypotheses" : "Evaluate hypotheses" },
  { eal: `Recognise the limits of ${domainWord} theories and models`, syllabus: `Demonstrate an awareness of the limitations of ${domainWord} theories and models` },
  { eal: "Solve complex multi-step scientific problems accurately", syllabus: "Solve problems" },
];
const SG_ALEVEL_AO3 = [
  { eal: "Design and plan thorough experiments and investigations", syllabus: "Plan experiments and investigations" },
  { eal: "Collect, record, and present observations, measurements, and estimates", syllabus: "Collect, record and present observations, measurements and estimates" },
  { eal: "Analyse and interpret lab data to reach clear conclusions", syllabus: "Analyse and interpret experimental data to reach conclusions" },
  { eal: "Evaluate experimental methods and data quality, and suggest improvements", syllabus: "Evaluate methods and quality of experimental data and suggest possible improvements to experiments" },
];

const SG_DEFAULTS = {
  igcse_bio: {
    key: "igcse_bio", label: "IGCSE Biology (0610 · G9–G10)", dept: "Science", mode: "ao3", monthly: true,
    groups: [
      { code: "AO1", title: "Knowledge with understanding", items: SG_IGCSE_AO1 },
      { code: "AO2", title: "Handling information & problem-solving", items: SG_IGCSE_AO2 },
      { code: "AO3", title: "Experimental skills & investigations", items: SG_IGCSE_AO3 },
    ],
  },
  igcse_chem: {
    key: "igcse_chem", label: "IGCSE Chemistry (0620 · G9–G10)", dept: "Science", mode: "ao3", monthly: true,
    groups: [
      { code: "AO1", title: "Knowledge with understanding", items: SG_IGCSE_AO1 },
      { code: "AO2", title: "Handling information & problem-solving", items: SG_IGCSE_AO2 },
      { code: "AO3", title: "Experimental skills & investigations", items: SG_IGCSE_AO3 },
    ],
  },
  igcse_phys: {
    key: "igcse_phys", label: "IGCSE Physics (0625 · G9–G10)", dept: "Science", mode: "ao3", monthly: true,
    groups: [
      { code: "AO1", title: "Knowledge with understanding", items: SG_IGCSE_AO1 },
      { code: "AO2", title: "Handling information & problem-solving", items: SG_IGCSE_AO2 },
      { code: "AO3", title: "Experimental skills & investigations", items: SG_IGCSE_AO3 },
    ],
  },
  alevel_bio: {
    key: "alevel_bio", label: "AS & A-Level Biology (9700 · G11–G12)", dept: "Science", mode: "ao3", monthly: true,
    groups: [
      { code: "AO1", title: "Knowledge and understanding", items: SG_ALEVEL_AO1(false) },
      { code: "AO2", title: "Handling, applying & evaluating information", items: SG_ALEVEL_AO2("biological", "Apply knowledge, including principles, to new situations") },
      { code: "AO3", title: "Experimental skills & investigations", items: SG_ALEVEL_AO3 },
    ],
  },
  alevel_chem: {
    key: "alevel_chem", label: "AS & A-Level Chemistry (9701 · G11–G12)", dept: "Science", mode: "ao3", monthly: true,
    groups: [
      { code: "AO1", title: "Knowledge and understanding", items: SG_ALEVEL_AO1(true) },
      { code: "AO2", title: "Handling, applying & evaluating information", items: SG_ALEVEL_AO2("chemical", "Make sense of new situations") },
      { code: "AO3", title: "Experimental skills & investigations", items: SG_ALEVEL_AO3 },
    ],
  },
  alevel_phys: {
    key: "alevel_phys", label: "AS & A-Level Physics (9702 · G11–G12)", dept: "Science", mode: "ao3", monthly: true,
    groups: [
      { code: "AO1", title: "Knowledge and understanding", items: SG_ALEVEL_AO1(false) },
      { code: "AO2", title: "Handling, applying & evaluating information", items: SG_ALEVEL_AO2("physical", "Apply knowledge, including principles, to new situations") },
      { code: "AO3", title: "Experimental skills & investigations", items: SG_ALEVEL_AO3 },
    ],
  },
  ms_science: {
    key: "ms_science", label: "Middle School Science (G6–G8 / ZSA)", dept: "Science", mode: "flexible", monthly: true,
    groups: [
      {
        code: "Focus", title: "Middle School Science goals", items: [
          { eal: "Learn and explain key science words and definitions for each unit", syllabus: "" },
          { eal: "Use the right science symbols, units, and labels in diagrams", syllabus: "" },
          { eal: "Read tables and draw clear, labeled graphs from data", syllabus: "" },
          { eal: "Spot patterns in results and write a clear conclusion", syllabus: "" },
          { eal: "Show clear steps when solving science calculation questions", syllabus: "" },
          { eal: "Follow lab instructions safely and measure accurately", syllabus: "" },
          { eal: "Plan a fair test by naming variables to change and keep the same", syllabus: "" },
          { eal: "Explain one way to make a lab experiment more accurate", syllabus: "" },
        ],
      },
    ],
  },
  maths: {
    key: "maths", label: "Mathematics (G6–G12)", dept: "Maths", mode: "flexible", monthly: true,
    groups: [
      {
        code: "Focus", title: "Mathematics goals", items: [
          { eal: "Master core formulas and rules without mixing up signs or steps", syllabus: "" },
          { eal: "Show every working step clearly so I avoid careless mistakes", syllabus: "" },
          { eal: "Check units, rounding, and reasonableness on every final answer", syllabus: "" },
          { eal: "Break word problems into smaller steps before calculating", syllabus: "" },
          { eal: "Practise multi-step past-paper questions under timed conditions", syllabus: "" },
          { eal: "Review weak topics from quizzes until I can solve them independently", syllabus: "" },
        ],
      },
    ],
  },
  english: {
    key: "english", label: "English & Humanities (G6–G12)", dept: "Humanities", mode: "flexible", monthly: true,
    groups: [
      {
        code: "Focus", title: "English & Humanities goals", items: [
          { eal: "Find main ideas and key evidence when reading longer texts", syllabus: "" },
          { eal: "Build academic vocabulary and use new words correctly in sentences", syllabus: "" },
          { eal: "Explain how writers use structure, tone, or examples to make a point", syllabus: "" },
          { eal: "Write well-organised paragraphs with a clear topic sentence and evidence", syllabus: "" },
          { eal: "Check grammar, verb tenses, and punctuation before submitting work", syllabus: "" },
          { eal: "Participate clearly in class discussions and presentations", syllabus: "" },
        ],
      },
    ],
  },
  chinese: {
    key: "chinese", label: "Chinese / HSK / YCT (G6–G12)", dept: "Chinese", mode: "flexible", monthly: true,
    groups: [
      {
        code: "Focus", title: "Chinese goals", items: [
          { eal: "Remember and write weekly target characters and pinyin accurately", syllabus: "" },
          { eal: "Use new sentence patterns correctly in homework and speaking", syllabus: "" },
          { eal: "Understand key details in short listening and reading passages", syllabus: "" },
          { eal: "Speak with clearer tones and write organised short paragraphs", syllabus: "" },
        ],
      },
    ],
  },
  general: {
    key: "general", label: "General Core Subject", dept: "All", mode: "flexible", monthly: true,
    groups: [
      {
        code: "Focus", title: "Learning & exam habits", items: [
          { eal: "Learn key concepts and subject vocabulary thoroughly each week", syllabus: "Demonstrate accurate knowledge and understanding of key concepts" },
          { eal: "Apply knowledge to practice questions with clear, complete explanations", syllabus: "Apply understanding to structured questions and real contexts" },
          { eal: "Review quiz feedback and fix weak areas before major assessments", syllabus: "Use formative feedback to improve mastery" },
        ],
      },
    ],
  },
};

// Resolve which built-in default bank matches a given grade & subject name
function sgDefaultKeyFor(grade, subject) {
  const s = lc(subject), g = String(grade || "").toUpperCase();
  const gNum = typeof trGradeNum === "function" ? (trGradeNum(g) || 0) : Number((/^G(\d+)/.exec(g) || [])[1] || 0);
  const isALevel = /\b(as|a2|a[- ]?level)\b/i.test(s) || gNum >= 11;
  const isIgcse = /\b(igcse|ig)\b/i.test(s) || gNum === 9 || gNum === 10;
  if (/bio/i.test(s)) return isALevel ? "alevel_bio" : isIgcse ? "igcse_bio" : "ms_science";
  if (/chem/i.test(s)) return isALevel ? "alevel_chem" : isIgcse ? "igcse_chem" : "ms_science";
  if (/phys/i.test(s)) return isALevel ? "alevel_phys" : isIgcse ? "igcse_phys" : "ms_science";
  if (/science/i.test(s)) return "ms_science";
  if (/math/i.test(s)) return "maths";
  if (/chinese|hsk|yct/i.test(s)) return "chinese";
  if (/english|literature|grammar|reading|written|writing|ielts|history|geography|social|humanities/i.test(s)) return "english";
  return "general";
}

function sgCustomBanks() {
  return (S.pde && S.pde.goalBank && typeof S.pde.goalBank === "object") ? S.pde.goalBank : {};
}

// Resolve effective Goal Bank for a Bobae's grade + subject (custom override wins over built-in)
function sgBankFor(grade, subject) {
  const custom = sgCustomBanks();
  const exactKey = `${String(grade || "").toUpperCase()}::${subject}`;
  const subjKey = `*::${subject}`;
  const defKey = sgDefaultKeyFor(grade, subject);
  const picked = custom[exactKey] || custom[subjKey] || custom[defKey] || SG_DEFAULTS[defKey] || SG_DEFAULTS.general;
  return {
    key: picked.key || defKey,
    label: picked.label || `${grade ? grade + " · " : ""}${subject}`,
    dept: picked.dept || SG_DEFAULTS[defKey]?.dept || "All",
    mode: picked.mode === "ao3" ? "ao3" : "flexible",
    monthly: picked.monthly !== false,
    groups: Array.isArray(picked.groups) && picked.groups.length ? picked.groups : SG_DEFAULTS.general.groups,
    isCustom: Boolean(custom[exactKey] || custom[subjKey] || custom[defKey]),
  };
}

// ── Metadata Parsing & Resilient Persistence ─────────────────
const SG_FALLBACK_RE = /\n?\[\[SMART:(\{[\s\S]*\})\]\]\s*$/;

function sgStripFallback(planText) {
  return String(planText || "").replace(SG_FALLBACK_RE, "").trim();
}

function parseGoalMeta(f) {
  if (!f) return null;
  let raw = null;
  if (f.GoalMeta && typeof f.GoalMeta === "string") {
    try { raw = JSON.parse(f.GoalMeta); } catch (_) {}
  }
  if (!raw && f.ActionPlan) {
    const m = String(f.ActionPlan).match(SG_FALLBACK_RE);
    if (m) { try { raw = JSON.parse(m[1]); } catch (_) {} }
  }
  const cleanPlan = sgStripFallback(f.ActionPlan);
  if (raw && typeof raw === "object") {
    return {
      v: 1,
      month: raw.month || "Month 1",
      timeframe: raw.timeframe || "End of Month 1",
      goals: Array.isArray(raw.goals) ? raw.goals : [],
      helpNeeded: raw.helpNeeded || "",
      smart: raw.smart || null,
      status: raw.status || "pending",
      history: Array.isArray(raw.history) ? raw.history : [],
      cleanPlan,
    };
  }
  // Seamless upgrade of pre-existing plain goals
  const legacyGoals = (f.Goal || "").trim()
    ? [{ group: "Focus", eal: f.Goal.trim(), syllabus: "", custom: f.Goal.trim() }]
    : [];
  return {
    v: 1,
    month: "Full Semester",
    timeframe: "By Final Exam",
    goals: legacyGoals,
    helpNeeded: "",
    smart: null,
    status: "pending",
    history: [],
    cleanPlan,
  };
}

function sgFormatGoalLine(g) {
  const base = (g.eal || g.syllabus || "").trim();
  const note = (g.custom || "").trim();
  if (!base && !note) return "";
  if (g.isCustomOnly || !base) return note;
  if (!note || note.toLowerCase() === base.toLowerCase()) return base;
  return sgMeaningfulWords(note).length >= 5 ? note : `${base} — ${note}`;
}

function sgSummarizeGoals(goals, maxLen = 195) {
  const parts = (goals || []).map((g) => {
    const txt = sgFormatGoalLine(g);
    if (!txt) return "";
    const tag = g.group && g.group !== "Focus" ? `[${g.group}] ` : "";
    return `${tag}${txt}`;
  }).filter(Boolean);
  const joined = parts.join(" · ");
  return joined.length > maxLen ? joined.slice(0, maxLen - 1) + "…" : joined;
}

// Resilient write to PDE Goals: writes GoalMeta when column exists, falls back cleanly if SharePoint hasn't added GoalMeta yet.
// Includes duplicate-safe retry on HTTP 429/503/504 bursts during homeroom goal-setting.
async function sgPatchOrPostGoal(st, subject, enteredBy, fields, metaObj) {
  const metaStr = JSON.stringify(metaObj);
  let existing = goalOf(st.Title, subject);
  const withMeta = { ...fields, GoalMeta: metaStr };
  const tryWrite = async (payload) => {
    if (existing) {
      await graph("PATCH", `${pdeItems("goals")}/${existing.id}/fields`, payload);
      Object.assign(existing.f, payload);
      return existing;
    }
    const postBody = {
      fields: {
        Title: `${st.CalledName || st.FullName} – ${subject}`,
        StudentID: st.Title,
        Email: lc(st.Email),
        FullName: st.FullName,
        CalledName: st.CalledName || "",
        Grade: st.Grade,
        Subject: subject,
        ...term(),
        EnteredBy: enteredBy,
        ...payload,
      },
    };
    for (let attempt = 0; ; attempt++) {
      try {
        const it = await graph("POST", pdeItems("goals"), postBody);
        const created = norm(it);
        S.pde.goals.push(created);
        return created;
      } catch (err) {
        if (![429, 503, 504].includes(err?.status) || attempt >= 3) throw err;
        // Back off with jitter, then verify the row did not already land before retrying POST (prevents duplicates).
        const waitMs = (1200 * (attempt + 1)) + Math.floor(Math.random() * 600);
        await sleep(waitMs);
        try {
          const fresh = (await pdeRead("goals", P().academicYear)).filter((x) => inTerm(x.f));
          const landed = fresh.find((g) => g.f.StudentID === st.Title && g.f.Subject === subject);
          if (landed) {
            S.pde.goals = fresh;
            existing = landed;
            await graph("PATCH", `${pdeItems("goals")}/${landed.id}/fields`, payload);
            Object.assign(landed.f, payload);
            return landed;
          }
        } catch (_) {}
      }
    }
  };
  try {
    return await tryWrite(withMeta);
  } catch (e) {
    const msg = String(e?.message || "");
    if (/GoalMeta/i.test(msg) || e?.status === 400) {
      const cleanPlan = sgStripFallback(fields.ActionPlan || "");
      const packed = `${cleanPlan}\n[[SMART:${metaStr}]]`;
      const fallbackFields = { ...fields, ActionPlan: packed };
      delete fallbackFields.GoalMeta;
      return await tryWrite(fallbackFields);
    }
    throw e;
  }
}

async function sgSaveTeacherAssessment(goalRow, status, feedbackText) {
  const meta = parseGoalMeta(goalRow.f);
  const nextMeta = {
    v: 1,
    month: meta.month,
    timeframe: meta.timeframe,
    goals: meta.goals,
    helpNeeded: meta.helpNeeded,
    smart: meta.smart,
    status: status || "pending",
    history: meta.history,
  };
  const baseFields = {
    TeacherFeedback: feedbackText.trim(),
    FeedbackBy: S.meName,
    FeedbackAt: new Date().toISOString(),
  };
  const metaStr = JSON.stringify(nextMeta);
  try {
    const payload = { ...baseFields, GoalMeta: metaStr };
    await graph("PATCH", `${pdeItems("goals")}/${goalRow.id}/fields`, payload);
    Object.assign(goalRow.f, payload);
  } catch (e) {
    const msg = String(e?.message || "");
    if (/GoalMeta/i.test(msg) || e?.status === 400) {
      const packedPlan = `${meta.cleanPlan}\n[[SMART:${metaStr}]]`;
      const payload = { ...baseFields, ActionPlan: packedPlan };
      await graph("PATCH", `${pdeItems("goals")}/${goalRow.id}/fields`, payload);
      Object.assign(goalRow.f, payload);
    } else {
      throw e;
    }
  }
}

// ── Live EAL-Aware SMART Validation Engine ───────────────────
const SG_VAGUE_RE = /^(study(\s+more|\s+hard|\s+harder)?|try(\s+hard|\s+harder)?|do(\s+better|\s+good|\s+well)?|work(\s+hard|\s+harder)?|get\s+\d+%?|pass|good|ok|okay|idk|none|nothing|n\/a|test|asdf+|qwerty|aaa+|bbb+|123+|\.+)$/i;
const SG_STOPWORDS = new Set(["i", "will", "to", "my", "the", "a", "an", "and", "or", "in", "on", "for", "of", "with", "be", "get", "do", "it", "this", "that", "very", "more", "so", "can", "is", "are"]);

function sgMeaningfulWords(text) {
  const clean = String(text || "").trim();
  if (!clean) return [];
  // Support both English words and CJK characters (EAL Bobaes may occasionally include a Chinese keyword)
  const en = clean.toLowerCase().replace(/[^a-z0-9\u4e00-\u9fff\s]/g, " ").split(/\s+/).filter(Boolean);
  return en.filter((w) => !SG_STOPWORDS.has(w) && (w.length >= 2 || /[\u4e00-\u9fff]/.test(w)));
}

function sgLooksJunk(text) {
  const s = String(text || "").trim();
  if (!s) return true;
  if (SG_VAGUE_RE.test(s)) return true;
  if (/(.)\1{4,}/.test(s)) return true; // repeated characters like "aaaaaa"
  if (/^[\d\s%.,!?-]+$/.test(s)) return true;
  return false;
}

function evaluateSmartGoal(draft, bank) {
  const targetStr = String(draft.targetScore ?? "").trim();
  const targetNum = Number(targetStr);
  const goals = (draft.goals || []).filter((g) => (g.eal || g.custom || "").trim().length > 0);
  const plan = String(draft.actionPlan || "").trim();
  const help = String(draft.helpNeeded || "").trim();
  const timeframe = String(draft.timeframe || "").trim();

  // S — Specific: picked from Goal Bank OR custom goal with >= 4 meaningful words (and not vague junk)
  const pickedFromBank = goals.filter((g) => Boolean(g.eal && !g.isCustomOnly));
  const goodCustom = goals.filter((g) => {
    const txt = (g.custom || g.eal || "").trim();
    return txt && !sgLooksJunk(txt) && sgMeaningfulWords(txt).length >= 4;
  });
  const sOk = pickedFromBank.length > 0 || goodCustom.length > 0;
  const aoNeeded = bank && bank.mode === "ao3" ? Math.min(3, bank.groups.length) : 1;
  const aoCount = goals.length;

  // M — Measurable: valid target score 0–100
  const mOk = targetStr !== "" && Number.isFinite(targetNum) && targetNum >= 0 && targetNum <= 100;

  // A — Achievable: concrete Action Plan (not vague junk, >= 5 meaningful words across plan)
  const planWords = sgMeaningfulWords(plan);
  const aOk = Boolean(plan) && !sgLooksJunk(plan) && planWords.length >= 5;

  // R — Relevant: either picked from subject Goal Bank, or specific enough + paired with concrete plan/help
  const rOk = pickedFromBank.length > 0 || (sOk && (planWords.length >= 5 || sgMeaningfulWords(help).length >= 3));

  // T — Time-bound: timeframe selected
  const tOk = Boolean(timeframe);

  const score = [sOk, mOk, aOk, rOk, tOk].filter(Boolean).length;
  const issues = [];
  if (!mOk) issues.push("Add a target score between 0 and 100.");
  if (!sOk) issues.push("Pick a learning goal above, or write a clear sentence about what you want to improve.");
  if (!aOk) issues.push("Write a real weekly action plan (at least 5 words — avoid short answers like 'study more').");
  if (!tOk) issues.push("Choose a check-in deadline.");

  const tips = [];
  if (bank && bank.mode === "ao3" && aoCount < aoNeeded && sOk) {
    tips.push(`Pick 1 goal for each AO (${aoCount} of ${aoNeeded} chosen).`);
  }

  return {
    s: sOk, m: mOk, a: aOk, r: rOk, t: tOk,
    score,
    ready: sOk && mOk && aOk && rOk && tOk,
    aoCount,
    aoNeeded,
    issues,
    tips,
  };
}

// ── Subject-matched prompts (clean placeholders, zero clutter) ──
function sgTopicPrompt(subject) {
  const s = lc(subject);
  if (/bio/.test(s)) return "Optional: add a topic or note (e.g. Enzymes, Cell transport)";
  if (/chem/.test(s)) return "Optional: add a topic or note (e.g. Acids & bases, Moles)";
  if (/phys/.test(s)) return "Optional: add a topic or note (e.g. Forces, Electricity)";
  if (/sci/.test(s)) return "Optional: add a topic or note (e.g. Lab safety, Energy)";
  if (/math|calc|stat/.test(s)) return "Optional: add a topic or note (e.g. Quadratics, Fractions)";
  if (/chin|mandarin|hsk|yct/.test(s)) return "Optional: add a topic or note (e.g. Weekly characters, Listening)";
  if (/eng|lit|esl|eal/.test(s)) return "Optional: add a topic or note (e.g. Essay paragraphs, Reading)";
  if (/econ|bus|acc/.test(s)) return "Optional: add a topic or note (e.g. Supply & demand, Graphs)";
  if (/hist|geo|hum/.test(s)) return "Optional: add a topic or note (e.g. Source analysis, Key dates)";
  return "Optional: add a chapter or topic focus";
}

function sgCustomGoalPrompt(subject) {
  const s = lc(subject);
  if (/bio|chem|phys|sci/.test(s)) return "Write your goal (e.g. I will explain key terms and practise lab questions on [topic])";
  if (/math|calc|stat/.test(s)) return "Write your goal (e.g. I will solve word problems step by step without rushing)";
  if (/chin|mandarin|hsk|yct/.test(s)) return "Write your goal (e.g. I will memorise and write 15 new characters each week)";
  return "Write your goal (e.g. I will improve my work on [topic] by practising each week)";
}

function sgPlanPrompt(subject) {
  const s = lc(subject);
  if (/bio|chem|phys|sci/.test(s)) return "e.g. Review notes for 20 minutes every Tuesday and Friday, and solve 5 past-paper questions before each quiz.";
  if (/math|calc|stat/.test(s)) return "e.g. Practise 5 questions every Monday and Thursday and redo any wrong answers from homework.";
  if (/chin|mandarin|hsk|yct/.test(s)) return "e.g. Practise 10 characters each evening and review listening clips before Friday's quiz.";
  return "e.g. Review class notes twice a week for 20 minutes and check my practice work before the quiz.";
}

const SG_PLAN_STARTERS = [
  "I will review my class notes twice a week for 20 minutes",
  "I will practise 5 questions each week and check my mistakes",
  "I will make flashcards for key terms and test myself every Friday",
  "I will redo wrong quiz questions and ask my teacher when stuck",
  "I will finish homework early and check my work before handing it in",
];

// ── Guided Goal Card & Builder (Bobaes + G1–G5 Advisors) ─────
function sgStatusLineHtml(meta, hasGoal) {
  if (!hasGoal) return `<span class="sg-meta-txt muted">Not set yet</span>`;
  const st = sgStatusObj(meta.status);
  const cls = st.cls === "ok" ? "sg-c-ok" : st.cls === "warn" ? "sg-c-warn" : st.cls === "info" ? "sg-c-info" : "muted";
  const histTxt = meta.history && meta.history.length ? ` · ${meta.history.length} past month${meta.history.length === 1 ? "" : "s"}` : "";
  return `<span class="sg-meta-txt"><b class="${cls}">${esc(st.label)}</b> · ${esc(meta.month)}${esc(histTxt)}</span>`;
}

function sgRenderSmartBar(ev) {
  const msg = ev.issues.length
    ? `<div class="sg-coach-msg warn">${esc(ev.issues[0])}</div>`
    : ev.tips.length
      ? `<div class="sg-coach-msg info">${esc(ev.tips[0])}</div>`
      : `<div class="sg-coach-msg ok">✓ Ready to save</div>`;
  return `<div class="sg-coach" aria-live="polite">${msg}</div>`;
}

function sgGoalCardHtml(st, subject, who) {
  const g = goalOf(st.Title, subject);
  const f = g ? g.f : {};
  const meta = parseGoalMeta(f);
  const bank = sgBankFor(st.Grade, subject);
  const ro = who === "view";
  const isOpen = S.sgOpenKey === `${st.Title}|${subject}`;
  const needsRevise = g && meta.status === "revise";
  const activeGoals = meta.goals || [];
  const topicPh = sgTopicPrompt(subject);
  const customPh = sgCustomGoalPrompt(subject);
  const planPh = sgPlanPrompt(subject);

  // Summary view (compact single-elevation card) when not editing
  if (!isOpen && !ro) {
    return `
      <article class="sg-card ${needsRevise ? "sg-revise" : ""}" data-sub="${esc(subject)}" data-sid="${esc(st.Title)}">
        <div class="sg-card-head">
          <div>
            <h3>${esc(subject)}</h3>
            ${sgStatusLineHtml(meta, Boolean(g))}
          </div>
          <div class="sg-card-right">
            ${!blank(f.TargetScore) ? `<span class="sg-target-num">${esc(f.TargetScore)}%</span>` : ""}
            <button type="button" class="btn small ${g ? "" : "primary"} sg-open-btn">${g ? "Edit goal" : "Set goal"}</button>
          </div>
        </div>
        ${needsRevise ? `<div class="sg-note warn"><b>Teacher note</b>${f.TeacherFeedback ? `: ${esc(f.TeacherFeedback)}` : " — click Edit goal to update your plan."}</div>` : ""}
        ${g ? `
          <div class="sg-summary-list">
            ${activeGoals.length ? activeGoals.map((gl) => `<div class="sg-summary-item">${gl.group && gl.group !== "Focus" ? `<b>${esc(gl.group)}:</b> ` : ""}${esc(sgFormatGoalLine(gl))}</div>`).join("") : `<div class="sg-summary-item">${esc(f.Goal || "")}</div>`}
          </div>
          ${meta.cleanPlan ? `<div class="sg-summary-plan"><b>Action plan:</b> ${esc(meta.cleanPlan)}</div>` : ""}
          ${meta.helpNeeded ? `<div class="sg-summary-plan"><b>Teacher help:</b> ${esc(meta.helpNeeded)}</div>` : ""}
          ${!needsRevise && f.TeacherFeedback ? `<div class="sg-note"><b>Teacher feedback</b>${f.FeedbackBy ? ` (${esc(f.FeedbackBy)})` : ""}: ${esc(f.TeacherFeedback)}</div>` : ""}
          ${meta.history.length ? `<details class="sg-hist"><summary>Previous months (${meta.history.length})</summary>${meta.history.map((h) => `<div class="sg-hist-row"><b>${esc(h.month)}</b> (${esc(h.timeframe || "")}) · Target ${blank(h.targetScore) ? "–" : esc(h.targetScore) + "%"} · ${esc(sgStatusObj(h.status).label)}<div class="small muted">${esc(sgSummarizeGoals(h.goals, 260))}</div>${h.feedback ? `<div class="small">Feedback: ${esc(h.feedback)}</div>` : ""}</div>`).join("")}</details>` : ""}
        ` : `<p class="small muted" style="margin:8px 0 0">Not set yet — click <b>Set goal</b> to start.</p>`}
      </article>`;
  }

  // Read-only card (if ever called with who === "view")
  if (ro) {
    return `
      <article class="sg-card">
        <div class="sg-card-head">
          <div><h3>${esc(subject)}</h3>${sgStatusLineHtml(meta, Boolean(g))}</div>
          ${!blank(f.TargetScore) ? `<span class="sg-target-num">${esc(f.TargetScore)}%</span>` : ""}
        </div>
        ${g ? `<div class="sg-summary-list">${activeGoals.map((gl) => `<div class="sg-summary-item">${gl.group && gl.group !== "Focus" ? `<b>${esc(gl.group)}:</b> ` : ""}${esc(sgFormatGoalLine(gl))}</div>`).join("")}</div>
          ${meta.cleanPlan ? `<div class="sg-summary-plan"><b>Action plan:</b> ${esc(meta.cleanPlan)}</div>` : ""}` : `<p class="small muted">Not set yet.</p>`}
      </article>`;
  }

  // Calm, Focused Goal Builder Drawer (open card)
  const slots = bank.mode === "ao3"
    ? bank.groups.slice(0, 3).map((grp, idx) => {
        const cur = activeGoals.find((x) => x.group === grp.code) || activeGoals[idx] || {};
        return { code: grp.code, title: grp.title, items: grp.items || [], cur };
      })
    : [0, 1, 2].map((idx) => {
        const cur = activeGoals[idx] || {};
        const allItems = bank.groups.flatMap((grp) => (grp.items || []).map((it) => ({ ...it, grp: grp.code })));
        return { code: idx === 0 ? "Goal 1" : `Goal ${idx + 1} (optional)`, title: bank.label, items: allItems, cur, optional: idx > 0 };
      });

  const initDraft = {
    targetScore: blank(f.TargetScore) ? "" : String(f.TargetScore),
    goals: activeGoals,
    actionPlan: meta.cleanPlan,
    helpNeeded: meta.helpNeeded,
    timeframe: meta.timeframe || (bank.monthly ? "End of Month 1" : "By Final Exam"),
  };
  const ev = evaluateSmartGoal(initDraft, bank);
  const nextMonthIdx = Math.min(SG_MONTHS.length - 1, Math.max(0, SG_MONTHS.indexOf(meta.month)) + 1);

  return `
    <article class="sg-card sg-card-open" data-sub="${esc(subject)}" data-sid="${esc(st.Title)}" data-bank-mode="${esc(bank.mode)}">
      <div class="sg-card-head">
        <div>
          <h3>${esc(subject)}</h3>
          <span class="sg-meta-txt muted">${esc(bank.label)}</span>
        </div>
        <button type="button" class="btn small sg-close-btn">Close</button>
      </div>

      ${needsRevise ? `<div class="sg-note warn" style="margin-top:8px"><b>Teacher note:</b> ${esc(f.TeacherFeedback || "Please make your goal or action plan more specific.")}</div>` : ""}

      <div class="sg-step-grid" style="margin-top:12px">
        <label>
          <span>1 · Target score (0–100)</span>
          <input class="g-target" inputmode="decimal" placeholder="e.g. 85" value="${blank(f.TargetScore) ? "" : esc(f.TargetScore)}">
        </label>
        <label>
          <span>Focus month</span>
          <select class="g-month">
            ${SG_MONTHS.map((m) => `<option value="${esc(m)}" ${meta.month === m ? "selected" : ""}>${esc(m)}</option>`).join("")}
          </select>
        </label>
        <label>
          <span>Check-in by</span>
          <select class="g-time">
            ${SG_TIMEFRAMES.map((tf) => `<option value="${esc(tf)}" ${(meta.timeframe || "End of Month 1") === tf ? "selected" : ""}>${esc(tf)}</option>`).join("")}
          </select>
        </label>
      </div>

      <div class="sg-section">
        <div class="sg-section-title">2 · Learning ${bank.mode === "ao3" ? "goals (AO1, AO2 & AO3)" : "goal"}</div>
        <p class="small muted" style="margin:0 0 8px">${bank.mode === "ao3" ? "Pick one focus for each AO. Add a topic below if you like." : "Pick a goal below or choose 'Write my own goal'."}</p>
        <div class="sg-slots">
          ${slots.map((sl, idx) => {
            const matchedIdx = sl.items.findIndex((it) => it.eal === sl.cur.eal || (sl.cur.syllabus && it.syllabus === sl.cur.syllabus));
            const isCustomOnly = Boolean((sl.cur.custom || sl.cur.eal) && matchedIdx < 0);
            const hideExtra = sl.optional && idx > 0 && !sl.cur.eal && !sl.cur.custom && idx > Math.max(0, activeGoals.length - 1);
            return `
              <div class="sg-slot ${hideExtra ? "sg-slot-hidden" : ""}" data-slot-idx="${idx}" data-slot-code="${esc(sl.code)}">
                <label>
                  <span><b>${esc(sl.code)}</b>${sl.title && bank.mode === "ao3" ? ` · ${esc(sl.title)}` : ""}</span>
                  <select class="g-pick">
                    <option value="">${sl.optional ? "— Optional: add another goal —" : "— Choose a goal —"}</option>
                    ${sl.items.map((it, i) => `<option value="${i}" title="${esc(it.syllabus || it.eal)}" ${matchedIdx === i ? "selected" : ""}>${esc(it.eal)}${it.grp ? ` (${esc(it.grp)})` : ""}</option>`).join("")}
                    <option value="__custom__" ${isCustomOnly ? "selected" : ""}>Write my own goal…</option>
                  </select>
                </label>
                <input class="g-custom" maxlength="160" placeholder="${esc(isCustomOnly ? customPh : topicPh)}" value="${esc(sl.cur.custom || (isCustomOnly ? sl.cur.eal || "" : ""))}" style="margin-top:6px" ${matchedIdx < 0 && !isCustomOnly ? "hidden" : ""}>
              </div>`;
          }).join("")}
        </div>
        ${bank.mode !== "ao3" && activeGoals.length < 3 ? `<button type="button" class="btn small sg-add-slot" style="margin-top:8px">+ Add another goal</button>` : ""}
      </div>

      <div class="sg-section">
        <div class="sg-section-title">3 · Action plan</div>
        <label>
          <span>What I will do each week</span>
          <textarea class="g-plan" rows="3" maxlength="${PD().planMax}" placeholder="${esc(planPh)}">${esc(meta.cleanPlan)}</textarea>
        </label>
        <div class="sg-starters">
          <span class="small muted">Starters (click to add):</span>
          <div class="sg-chip-row">
            ${SG_PLAN_STARTERS.map((txt) => `<button type="button" class="sg-starter-btn" data-add-plan="${esc(txt)}">${esc(txt)}</button>`).join("")}
          </div>
        </div>
        <label style="margin-top:10px">
          <span>How my teacher can help (optional)</span>
          <input class="g-help" maxlength="200" placeholder="e.g. Check my practice answers or explain one tricky question after class" value="${esc(meta.helpNeeded)}">
        </label>
      </div>

      <div class="sg-coach-mount">${sgRenderSmartBar(ev)}</div>

      <div class="row" style="margin-top:12px; align-items:center; justify-content:space-between">
        <div class="row" style="gap:8px; align-items:center">
          <button type="button" class="btn primary small g-save">Save goal</button>
          <span class="small muted g-state"></span>
        </div>
        ${g && bank.monthly && meta.month !== "Full Semester" ? `<button type="button" class="btn small sg-next-month" title="Archive this month's goal to history and start ${esc(SG_MONTHS[nextMonthIdx])}">Finish ${esc(meta.month)} &amp; start ${esc(SG_MONTHS[nextMonthIdx])} →</button>` : ""}
      </div>

      ${meta.history.length ? `<details class="sg-hist" style="margin-top:12px"><summary>Previous months (${meta.history.length})</summary>${meta.history.map((h) => `<div class="sg-hist-row"><b>${esc(h.month)}</b> (${esc(h.timeframe || "")}) · Target ${blank(h.targetScore) ? "–" : esc(h.targetScore) + "%"} · ${esc(sgStatusObj(h.status).label)}<div class="small muted">${esc(sgSummarizeGoals(h.goals, 260))}</div>${h.actionPlan ? `<div class="small muted">Plan: ${esc(h.actionPlan)}</div>` : ""}${h.feedback ? `<div class="small">Teacher feedback: ${esc(h.feedback)}</div>` : ""}</div>`).join("")}</details>` : ""}
    </article>`;
}

function sgReadDraftFromCard(card, bank) {
  const targetScore = $(".g-target", card)?.value.trim() || "";
  const month = $(".g-month", card)?.value || "Month 1";
  const timeframe = $(".g-time", card)?.value || "End of Month 1";
  const actionPlan = $(".g-plan", card)?.value.trim() || "";
  const helpNeeded = $(".g-help", card)?.value.trim() || "";
  const goals = [];
  $$(".sg-slot", card).forEach((slot) => {
    const pick = $(".g-pick", slot);
    const customInput = $(".g-custom", slot);
    const code = slot.dataset.slotCode || "Focus";
    const idx = Number(slot.dataset.slotIdx || 0);
    const allItems = bank.mode === "ao3"
      ? (bank.groups[idx]?.items || [])
      : bank.groups.flatMap((grp) => (grp.items || []).map((it) => ({ ...it, grp: grp.code })));
    const val = pick ? pick.value : "";
    const customTxt = customInput ? customInput.value.trim() : "";
    if (val === "__custom__") {
      if (customTxt) goals.push({ group: code.replace(/\s*\(optional\)$/i, ""), eal: customTxt, syllabus: "", custom: customTxt, isCustomOnly: true });
    } else if (val !== "" && allItems[Number(val)]) {
      const it = allItems[Number(val)];
      goals.push({ group: bank.mode === "ao3" ? code : (it.grp || code.replace(/\s*\(optional\)$/i, "")), eal: it.eal, syllabus: it.syllabus || "", custom: customTxt || "" });
    }
  });
  return { targetScore, month, timeframe, goals, actionPlan, helpNeeded };
}

function sgBindGoalCards(root, enteredBy, onAfterChange) {
  $$(".sg-open-btn", root).forEach((btn) => {
    btn.onclick = () => {
      const card = btn.closest(".sg-card");
      S.sgOpenKey = `${card.dataset.sid}|${card.dataset.sub}`;
      if (onAfterChange) onAfterChange(); else render();
    };
  });
  $$(".sg-close-btn", root).forEach((btn) => {
    btn.onclick = () => {
      S.sgOpenKey = "";
      if (onAfterChange) onAfterChange(); else render();
    };
  });

  $$(".sg-card-open", root).forEach((card) => {
    const st = S.studentMode && !S.viewAs ? S.student : (studentById(card.dataset.sid)?.f || S.student);
    const subject = card.dataset.sub;
    const bank = sgBankFor(st.Grade, subject);
    const coachMount = $(".sg-coach-mount", card);
    const isPrimaryAdv = enteredBy && /^Advisor:/i.test(enteredBy) && PD().advisorEntryGrades.includes(st.Grade);

    const refreshCoach = () => {
      const draft = sgReadDraftFromCard(card, bank);
      const ev = evaluateSmartGoal(draft, bank);
      if (coachMount) coachMount.innerHTML = sgRenderSmartBar(ev);
      return { draft, ev };
    };

    // Dropdown change -> reveal topic/custom input with coherent subject-matched prompt
    const topicPh = sgTopicPrompt(subject);
    const customPh = sgCustomGoalPrompt(subject);
    $$(".sg-slot", card).forEach((slot) => {
      const pick = $(".g-pick", slot);
      const custom = $(".g-custom", slot);
      const idx = Number(slot.dataset.slotIdx || 0);
      const allItems = bank.mode === "ao3"
        ? (bank.groups[idx]?.items || [])
        : bank.groups.flatMap((grp) => (grp.items || []).map((it) => ({ ...it, grp: grp.code })));
      if (pick) {
        pick.onchange = () => {
          const val = pick.value;
          if (val === "__custom__") {
            if (custom) { custom.placeholder = customPh; custom.hidden = false; custom.focus(); }
          } else if (val !== "" && allItems[Number(val)]) {
            if (custom) { custom.placeholder = topicPh; custom.hidden = false; }
          } else {
            if (custom) { custom.value = ""; custom.hidden = true; }
          }
          refreshCoach();
        };
      }
      if (custom) custom.oninput = refreshCoach;
    });

    const addSlotBtn = $(".sg-add-slot", card);
    if (addSlotBtn) {
      addSlotBtn.onclick = () => {
        const nextHidden = $(".sg-slot-hidden", card);
        if (nextHidden) nextHidden.classList.remove("sg-slot-hidden");
        if (!$(".sg-slot-hidden", card)) addSlotBtn.hidden = true;
      };
    }

    const tInp = $(".g-target", card); if (tInp) tInp.oninput = refreshCoach;
    const pInp = $(".g-plan", card); if (pInp) pInp.oninput = refreshCoach;
    $$("[data-add-plan]", card).forEach((btn) => {
      btn.onclick = () => {
        if (!pInp) return;
        const add = btn.dataset.addPlan || "";
        const cur = pInp.value.trim();
        pInp.value = cur ? `${cur.replace(/[.\s]+$/, "")}. ${add}.` : `${add}.`;
        pInp.focus();
        refreshCoach();
      };
    });
    const hInp = $(".g-help", card); if (hInp) hInp.oninput = refreshCoach;
    const tmSel = $(".g-time", card); if (tmSel) tmSel.onchange = refreshCoach;
    const moSel = $(".g-month", card);
    if (moSel) {
      moSel.onchange = () => {
        if (tmSel && /^Month\s+\d/.test(moSel.value)) tmSel.value = `End of ${moSel.value}`;
        else if (tmSel && moSel.value === "Full Semester") tmSel.value = "By Final Exam";
        refreshCoach();
      };
    }

    // Save button (quietly enforces SMART validation for G6-12 Bobaes; gentle for G1-G5 advisor entry)
    const saveBtn = $(".g-save", card);
    if (saveBtn) {
      saveBtn.onclick = async () => {
        const state = $(".g-state", card);
        const { draft, ev } = refreshCoach();
        if (!isPrimaryAdv && !ev.ready) {
          state.style.color = "var(--bad)";
          state.textContent = ev.issues[0] || "Please finish your goal and action plan before saving.";
          return;
        }
        const n = Number(draft.targetScore);
        if (draft.targetScore !== "" && (!Number.isFinite(n) || n < 0 || n > 100)) {
          state.style.color = "var(--bad)";
          state.textContent = "Target score must be 0–100.";
          return;
        }
        const existing = goalOf(st.Title, subject);
        const prevMeta = existing ? parseGoalMeta(existing.f) : { history: [], status: "pending" };
        // If Bobae updates a "Needs revision" goal, move status back to "pending" for teacher re-check
        const nextStatus = prevMeta.status === "revise" ? "pending" : (prevMeta.status || "pending");
        const metaObj = {
          v: 1,
          month: draft.month,
          timeframe: draft.timeframe,
          goals: draft.goals.map(({ group, eal, syllabus, custom }) => ({ group, eal, syllabus: syllabus || "", custom: custom || "" })),
          helpNeeded: draft.helpNeeded,
          smart: { s: ev.s, m: ev.m, a: ev.a, r: ev.r, t: ev.t, score: ev.score },
          status: nextStatus,
          history: prevMeta.history || [],
        };
        const planText = draft.helpNeeded
          ? `${draft.actionPlan}\nTeacher help: ${draft.helpNeeded}`.slice(0, PD().planMax)
          : draft.actionPlan.slice(0, PD().planMax);
        const fields = {
          TargetScore: draft.targetScore === "" ? null : Math.round(n * 10) / 10,
          Goal: sgSummarizeGoals(draft.goals, PD().goalMax),
          ActionPlan: planText,
        };
        saveBtn.disabled = true; state.style.color = ""; state.textContent = "Saving…";
        try {
          await sgPatchOrPostGoal(st, subject, enteredBy, fields, metaObj);
          state.style.color = "var(--ok)";
          state.textContent = "Saved ✓";
          S.sgOpenKey = "";
          if (onAfterChange) onAfterChange(); else render();
        } catch (e) {
          state.style.color = "var(--bad)";
          state.textContent = e.message;
          saveBtn.disabled = false;
        }
      };
    }

    // Monthly Check-in Rotation: archive current month to history & start next month
    const nextBtn = $(".sg-next-month", card);
    if (nextBtn) {
      nextBtn.onclick = async () => {
        const existing = goalOf(st.Title, subject);
        if (!existing) return;
        const prevMeta = parseGoalMeta(existing.f);
        const curIdx = Math.max(0, SG_MONTHS.indexOf(prevMeta.month));
        const nextMonth = SG_MONTHS[Math.min(SG_MONTHS.length - 1, curIdx + 1)] || "Month 2";
        if (!confirm(`Save ${prevMeta.month}'s goal and teacher feedback into your monthly history and start a fresh goal for ${nextMonth}?`)) return;
        const snapshot = {
          month: prevMeta.month,
          timeframe: prevMeta.timeframe,
          targetScore: existing.f.TargetScore,
          goals: prevMeta.goals,
          actionPlan: prevMeta.cleanPlan,
          status: prevMeta.status,
          feedback: existing.f.TeacherFeedback || "",
          archivedAt: new Date().toISOString().slice(0, 10),
        };
        const nextHistory = [snapshot, ...(prevMeta.history || [])].slice(0, 8);
        const nextMeta = {
          v: 1,
          month: nextMonth,
          timeframe: nextMonth === "Full Semester" ? "By Final Exam" : `End of ${nextMonth}`,
          goals: [],
          helpNeeded: "",
          smart: null,
          status: "pending",
          history: nextHistory,
        };
        nextBtn.disabled = true;
        try {
          await sgPatchOrPostGoal(st, subject, enteredBy, {
            TargetScore: existing.f.TargetScore ?? null,
            Goal: `[${nextMonth}] Setting new goal…`,
            ActionPlan: "",
            TeacherFeedback: "",
          }, nextMeta);
          S.sgOpenKey = `${st.Title}|${subject}`;
          if (onAfterChange) onAfterChange(); else render();
        } catch (e) {
          const state = $(".g-state", card);
          if (state) { state.style.color = "var(--bad)"; state.textContent = e.message; }
          nextBtn.disabled = false;
        }
      };
    }
  });
}

// ── PDE Goal Award Eligibility Hints (Goal Master, Excellence, Resilience) ──
function sgGoalAwardCandidates(grades) {
  const normName = (s) => lc(s).replace(/\s*\(midterm\)\s*$/, "");
  const out = [];
  for (const g of grades) {
    const subs = pdeSubjectsFor(g);
    if (!subs.length) continue;
    const rows = S.marks[g] || [];
    const midRows = (S.midMarks || {})[g] || [];
    for (const stObj of rosterFor(g)) {
      const st = stObj.f, sid = st.Title;
      if (typeof cardMalpractice === "function" && cardMalpractice(sid)) continue;
      const myGoals = subs.map((sub) => ({ sub, row: goalOf(sid, sub) })).filter((x) => x.row);
      if (!myGoals.length) continue;
      let metCount = 0, exceededCount = 0, multiMonthCount = 0, scoreHitCount = 0, scoredGoals = 0;
      for (const { sub, row } of myGoals) {
        const meta = parseGoalMeta(row.f);
        if (meta.status === "met") metCount++;
        if (meta.status === "exceeded") { metCount++; exceededCount++; }
        if ((meta.history || []).length >= 1) multiMonthCount++;
        const mRow = rows.find((r) => r.f.StudentID === sid && r.f.Subject === sub && !blank(r.f.Score));
        if (mRow && !blank(row.f.TargetScore)) {
          scoredGoals++;
          if (Number(mRow.f.Score) >= Number(row.f.TargetScore)) scoreHitCount++;
        }
      }
      // Check Midterm -> Final gain
      const myCur = rows.filter((r) => r.f.StudentID === sid && !blank(r.f.Score)).map((r) => Number(r.f.Score));
      const myMid = midRows.filter((r) => r.f.StudentID === sid && !blank(r.f.Score)).map((r) => Number(r.f.Score));
      const avg = (a) => (a.length ? a.reduce((x, y) => x + y, 0) / a.length : null);
      const curAvg = avg(myCur), midAvg = avg(myMid);
      const gain = curAvg !== null && midAvg !== null ? Math.round((curAvg - midAvg) * 10) / 10 : null;
      const hadMidLow = myMid.some((v) => v < 70) || midRows.some((r) => r.f.StudentID === sid && r.f.Concern);

      const picks = [];
      // 1. Goal Master Award: consistently achieving goals
      if (metCount >= 2 || (scoredGoals >= 2 && scoreHitCount / scoredGoals >= 0.75)) {
        const why = metCount >= 2 ? `${metCount} goals assessed Met/Exceeded` : `Met target in ${scoreHitCount}/${scoredGoals} core subjects`;
        picks.push({ awardName: "Purpose-Driven Education Goal Master Award", why });
      }
      // 2. Excellence Award: exceptional progress towards goals
      if (exceededCount >= 1 || (gain !== null && gain >= 5 && (metCount >= 1 || scoreHitCount >= 1))) {
        const why = exceededCount >= 1 ? `${exceededCount} goal${exceededCount === 1 ? "" : "s"} Exceeded` : `+${gain} pts Midterm→Final progress`;
        picks.push({ awardName: "Purpose-Driven Education Excellence Award", why });
      }
      // 3. Resilience Award: perseverance across months or bouncing back from challenge
      if (multiMonthCount >= 2 || (hadMidLow && gain !== null && gain >= 6)) {
        const why = hadMidLow && gain !== null && gain >= 6
          ? `Bounced back +${gain} pts from Midterm challenge`
          : `Sustained ${multiMonthCount} monthly goal cycles`;
        picks.push({ awardName: "Purpose-Driven Education Resilience Award", why });
      }

      for (const pk of picks) {
        const cat = typeof findCatalogueAward === "function"
          ? findCatalogueAward(pk.awardName, ["PDE", "Purpose-Driven"])
          : { AwardName: pk.awardName, Category: "PDE", CertificateType: "Certificate of Recognition" };
        const exists = S.awards.some((a) => a.f.StudentID === sid && normName(a.f.AwardName) === normName(cat.AwardName));
        out.push({ g, sid, st, ...cat, why: pk.why, exists });
      }
    }
  }
  return out;
}

function sgRenderAwardHintsPanel(grades) {
  if (!grades || !grades.length) return "";
  const list = sgGoalAwardCandidates(grades);
  const fresh = list.filter((x) => !x.exists);
  if (!list.length) {
    return `<div class="card" style="margin-top:16px">
      <h3>PDE Goal Award hints</h3>
      <p class="small muted" style="margin:0">As teachers mark Bobaes' goals as <b>Goal met</b> or <b>Exceeded</b> (or Bobaes complete multiple monthly cycles / strong score gains), suggestions for <b>PDE Goal Master</b>, <b>PDE Excellence</b>, and <b>PDE Resilience</b> awards will appear here automatically.</p>
    </div>`;
  }
  return `<div class="card" style="margin-top:16px" id="sgAwardHints">
    <div class="row" style="justify-content:space-between; align-items:center; margin-bottom:8px">
      <div>
        <h3 style="margin:0">PDE Goal Award eligibility hints</h3>
        <span class="small muted">${fresh.length} new suggestion${fresh.length === 1 ? "" : "s"} · ${list.length - fresh.length} already in Awards list</span>
      </div>
      ${fresh.length ? `<button type="button" class="btn primary small" id="sgCreateAwards">Add selected to Awards</button>` : ""}
    </div>
    <div class="table-wrap" style="margin-bottom:0">
      <table>
        <thead><tr><th style="width:28px"></th><th>Grade</th><th>Bobae</th><th>Suggested PDE Award</th><th>Reason</th><th>Status</th></tr></thead>
        <tbody>
          ${list.map((x, i) => `<tr>
            <td>${x.exists ? "✓" : `<input type="checkbox" class="sg-aw-chk" value="${i}" checked>`}</td>
            <td><b>${esc(x.g)}</b></td>
            <td>${esc(x.st.CalledName || x.st.FullName)}</td>
            <td class="small"><b>${esc(x.AwardName)}</b></td>
            <td class="small muted">${esc(x.why)}</td>
            <td class="small ${x.exists ? "sg-c-ok" : "muted"}">${x.exists ? "Already awarded" : "Ready"}</td>
          </tr>`).join("")}
        </tbody>
      </table>
    </div>
    <p class="small muted" id="sgAwState" style="margin:8px 0 0"></p>
  </div>`;
}

function sgBindAwardHints(box, grades, onDone) {
  const btn = $("#sgCreateAwards", box);
  if (!btn) return;
  const list = sgGoalAwardCandidates(grades);
  btn.onclick = async () => {
    const picked = $$(".sg-aw-chk", box).filter((c) => c.checked).map((c) => list[Number(c.value)]).filter((x) => x && !x.exists);
    if (!picked.length) return;
    btn.disabled = true; btn.textContent = "Adding…";
    const stEl = $("#sgAwState", box);
    try {
      const reqs = picked.map((x) => ({
        method: "POST",
        url: itemsUrl(L.awards),
        body: {
          fields: {
            Title: `${x.st.CalledName || x.st.FullName} – ${x.AwardName}`,
            StudentID: x.sid,
            FullName: x.st.FullName,
            CalledName: x.st.CalledName || "",
            Grade: x.g,
            AwardName: x.AwardName,
            Category: x.Category || "PDE",
            CertificateType: x.CertificateType || "Certificate of Recognition",
            ...term(),
            GivenBy: S.meName,
          },
        },
      }));
      const res = await batch(reqs);
      const bad = batchFailures(res);
      await loadAwards();
      if (bad.length && stEl) stEl.textContent = `${bad.length} award(s) could not be saved: ${bad[0]?.body?.error?.message || ""}`;
      else if (onDone) onDone();
    } catch (e) {
      if (stEl) stEl.textContent = "Failed: " + e.message;
      btn.disabled = false; btn.textContent = "Add selected to Awards";
    }
  };
}

// ── HOD & Admin Goal Bank Studio (PDE → Goal Bank tab) ───────
function sgCanEditGoalBank() {
  return isAdmin() || Boolean(deptCfg());
}

function sgBankTextFromGroups(groups) {
  const list = groups || [];
  const plainSingle = list.length === 1 && (!list[0].code || ["focus", "goals"].includes(lc(list[0].code)));
  const lines = [];
  for (const grp of list) {
    if (!plainSingle) lines.push(`[${grp.code || "Focus"}] ${grp.title || ""}`.trim());
    for (const it of grp.items || []) {
      lines.push(it.syllabus && it.syllabus !== it.eal ? `${it.eal} | ${it.syllabus}` : it.eal);
    }
    if (!plainSingle) lines.push("");
  }
  return lines.join("\n").trim();
}

function sgParseBulkGoalText(text, isAo3) {
  const groups = [];
  let cur = null;
  const ensureGroup = (code, title) => {
    let found = groups.find((g) => lc(g.code) === lc(code));
    if (!found) { found = { code, title: title || code, items: [] }; groups.push(found); }
    cur = found;
    return found;
  };
  for (const rawLine of String(text || "").split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line) continue;
    const hdrBracket = /^\[([^\]]+)\]\s*(.*)$/.exec(line);
    if (hdrBracket) { ensureGroup(hdrBracket[1].trim(), hdrBracket[2].trim()); continue; }
    if (isAo3) {
      const hdrAo = /^(AO[1-3])\s*[:\-–]?\s*(.*)$/i.exec(line);
      if (hdrAo && !line.includes("|") && hdrAo[2].length < 70 && !/^[-•*]/.test(line)) {
        ensureGroup(hdrAo[1].toUpperCase(), hdrAo[2].trim() || hdrAo[1].toUpperCase());
        continue;
      }
    }
    const cleaned = line.replace(/^[-•*▪◦\d.)\s]+/, "").trim();
    if (!cleaned) continue;
    if (!cur) ensureGroup(isAo3 ? "AO1" : "Focus", isAo3 ? "Knowledge and understanding" : "Learning goals");
    const [ealRaw, sylRaw] = cleaned.split("|").map((x) => x.trim());
    if (ealRaw) cur.items.push({ eal: ealRaw, syllabus: sylRaw || "" });
  }
  return groups.filter((g) => g.items.length > 0);
}

const SG_BANK_MAX_CHARS = 60000; // Safe margin below SharePoint's 63,999-character plain multi-line text limit

function sgGoalBankSizeChars(map = sgCustomBanks()) {
  try { return JSON.stringify(map || {}).length; } catch (_) { return 0; }
}

// Merge-before-save: re-reads the live goalBank item right before writing so two HODs saving different subjects never overwrite each other.
async function sgSaveGoalBankDelta(key, entryOrNull) {
  if (!S.pde.lists[PD().lists.settings]) throw new Error("PDE Settings list is not set up yet.");
  let freshItem = S.pde.goalBankItem;
  let merged = { ...sgCustomBanks() };
  try {
    const freshRows = await pdeRead("settings");
    const live = freshRows.find((x) => x.f.Title === "goalBank") || null;
    if (live) {
      freshItem = live;
      const parsed = JSON.parse(live.f.Json || "{}");
      if (parsed && typeof parsed === "object") merged = { ...parsed };
    }
  } catch (_) {}

  if (entryOrNull === null) delete merged[key];
  else merged[key] = entryOrNull;

  const jsonStr = JSON.stringify(merged);
  if (jsonStr.length > SG_BANK_MAX_CHARS) {
    throw new Error(`Goal Bank size (${(jsonStr.length / 1024).toFixed(1)} KB) exceeds the safe 58 KB SharePoint column limit. Trim unused overrides or shorten goal lines before saving.`);
  }

  const body = { Json: jsonStr };
  if (freshItem && freshItem.id) {
    await graph("PATCH", `${pdeItems("settings")}/${freshItem.id}/fields`, body);
    freshItem.f.Json = jsonStr;
    S.pde.goalBankItem = freshItem;
  } else {
    const it = await graph("POST", pdeItems("settings"), { fields: { Title: "goalBank", ...body } });
    S.pde.goalBankItem = norm(it);
  }
  S.pde.goalBank = merged;
  return merged;
}

async function sgSaveGoalBankToSharePoint(nextBankMap) {
  if (!S.pde.lists[PD().lists.settings]) throw new Error("PDE Settings list is not set up yet.");
  const jsonStr = JSON.stringify(nextBankMap || {});
  if (jsonStr.length > SG_BANK_MAX_CHARS) {
    throw new Error(`Goal Bank size (${(jsonStr.length / 1024).toFixed(1)} KB) exceeds the safe 58 KB SharePoint column limit.`);
  }
  const body = { Json: jsonStr };
  if (S.pde.goalBankItem) {
    await graph("PATCH", `${pdeItems("settings")}/${S.pde.goalBankItem.id}/fields`, body);
    S.pde.goalBankItem.f.Json = jsonStr;
  } else {
    const it = await graph("POST", pdeItems("settings"), { fields: { Title: "goalBank", ...body } });
    S.pde.goalBankItem = norm(it);
  }
  S.pde.goalBank = nextBankMap;
}

function viewPdeGoalBank(box) {
  if (S.pde.loading && !S.pde.loaded) {
    box.innerHTML = `<div class="card"><p class="small muted" style="margin:0">Loading Goal Banks…</p></div>`;
    return;
  }
  if (!S.pde.loaded) {
    box.innerHTML = notice("warn", "The PDE site isn't open yet.");
    return;
  }
  const canEdit = sgCanEditGoalBank();
  const d = deptCfg();
  const myDept = isAdmin() ? null : (d ? d.name : null);

  // Build selectable bank entries: built-in syllabus templates + any custom grade/subject overrides
  const custom = sgCustomBanks();
  const builtInKeys = Object.keys(SG_DEFAULTS).filter((k) => {
    if (!myDept) return true;
    return lc(SG_DEFAULTS[k].dept) === lc(myDept) || k === "general";
  });
  const customOnlyKeys = Object.keys(custom).filter((k) => !SG_DEFAULTS[k] && (!myDept || lc(custom[k].dept || "") === lc(myDept)));
  const allKeys = [...builtInKeys, ...customOnlyKeys];
  if (!S.sgBankSel || !allKeys.includes(S.sgBankSel)) S.sgBankSel = allKeys[0] || "igcse_bio";
  const activeKey = S.sgBankSel;
  const activeBank = custom[activeKey] || SG_DEFAULTS[activeKey] || SG_DEFAULTS.general;

  // Live grade + subject choices from active Subjects + live classes (never stale hidden names)
  const hiddenSet = new Set(S.subjects.filter((s) => s.f.PrintsOnCard === false).map((s) => `${s.f.Grade}::${lc(s.f.Title)}`));
  const livePairs = [];
  for (const g of selfEntryGrades()) {
    const seen = new Set();
    const addSub = (sub) => {
      const clean = String(sub || "").trim();
      if (!clean || seen.has(lc(clean))) return;
      if (hiddenSet.has(`${g}::${lc(clean)}`)) return;
      if (d && !isAdmin() && !deptMatch(d, clean)) return;
      seen.add(lc(clean));
      livePairs.push(`${g}::${clean}`);
    };
    // 1. Live classes taught in this grade
    for (const r of allMarks()) {
      if (classGradeOf(r) === g && (d && !isAdmin() ? deptMatch(d, r.f.Subject) : (typeof isPdeCoreName === "function" ? isPdeCoreName(r.f.Subject) : true))) addSub(r.f.Subject);
    }
    // 2. Active academic subjects from SharePoint Subjects list
    for (const s of S.subjects) {
      if (s.f.Grade === g && s.f.PrintsOnCard !== false && s.f.SubjectType !== "II" && (d && !isAdmin() ? deptMatch(d, s.f.Title) : (typeof isPdeCoreName === "function" ? isPdeCoreName(s.f.Title) : true))) addSub(s.f.Title);
    }
    // 3. Any PDE Settings core subjects not hidden
    for (const sub of pdeSubjectsFor(g)) addSub(sub);
  }
  const allCoreSubjs = livePairs;

  const textVal = sgBankTextFromGroups(activeBank.groups);
  const isAoBank = activeBank.mode === "ao3";
  const bankChars = sgGoalBankSizeChars(custom);
  const bankKb = (bankChars / 1024).toFixed(1);
  const bankMaxKb = (SG_BANK_MAX_CHARS / 1024).toFixed(0);
  const bankWarn = bankChars > SG_BANK_MAX_CHARS * 0.75;

  box.innerHTML = `
    <div class="sg-studio-head">
      <div>
        <h2 style="margin:0">Subject Goal Bank</h2>
        <p class="small muted" style="margin:3px 0 0">${myDept ? `${esc(myDept)} Department · Paste or edit the goals Bobaes can pick for their subjects.` : "G9–G12 Science uses Cambridge AO1–AO3 dropdowns; G6–G8 Science and all other subjects use a simple goal list."}</p>
      </div>
      <span class="small ${bankWarn ? "sg-c-warn" : "muted"}" id="sgBankSize" title="Custom goal bank overrides are stored in PDE Settings (merge-safe across concurrent HOD edits)">Storage: ${bankKb} / ${bankMaxKb} KB</span>
    </div>
    <div id="sgBankFlash"></div>

    <div class="sg-studio-grid">
      <section class="card" style="margin:0">
        <div class="row" style="align-items:flex-end; margin-bottom:12px">
          <label style="flex:1; min-width:220px">
            <span>Select goal bank to view or edit</span>
            <select id="sgBankPick">
              <optgroup label="Department &amp; syllabus banks">
                ${builtInKeys.map((k) => `<option value="${esc(k)}" ${k === activeKey ? "selected" : ""}>${esc(SG_DEFAULTS[k].label)}${custom[k] ? " (customised)" : ""}</option>`).join("")}
              </optgroup>
              ${customOnlyKeys.length ? `<optgroup label="Custom grade &amp; subject lists">
                ${customOnlyKeys.map((k) => `<option value="${esc(k)}" ${k === activeKey ? "selected" : ""}>${esc(custom[k].label || k)}</option>`).join("")}
              </optgroup>` : ""}
            </select>
          </label>
          ${canEdit && allCoreSubjs.length ? `
            <label style="min-width:220px">
              <span>Or customise a specific grade &amp; subject</span>
              <select id="sgNewOverride">
                <option value="">+ Pick grade &amp; subject…</option>
                ${allCoreSubjs.map((p) => { const [gr, su] = p.split("::"); return `<option value="${esc(p)}">${esc(gr)} · ${esc(su)}</option>`; }).join("")}
              </select>
            </label>` : ""}
        </div>

        <div class="row" style="gap:16px; margin-bottom:12px">
          <label class="stu-pick"><input type="checkbox" id="sgModeAo3" ${isAoBank ? "checked" : ""} ${canEdit ? "" : "disabled"}><span><b>3-Goal AO mode</b> (AO1–AO3, for G9–G12 Science)</span></label>
          <label class="stu-pick"><input type="checkbox" id="sgModeMonthly" ${activeBank.monthly !== false ? "checked" : ""} ${canEdit ? "" : "disabled"}><span><b>Monthly check-ins</b></span></label>
        </div>

        <label>
          <span id="sgBankHelpLabel">${isAoBank ? "Goals list — one goal per line under [AO1], [AO2], [AO3] headings" : "Goals list — paste one goal per line"}</span>
          <textarea id="sgBankText" rows="16" style="font-family:Consolas,monospace; font-size:12.5px; line-height:1.5" placeholder="${isAoBank ? "[AO1] Knowledge and understanding\nUse key science terms and units accurately" : "Paste one goal per line, e.g.\nShow every working step clearly\nPractise 5 past-paper questions each week"}" ${canEdit ? "" : "disabled"}>${esc(textVal)}</textarea>
        </label>

        ${canEdit ? `
          <div class="row" style="margin-top:12px; justify-content:space-between; align-items:center">
            <div class="row" style="gap:8px">
              <button type="button" class="btn primary" id="sgSaveBank">Save goal bank</button>
              <button type="button" class="btn small" id="sgPreviewRefresh">Update preview</button>
            </div>
            ${custom[activeKey] ? `<button type="button" class="btn small danger" id="sgResetBank">${SG_DEFAULTS[activeKey] ? "Reset to default" : "Delete override"}</button>` : ""}
          </div>
          <p class="small muted" style="margin:8px 0 0">Note for HODs: if saving shows a permission message, ask ICT to click <b>Setup → 7 · Sync bobaes and apply permissions</b> once to grant HOD write access to PDE Settings.</p>
        ` : `<p class="small muted" style="margin:10px 0 0">Read-only view. Department Heads and Admins can edit goal banks.</p>`}
      </section>

      <section class="card" style="margin:0">
        <h3 style="margin-top:0">Bobae dropdown preview</h3>
        <p class="small muted" style="margin:0 0 12px">What Bobaes see for <b>${esc(activeBank.label)}</b>.</p>
        <div id="sgBankPreview"></div>
      </section>
    </div>`;

  const renderPreview = () => {
    const isAo3 = $("#sgModeAo3", box)?.checked;
    const lbl = $("#sgBankHelpLabel", box);
    if (lbl) lbl.textContent = isAo3 ? "Goals list — one goal per line under [AO1], [AO2], [AO3] headings" : "Goals list — paste one goal per line";
    const parsed = sgParseBulkGoalText($("#sgBankText", box)?.value || "", isAo3);
    const pv = $("#sgBankPreview", box);
    if (!pv) return;
    if (!parsed.length) {
      pv.innerHTML = `<p class="small muted">Paste at least one goal line on the left to preview.</p>`;
      return;
    }
    const singleSimple = !isAo3 && parsed.length === 1;
    pv.innerHTML = parsed.map((grp) => `
      <div class="sg-pv-group">
        ${singleSimple ? `<div class="sg-pv-head"><b>Goal list</b> <span class="muted">(${grp.items.length} options)</span></div>` : `<div class="sg-pv-head"><b>${esc(grp.code)}</b>${grp.title && grp.title !== grp.code ? ` · ${esc(grp.title)}` : ""} <span class="muted">(${grp.items.length})</span></div>`}
        <select style="margin-bottom:8px">
          <option>— Choose a goal —</option>
          ${grp.items.map((it) => `<option>${esc(it.eal)}</option>`).join("")}
          <option>Write my own goal…</option>
        </select>
        <ul class="sg-pv-list">
          ${grp.items.map((it) => `<li>${esc(it.eal)}</li>`).join("")}
        </ul>
      </div>`).join("");
  };
  renderPreview();

  const pickEl = $("#sgBankPick", box);
  if (pickEl) pickEl.onchange = () => { S.sgBankSel = pickEl.value; viewPdeGoalBank(box); };

  const ovEl = $("#sgNewOverride", box);
  if (ovEl) {
    ovEl.onchange = () => {
      const pair = ovEl.value;
      if (!pair) return;
      const [gr, su] = pair.split("::");
      const seed = sgBankFor(gr, su);
      const next = { ...sgCustomBanks(), [pair]: { key: pair, label: `${gr} · ${su}`, dept: myDept || seed.dept || "All", mode: seed.mode, monthly: seed.monthly, groups: seed.groups } };
      S.pde.goalBank = next;
      S.sgBankSel = pair;
      viewPdeGoalBank(box);
    };
  }

  const refBtn = $("#sgPreviewRefresh", box); if (refBtn) refBtn.onclick = renderPreview;
  const txtEl = $("#sgBankText", box); if (txtEl) txtEl.oninput = renderPreview;
  const aoChk = $("#sgModeAo3", box); if (aoChk) aoChk.onchange = renderPreview;

  const saveBtn = $("#sgSaveBank", box);
  if (saveBtn) {
    saveBtn.onclick = async () => {
      const isAo3 = $("#sgModeAo3", box).checked;
      const monthly = $("#sgModeMonthly", box).checked;
      const groups = sgParseBulkGoalText($("#sgBankText", box).value, isAo3);
      const fb = $("#sgBankFlash", box);
      if (!groups.length) {
        fb.innerHTML = notice("warn", "Please paste at least one goal before saving.");
        return;
      }
      const entry = {
        key: activeKey,
        label: activeBank.label || activeKey,
        dept: activeBank.dept || myDept || "All",
        mode: isAo3 ? "ao3" : "flexible",
        monthly,
        groups,
      };
      saveBtn.disabled = true; saveBtn.textContent = "Saving…";
      try {
        const savedMap = await sgSaveGoalBankDelta(activeKey, entry);
        const szEl = $("#sgBankSize", box);
        if (szEl) {
          const ch = sgGoalBankSizeChars(savedMap);
          szEl.textContent = `Storage: ${(ch / 1024).toFixed(1)} / ${(SG_BANK_MAX_CHARS / 1024).toFixed(0)} KB`;
          szEl.className = `small ${ch > SG_BANK_MAX_CHARS * 0.75 ? "sg-c-warn" : "muted"}`;
        }
        fb.innerHTML = notice("ok", `Saved "${esc(activeBank.label)}" (${groups.reduce((t, g) => t + g.items.length, 0)} goals). Bobaes will see this list right away.`);
      } catch (e) {
        fb.innerHTML = notice("error", `Couldn't save goal bank: ${esc(e.message)}`);
      }
      saveBtn.disabled = false; saveBtn.textContent = "Save goal bank";
    };
  }

  const resetBtn = $("#sgResetBank", box);
  if (resetBtn) {
    resetBtn.onclick = async () => {
      if (!confirm(`Remove custom edits for "${activeBank.label}"?`)) return;
      const fb = $("#sgBankFlash", box);
      try {
        await sgSaveGoalBankDelta(activeKey, null);
        if (!SG_DEFAULTS[activeKey]) S.sgBankSel = builtInKeys[0] || "igcse_bio";
        viewPdeGoalBank(box);
      } catch (e) {
        fb.innerHTML = notice("error", `Couldn't reset: ${esc(e.message)}`);
      }
    };
  }
}

// ─────────────────────────────────────────────────────────────
//  WZFS 5 Core Values (Bobae 1+1 Focus + Advisor 5-Value Rubric)
//  Stored inside existing PDE Goals list using reserved Subject
//  keys (__CORE_VALUE_BOBAE__ / __CORE_VALUE_ADVISOR__) — zero
//  SharePoint schema changes & full Bobae item-security safety.
// ─────────────────────────────────────────────────────────────
const CV_BOBAE_KEY = "__CORE_VALUE_BOBAE__";
const CV_ADV_KEY = "__CORE_VALUE_ADVISOR__";
const isCvSubject = (sub) => /^__CORE_VALUE_/i.test(String(sub || ""));

const CV_LEVELS = [
  { v: 1, short: "1 · Beginning",  label: "Beginning (1)" },
  { v: 2, short: "2 · Developing", label: "Developing (2)" },
  { v: 3, short: "3 · Proficient", label: "Proficient (3)" },
  { v: 4, short: "4 · Advanced",   label: "Advanced (4)" },
];

const CV_LIST = [
  {
    key: "responsibility",
    name: "Responsibility",
    short: "Resp.",
    area: "Attendance",
    rubric: [
      "Misses significant days without notice; submits many catch-up forms.",
      "Misses some days; communicates occasionally; submits several catch-up forms.",
      "Consistent attendance; communicates absences; submits few catch-up forms.",
      "Perfect attendance; proactive in notifying; submits no catch-up forms.",
    ],
    starters: [
      "Arrive on time every day and notify early if absent",
      "Keep zero missing assignments or catch-up forms",
      "Check my schedule each evening and pack everything ready",
    ],
  },
  {
    key: "respect",
    name: "Respect",
    short: "Respect",
    area: "Attitude and Conduct",
    rubric: [
      "Disruptive behavior; often disrespectful.",
      "Sometimes respectful; improving conduct.",
      "Respectful; participates constructively.",
      "Highly respectful; leads others in positive conduct.",
    ],
    starters: [
      "Listen attentively in every class without side conversations",
      "Speak kindly and support classmates during group work",
      "Maintain zero yellow cards and lead by positive example",
    ],
  },
  {
    key: "self_expression",
    name: "Self-expression",
    short: "Self-expr.",
    area: "Arts and performance activities",
    rubric: [
      "Limited creativity; follows instructions only.",
      "Shows some creativity; needs guidance.",
      "Demonstrates originality and personal style.",
      "Highly creative; pushes boundaries of self-expression.",
    ],
    starters: [
      "Share an original project or performance in Art or Music",
      "Participate actively in a school assembly or showcase",
      "Try a new creative technique and reflect on my style",
    ],
  },
  {
    key: "holistic",
    name: "Holistic Education",
    short: "Holistic",
    area: "Participation in special events",
    rubric: [
      "Seldom joins in; lacks awareness of activities.",
      "Participates occasionally; shows emerging interest.",
      "Regular participation; values learning opportunities.",
      "Proactively engages; inspires others to join.",
    ],
    starters: [
      "Join at least two school events, clubs, or competitions",
      "Volunteer to help organise a school or class activity",
      "Encourage classmates to take part in special school events",
    ],
  },
  {
    key: "wisdom",
    name: "Wisdom",
    short: "Wisdom",
    area: "Physical Activities",
    rubric: [
      "Disengaged; lacks commitment to physical health.",
      "Participates but shows little initiative.",
      "Committed to personal fitness; encourages others.",
      "Advocates for health; leads initiatives in physical wellness.",
    ],
    starters: [
      "Give full effort in every PE lesson and warm-up",
      "Stay active at least 3 times a week outside class",
      "Encourage teammates and practise healthy daily habits",
    ],
  },
];

const cvByKey = (k) => CV_LIST.find((c) => c.key === k) || null;
const cvLevelLabel = (v) => (CV_LEVELS.find((x) => x.v === Number(v)) || {}).label || "–";

function cvSemesterMonths() {
  return /spring/i.test(String(P().semester || ""))
    ? ["Mar", "Apr", "May", "Jun"]
    : ["Sep", "Oct", "Nov", "Dec"];
}

function cvEnsureStyles() {
  if (typeof document === "undefined" || document.getElementById("cv-styles")) return;
  const st = document.createElement("style");
  st.id = "cv-styles";
  st.textContent = `
    .cv-card { margin-top: 16px; }
    .cv-halves { display: grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap: 12px; margin-top: 10px; }
    .cv-half { padding: 12px 14px; border: 1px solid var(--border); border-radius: 10px; background: var(--surface-2); }
    .cv-half-head { display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 8px; }
    .cv-half-head b { font-size: 14px; }
    .cv-checks { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; margin-top: 8px; font-size: 12.5px; color: var(--muted); }
    .cv-checks label { display: inline-flex; flex-direction: row; align-items: center; gap: 5px; margin: 0; cursor: pointer; font-weight: 500; color: var(--text); }
    .cv-checks input[type="checkbox"] { width: auto; margin: 0; }
    .cv-chips { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 6px; }
    .cv-chip { border: 1px solid var(--border); background: var(--surface); color: var(--text); border-radius: 6px; padding: 3px 8px; font-size: 12px; cursor: pointer; text-align: left; }
    .cv-chip:hover { border-color: var(--accent); }
    .cv-summary-strip { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 8px; margin-top: 10px; }
    .cv-pill { padding: 8px 10px; border: 1px solid var(--border); border-radius: 8px; background: var(--surface-2); font-size: 12.5px; }
    .cv-pill .cv-p-val { font-weight: 700; margin-top: 2px; }
    .cv-adv-sel { width: 112px !important; min-width: 104px; padding: 4px 6px !important; font-size: 12.5px !important; }
    .cv-m-grid { display: flex; gap: 5px; align-items: center; flex-wrap: nowrap; }
    .cv-m-grid label { display: inline-flex; flex-direction: column; align-items: center; gap: 1px; font-size: 10.5px; color: var(--muted); margin: 0; cursor: pointer; }
    .cv-m-grid input[type="checkbox"] { width: auto; margin: 0; }
  `;
  document.head.appendChild(st);
}

function cvParseRowJson(row) {
  if (!row || !row.f) return null;
  const raw = String(row.f.GoalMeta || "").trim();
  if (raw.startsWith("{")) {
    try { return JSON.parse(raw); } catch (_) {}
  }
  const ap = String(row.f.ActionPlan || "");
  const m = /\[\[SMART:(\{[\s\S]*\})\]\]\s*$/.exec(ap);
  if (m) {
    try { return JSON.parse(m[1]); } catch (_) {}
  }
  return null;
}

function cvRecordOf(sid) {
  const bRow = goalOf(sid, CV_BOBAE_KEY);
  const aRow = goalOf(sid, CV_ADV_KEY);
  const bObj = cvParseRowJson(bRow) || {};
  const aObj = cvParseRowJson(aRow) || {};
  const bAdv = bObj.advisor && typeof bObj.advisor === "object" ? bObj.advisor : null;
  const aAdv = aObj.advisor && typeof aObj.advisor === "object" ? aObj.advisor : null;
  let adv = null;
  if (bAdv && aAdv) adv = String(bAdv.updatedAt || "") >= String(aAdv.updatedAt || "") ? bAdv : aAdv;
  else adv = bAdv || aAdv;
  return {
    bRow,
    aRow,
    p1: {
      cv: bObj.p1?.cv || "",
      goal: bObj.p1?.goal || "",
      checks: { m1: Boolean(bObj.p1?.checks?.m1), m2: Boolean(bObj.p1?.checks?.m2) },
    },
    p2: {
      cv: bObj.p2?.cv || "",
      goal: bObj.p2?.goal || "",
      checks: { m3: Boolean(bObj.p2?.checks?.m3), m4: Boolean(bObj.p2?.checks?.m4) },
    },
    advisor: {
      ratings: {
        responsibility: Number(adv?.ratings?.responsibility) || 0,
        respect: Number(adv?.ratings?.respect) || 0,
        self_expression: Number(adv?.ratings?.self_expression) || 0,
        holistic: Number(adv?.ratings?.holistic) || 0,
        wisdom: Number(adv?.ratings?.wisdom) || 0,
      },
      monthly: {
        resp: [Boolean(adv?.monthly?.resp?.[0]), Boolean(adv?.monthly?.resp?.[1]), Boolean(adv?.monthly?.resp?.[2]), Boolean(adv?.monthly?.resp?.[3])],
        respect: [Boolean(adv?.monthly?.respect?.[0]), Boolean(adv?.monthly?.respect?.[1]), Boolean(adv?.monthly?.respect?.[2]), Boolean(adv?.monthly?.respect?.[3])],
      },
      note: adv?.note || "",
      by: adv?.by || "",
      updatedAt: adv?.updatedAt || "",
    },
  };
}

// Compute zero-extra-work hints from existing subject Behaviour scores, PDE Cards, Attendance, Art/Music/PE marks, and Awards
function cvAutoHintsFor(sid, grade) {
  const hints = {};
  const curRows = ((S.marks && S.marks[grade]) || []).filter((r) => r.f.StudentID === sid);
  const midRows = ((S.midMarks && S.midMarks[grade]) || []).filter((r) => r.f.StudentID === sid);
  const rows = curRows.length ? curRows : midRows;

  // 1. Respect: average Behaviour across all subjects (Report card 1=Excellent -> Rubric 4=Advanced) + PDE Cards
  const behVals = rows.map((r) => Number(r.f.Behaviour)).filter((v) => v >= 1 && v <= 4);
  const gt = typeof greenTotal === "function" ? greenTotal(sid) : 0;
  const yt = typeof yellowTotal === "function" ? yellowTotal(sid) : 0;
  if (behVals.length) {
    const avgBeh = behVals.reduce((a, b) => a + b, 0) / behVals.length;
    let rubric = Math.round(5 - avgBeh); // 1->4, 2->3, 3->2, 4->1
    if (yt >= 4) rubric = Math.min(rubric, 1);
    else if (yt >= 2) rubric = Math.min(rubric, 2);
    else if (yt === 0 && gt >= 5 && (5 - avgBeh) >= 3.3) rubric = 4;
    rubric = Math.max(1, Math.min(4, rubric));
    hints.respect = {
      suggested: rubric,
      note: `Auto-suggested ${rubric} from avg Behaviour ${avgBeh.toFixed(1)} (${behVals.length} subj)${gt || yt ? ` · ${gt}G/${yt}Y` : ""}`,
    };
  } else if (gt || yt) {
    const rubric = yt >= 3 ? 2 : gt >= 4 && yt === 0 ? 4 : 3;
    hints.respect = { suggested: rubric, note: `From cards: ${gt}G / ${yt}Y` };
  }

  // 2. Responsibility: check uploaded Attendance sheet if available
  if (S.attendance && Array.isArray(S.attendance.rows)) {
    const ar = S.attendance.rows.find((r) => {
      const id = String(r.StudentID || r["Student ID"] || r.ID || "").trim().toLowerCase();
      return id && id === lc(sid);
    });
    if (ar) {
      const abs = Number(ar.Unauthorized || ar["Unauthorized Absences"] || ar.Absent || 0) || 0;
      const auth = Number(ar.Authorized || ar["Authorized Absences"] || 0) || 0;
      const totAbs = abs + auth;
      const sug = abs >= 4 || totAbs >= 8 ? 1 : abs >= 2 || totAbs >= 4 ? 2 : totAbs === 0 ? 4 : 3;
      hints.responsibility = { suggested: sug, note: `Attendance sheet: ${totAbs} absence(s)` };
    }
  }

  // 3. Self-expression (Art / Music / Drama marks)
  const artRows = rows.filter((r) => /\b(art|music|drama|band|choir|design)\b/i.test(String(r.f.Subject || "")) && !blank(r.f.Score));
  if (artRows.length) {
    const avg = artRows.reduce((s, r) => s + Number(r.f.Score), 0) / artRows.length;
    hints.self_expression = { note: `${artRows.map((r) => `${r.f.Subject} ${r.f.Score}%`).join(", ")} (avg ${Math.round(avg)}%)` };
  }

  // 4. Wisdom (PE marks)
  const peRows = rows.filter((r) => /\b(pe|physical\s*ed|sport)\b/i.test(String(r.f.Subject || "")) && !blank(r.f.Score));
  if (peRows.length) {
    hints.wisdom = { note: peRows.map((r) => `${r.f.Subject} ${r.f.Score}%`).join(", ") };
  }

  // 5. Holistic Education (Awards / Events count)
  const awCount = (S.awards || []).filter((a) => a.f.StudentID === sid).length;
  if (awCount) {
    hints.holistic = { note: `${awCount} award${awCount === 1 ? "" : "s"} recorded this semester` };
  }

  return hints;
}

async function cvSaveBobae(st, enteredBy, p1, p2) {
  const cur = cvRecordOf(st.Title);
  const payload = {
    kind: "cv_bobae",
    p1: {
      cv: p1.cv || "",
      goal: String(p1.goal || "").trim().slice(0, 180),
      checks: { m1: Boolean(p1.checks?.m1), m2: Boolean(p1.checks?.m2) },
    },
    p2: {
      cv: p2.cv || "",
      goal: String(p2.goal || "").trim().slice(0, 180),
      checks: { m3: Boolean(p2.checks?.m3), m4: Boolean(p2.checks?.m4) },
    },
    advisor: cur.advisor.updatedAt ? cur.advisor : null,
  };
  const label1 = cvByKey(payload.p1.cv)?.name || "";
  const label2 = cvByKey(payload.p2.cv)?.name || "";
  const summary = [label1 ? `Pre-Mid: ${label1}` : "", label2 ? `Post-Mid: ${label2}` : ""].filter(Boolean).join(" · ") || "Core Value focus";
  return sgPatchOrPostGoal(st, CV_BOBAE_KEY, enteredBy, {
    TargetScore: null,
    Goal: summary.slice(0, PD().goalMax),
    ActionPlan: [payload.p1.goal, payload.p2.goal].filter(Boolean).join(" | ").slice(0, PD().planMax),
  }, payload);
}

async function cvSaveAdvisor(st, ratings, monthly, note) {
  const cur = cvRecordOf(st.Title);
  const advBlock = {
    ratings: {
      responsibility: Number(ratings.responsibility) || 0,
      respect: Number(ratings.respect) || 0,
      self_expression: Number(ratings.self_expression) || 0,
      holistic: Number(ratings.holistic) || 0,
      wisdom: Number(ratings.wisdom) || 0,
    },
    monthly: {
      resp: [Boolean(monthly?.resp?.[0]), Boolean(monthly?.resp?.[1]), Boolean(monthly?.resp?.[2]), Boolean(monthly?.resp?.[3])],
      respect: [Boolean(monthly?.respect?.[0]), Boolean(monthly?.respect?.[1]), Boolean(monthly?.respect?.[2]), Boolean(monthly?.respect?.[3])],
    },
    note: String(note || "").trim().slice(0, 220),
    by: S.meName || S.me || "Advisor",
    updatedAt: new Date().toISOString(),
  };
  const summary = CV_LIST.map((c) => `${c.short} ${advBlock.ratings[c.key] || "–"}`).join(" · ");
  // If the Bobae already created __CORE_VALUE_BOBAE__, patch that row so they can read Advisor ratings too!
  if (cur.bRow) {
    const existingObj = cvParseRowJson(cur.bRow) || {};
    const nextMeta = { ...existingObj, kind: "cv_bobae", advisor: advBlock };
    return sgPatchOrPostGoal(st, CV_BOBAE_KEY, cur.bRow.f.EnteredBy || "Bobae", {
      TargetScore: null,
      Goal: cur.bRow.f.Goal || summary,
      ActionPlan: sgStripFallback(cur.bRow.f.ActionPlan || ""),
      TeacherFeedback: advBlock.note || summary,
    }, nextMeta);
  }
  // Otherwise store on __CORE_VALUE_ADVISOR__ so we never block the Bobae from creating their own row later
  return sgPatchOrPostGoal(st, CV_ADV_KEY, "Advisor: " + (S.meName || S.me), {
    TargetScore: null,
    Goal: summary,
    ActionPlan: advBlock.note || "",
    TeacherFeedback: advBlock.note || "",
  }, { kind: "cv_advisor", advisor: advBlock });
}

function cvRubricDetailsHtml() {
  return `<details class="small" style="margin-top:10px">
    <summary style="cursor:pointer;font-weight:600">Core Values Evaluation Rubric (1–4)</summary>
    <div class="table-wrap" style="margin-top:8px">
      <table>
        <thead><tr><th>Core Value</th><th>1 · Beginning</th><th>2 · Developing</th><th>3 · Proficient</th><th>4 · Advanced</th></tr></thead>
        <tbody>
          ${CV_LIST.map((c) => `<tr>
            <td><b>${esc(c.name)}</b><div class="muted">${esc(c.area)}</div></td>
            ${c.rubric.map((txt) => `<td>${esc(txt)}</td>`).join("")}
          </tr>`).join("")}
        </tbody>
      </table>
    </div>
  </details>`;
}

// ── Bobae (and G1–G5 Advisor-entry) Core Value Focus Card ────
function cvBobaeCardHtml(st, who) {
  cvEnsureStyles();
  const rec = cvRecordOf(st.Title);
  const months = cvSemesterMonths();
  const isPostMid = !isMidterm();
  const advRated = CV_LIST.some((c) => rec.advisor.ratings[c.key] > 0);
  const renderStarters = (cvKey, part) => {
    const cv = cvByKey(cvKey);
    if (!cv) return "";
    return `<div class="cv-chips">${cv.starters.map((txt) => `<button type="button" class="cv-chip" data-cv-chip="${part}" data-cv-txt="${esc(txt)}">+ ${esc(txt)}</button>`).join("")}</div>`;
  };
  return `
    <section class="card cv-card" data-cv-bobae="${esc(st.Title)}">
      <div class="row" style="justify-content:space-between;align-items:center">
        <div>
          <h3 style="margin:0">Core Values Focus</h3>
          <p class="small muted" style="margin:2px 0 0">Pick <b>1 Core Value</b> to focus on before Midterm, and a <b>2nd Core Value</b> after Midterm. Your advisor rates all 5 Core Values each semester.</p>
        </div>
        <div class="row" style="gap:8px;align-items:center">
          <span class="small muted" data-cv-state></span>
          <button type="button" class="btn primary small" data-cv-save>Save Core Values</button>
        </div>
      </div>

      <div class="cv-halves">
        <div class="cv-half">
          <div class="cv-half-head">
            <b>Part 1 · Start to Midterm</b>
            <span class="small muted">${esc(months[0])} – ${esc(months[1])}</span>
          </div>
          <label><span>Focus Core Value #1</span>
            <select data-cv-sel="p1">
              <option value="">— Choose 1 Core Value —</option>
              ${CV_LIST.map((c) => `<option value="${c.key}" ${rec.p1.cv === c.key ? "selected" : ""}>${esc(c.name)} (${esc(c.area)})</option>`).join("")}
            </select>
          </label>
          <label style="margin-top:8px"><span>My 1-sentence commitment</span>
            <input type="text" maxlength="180" data-cv-goal="p1" value="${esc(rec.p1.goal)}" placeholder="e.g. I will arrive on time and stay focused every day">
          </label>
          <div data-cv-chips-wrap="p1">${renderStarters(rec.p1.cv, "p1")}</div>
          <div class="cv-checks">
            <span>Monthly self check-in:</span>
            <label><input type="checkbox" data-cv-chk="m1" ${rec.p1.checks.m1 ? "checked" : ""}> ${esc(months[0])} on track</label>
            <label><input type="checkbox" data-cv-chk="m2" ${rec.p1.checks.m2 ? "checked" : ""}> ${esc(months[1])} on track</label>
          </div>
        </div>

        <div class="cv-half">
          <div class="cv-half-head">
            <b>Part 2 · Midterm to Final</b>
            <span class="small muted">${esc(months[2])} – ${esc(months[3])}${!isPostMid ? " · Optional until Midterm" : ""}</span>
          </div>
          <label><span>Focus Core Value #2</span>
            <select data-cv-sel="p2">
              <option value="">— Choose a 2nd Core Value —</option>
              ${CV_LIST.map((c) => `<option value="${c.key}" ${rec.p2.cv === c.key ? "selected" : ""}>${esc(c.name)} (${esc(c.area)})</option>`).join("")}
            </select>
          </label>
          <div class="small" style="color:var(--warn);margin-top:4px" data-cv-same-warn ${rec.p1.cv && rec.p2.cv && rec.p1.cv === rec.p2.cv ? "" : "hidden"}>Tip: Try choosing a different Core Value for Part 2 so you grow in two areas this semester.</div>
          <label style="margin-top:8px"><span>My 1-sentence commitment</span>
            <input type="text" maxlength="180" data-cv-goal="p2" value="${esc(rec.p2.goal)}" placeholder="e.g. I will join two school events and encourage classmates">
          </label>
          <div data-cv-chips-wrap="p2">${renderStarters(rec.p2.cv, "p2")}</div>
          <div class="cv-checks">
            <span>Monthly self check-in:</span>
            <label><input type="checkbox" data-cv-chk="m3" ${rec.p2.checks.m3 ? "checked" : ""}> ${esc(months[2])} on track</label>
            <label><input type="checkbox" data-cv-chk="m4" ${rec.p2.checks.m4 ? "checked" : ""}> ${esc(months[3])} on track</label>
          </div>
        </div>
      </div>

      ${advRated ? `
        <div style="margin-top:12px">
          <div class="small muted"><b>Advisor's 5 Core Value ratings</b>${rec.advisor.by ? ` · ${esc(rec.advisor.by)}` : ""}</div>
          <div class="cv-summary-strip">
            ${CV_LIST.map((c) => `<div class="cv-pill"><div>${esc(c.name)}</div><div class="cv-p-val">${esc(cvLevelLabel(rec.advisor.ratings[c.key]))}</div></div>`).join("")}
          </div>
          ${rec.advisor.note ? `<p class="small muted" style="margin:6px 0 0"><b>Advisor note:</b> ${esc(rec.advisor.note)}</p>` : ""}
        </div>` : ""}
      ${cvRubricDetailsHtml()}
    </section>`;
}

function cvBindBobaeCard(root, enteredBy, onAfterChange) {
  $$("[data-cv-bobae]", root).forEach((box) => {
    const sid = box.dataset.cvBobae;
    const st = S.studentMode && !S.viewAs ? S.student : (studentById(sid)?.f || S.student);
    if (!st) return;

    const refreshChips = (part) => {
      const sel = box.querySelector(`[data-cv-sel="${part}"]`);
      const wrap = box.querySelector(`[data-cv-chips-wrap="${part}"]`);
      const cv = cvByKey(sel?.value);
      if (wrap) {
        wrap.innerHTML = cv
          ? `<div class="cv-chips">${cv.starters.map((txt) => `<button type="button" class="cv-chip" data-cv-chip="${part}" data-cv-txt="${esc(txt)}">+ ${esc(txt)}</button>`).join("")}</div>`
          : "";
        wrap.querySelectorAll("[data-cv-chip]").forEach((btn) => {
          btn.onclick = () => {
            const inp = box.querySelector(`[data-cv-goal="${part}"]`);
            if (inp) { inp.value = btn.dataset.cvTxt || ""; inp.focus(); }
          };
        });
      }
      const s1 = box.querySelector('[data-cv-sel="p1"]')?.value || "";
      const s2 = box.querySelector('[data-cv-sel="p2"]')?.value || "";
      const warn = box.querySelector("[data-cv-same-warn]");
      if (warn) warn.hidden = !(s1 && s2 && s1 === s2);
    };

    ["p1", "p2"].forEach((part) => {
      const sel = box.querySelector(`[data-cv-sel="${part}"]`);
      if (sel) sel.onchange = () => refreshChips(part);
      box.querySelectorAll(`[data-cv-chip="${part}"]`).forEach((btn) => {
        btn.onclick = () => {
          const inp = box.querySelector(`[data-cv-goal="${part}"]`);
          if (inp) { inp.value = btn.dataset.cvTxt || ""; inp.focus(); }
        };
      });
    });

    const saveBtn = box.querySelector("[data-cv-save]");
    const stEl = box.querySelector("[data-cv-state]");
    if (saveBtn) {
      saveBtn.onclick = async () => {
        const p1 = {
          cv: box.querySelector('[data-cv-sel="p1"]')?.value || "",
          goal: box.querySelector('[data-cv-goal="p1"]')?.value || "",
          checks: {
            m1: Boolean(box.querySelector('[data-cv-chk="m1"]')?.checked),
            m2: Boolean(box.querySelector('[data-cv-chk="m2"]')?.checked),
          },
        };
        const p2 = {
          cv: box.querySelector('[data-cv-sel="p2"]')?.value || "",
          goal: box.querySelector('[data-cv-goal="p2"]')?.value || "",
          checks: {
            m3: Boolean(box.querySelector('[data-cv-chk="m3"]')?.checked),
            m4: Boolean(box.querySelector('[data-cv-chk="m4"]')?.checked),
          },
        };
        if (!p1.cv && !p2.cv) {
          if (stEl) { stEl.style.color = "var(--warn)"; stEl.textContent = "Pick at least Part 1 Core Value first."; }
          return;
        }
        saveBtn.disabled = true;
        if (stEl) { stEl.style.color = ""; stEl.textContent = "Saving…"; }
        try {
          await cvSaveBobae(st, enteredBy, p1, p2);
          if (stEl) { stEl.style.color = "var(--ok)"; stEl.textContent = "Saved ✓"; }
          if (onAfterChange) onAfterChange();
        } catch (e) {
          if (stEl) { stEl.style.color = "var(--bad)"; stEl.textContent = e.message || "Not saved"; }
          saveBtn.disabled = false;
        }
      };
    }
  });
}

// ── Advisor & Leadership Panel: All 5 Core Values (1–4) + Light Monthly Ticks ──
function cvAdvisorPanelHtml(grade, roster, editable) {
  if (!grade || !roster || !roster.length) return "";
  cvEnsureStyles();
  const months = cvSemesterMonths();
  const ratedCount = roster.filter((s) => {
    const r = cvRecordOf(s.f.Title).advisor.ratings;
    return CV_LIST.every((c) => r[c.key] > 0);
  }).length;
  const focusCount = roster.filter((s) => {
    const rec = cvRecordOf(s.f.Title);
    return Boolean(rec.p1.cv || rec.p2.cv);
  }).length;

  return `
    <details class="card cv-card" id="cvAdvPanel" open>
      <summary style="cursor:pointer;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap">
        <span><b>Core Values — ${esc(grade)} (Advisor 5-Value Ratings)</b> <span class="small muted" style="margin-left:8px">${focusCount}/${roster.length} bobae focus set · ${ratedCount}/${roster.length} rated</span></span>
      </summary>
      <div style="margin-top:10px">
        <div class="row" style="justify-content:space-between;align-items:center;margin-bottom:10px;gap:8px;flex-wrap:wrap">
          <p class="small muted" style="margin:0">Each bobae chooses <b>1 Core Value</b> before Midterm and <b>1</b> after Midterm. Class advisors rate all <b>5 Core Values (1–4)</b> once per term — <b>Respect</b> auto-suggests from all subject Behaviour scores &amp; cards.</p>
          ${editable ? `<div class="row" style="gap:6px;align-items:center">
            <button type="button" class="btn small" id="cvAutoFillBtn" title="Pre-fill blank Respect ratings using the average of all subjects' Behaviour scores and PDE cards">Auto-fill Respect from Behaviour</button>
            <button type="button" class="btn primary small" id="cvAdvSaveAll" disabled>Save Core Values</button>
            <span class="small muted" id="cvAdvState"></span>
          </div>` : ""}
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Bobae &amp; Focus CVs</th>
                ${CV_LIST.map((c) => `<th title="${esc(c.name)} (${esc(c.area)})">${esc(c.short)}<div class="small muted" style="font-weight:400">${esc(c.area.split(" ")[0])}</div></th>`).join("")}
                <th title="Optional light monthly check-in ticks (Responsibility & Respect)">Monthly (${esc(months[0])}–${esc(months[3])})</th>
              </tr>
            </thead>
            <tbody>
              ${roster.map((s) => {
                const sid = s.f.Title;
                const rec = cvRecordOf(sid);
                const hints = cvAutoHintsFor(sid, grade);
                const p1Name = cvByKey(rec.p1.cv)?.short || "—";
                const p2Name = cvByKey(rec.p2.cv)?.short || "—";
                const focusTitle = [
                  rec.p1.cv ? `Pre-Mid: ${cvByKey(rec.p1.cv)?.name}${rec.p1.goal ? " — " + rec.p1.goal : ""}` : "",
                  rec.p2.cv ? `Post-Mid: ${cvByKey(rec.p2.cv)?.name}${rec.p2.goal ? " — " + rec.p2.goal : ""}` : "",
                ].filter(Boolean).join("\n");
                return `<tr data-cv-row="${esc(sid)}">
                  <td class="small" title="${esc(focusTitle)}">
                    <b>${esc(s.f.CalledName || s.f.FullName)}</b>
                    <div class="muted">1: ${esc(p1Name)} · 2: ${esc(p2Name)}</div>
                  </td>
                  ${CV_LIST.map((c) => {
                    const val = rec.advisor.ratings[c.key] || 0;
                    const h = hints[c.key];
                    const tip = h ? h.note : `${c.name} (${c.area})`;
                    return `<td title="${esc(tip)}">
                      ${editable ? `<select class="cv-adv-sel" data-cv-r="${c.key}" data-cv-sug="${h?.suggested || ""}">
                        <option value="">${h?.suggested ? `— (${h.suggested}?)` : "—"}</option>
                        ${CV_LEVELS.map((lv) => `<option value="${lv.v}" ${val === lv.v ? "selected" : ""}>${lv.short}</option>`).join("")}
                      </select>` : `<span class="small">${val ? esc(cvLevelLabel(val)) : "–"}</span>`}
                    </td>`;
                  }).join("")}
                  <td>
                    <div class="cv-m-grid" title="Optional quick monthly check-in (Resp. & Respect on track)">
                      ${months.map((m, idx) => `<label>
                        <span>${esc(m)}</span>
                        <input type="checkbox" data-cv-m="${idx}" ${rec.advisor.monthly.resp[idx] || rec.advisor.monthly.respect[idx] ? "checked" : ""} ${editable ? "" : "disabled"}>
                      </label>`).join("")}
                    </div>
                  </td>
                </tr>`;
              }).join("")}
            </tbody>
          </table>
        </div>
        ${cvRubricDetailsHtml()}
      </div>
    </details>`;
}

function cvBindAdvisorPanel(root, grade, roster, onAfterChange) {
  const panel = $("#cvAdvPanel", root);
  if (!panel) return;
  const dirtySids = new Set();
  const saveBtn = $("#cvAdvSaveAll", panel);
  const stEl = $("#cvAdvState", panel);
  const syncBtn = () => {
    if (!saveBtn) return;
    saveBtn.disabled = dirtySids.size === 0;
    saveBtn.textContent = dirtySids.size ? `Save Core Values (${dirtySids.size})` : "Save Core Values";
  };

  $$("tr[data-cv-row]", panel).forEach((tr) => {
    const sid = tr.dataset.cvRow;
    tr.querySelectorAll("select[data-cv-r], input[data-cv-m]").forEach((el) => {
      el.onchange = () => { dirtySids.add(sid); syncBtn(); };
    });
  });

  const autoBtn = $("#cvAutoFillBtn", panel);
  if (autoBtn) {
    autoBtn.onclick = () => {
      let filled = 0;
      $$("tr[data-cv-row]", panel).forEach((tr) => {
        const sid = tr.dataset.cvRow;
        ["respect", "responsibility"].forEach((key) => {
          const sel = tr.querySelector(`select[data-cv-r="${key}"]`);
          if (sel && !sel.value && sel.dataset.cvSug) {
            sel.value = sel.dataset.cvSug;
            dirtySids.add(sid);
            filled++;
          }
        });
      });
      syncBtn();
      if (stEl) stEl.textContent = filled ? `Suggested ${filled} rating(s) — click Save to keep.` : "No new auto-suggestions available yet.";
    };
  }

  if (saveBtn) {
    saveBtn.onclick = async () => {
      const sids = [...dirtySids];
      if (!sids.length) return;
      saveBtn.disabled = true;
      if (stEl) { stEl.style.color = ""; stEl.textContent = `Saving 0/${sids.length}…`; }
      let ok = 0, fail = 0;
      for (const sid of sids) {
        const tr = panel.querySelector(`tr[data-cv-row="${CSS.escape(sid)}"]`);
        const st = roster.find((s) => s.f.Title === sid)?.f;
        if (!tr || !st) continue;
        const ratings = {};
        CV_LIST.forEach((c) => { ratings[c.key] = Number(tr.querySelector(`select[data-cv-r="${c.key}"]`)?.value) || 0; });
        const mTicks = [0, 1, 2, 3].map((i) => Boolean(tr.querySelector(`input[data-cv-m="${i}"]`)?.checked));
        try {
          await cvSaveAdvisor(st, ratings, { resp: mTicks, respect: mTicks }, "");
          ok++;
          dirtySids.delete(sid);
          if (stEl) stEl.textContent = `Saving ${ok}/${sids.length}…`;
        } catch (_) {
          fail++;
        }
      }
      if (stEl) {
        stEl.style.color = fail ? "var(--warn)" : "var(--ok)";
        stEl.textContent = fail ? `Saved ${ok}, ${fail} failed.` : `Saved ${ok} bobae(s) ✓`;
      }
      syncBtn();
      if (!fail && onAfterChange) onAfterChange();
    };
  }
}

