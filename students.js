/* ════════════════════════════════════════════════════════════════
   WZFS Student Administration Studio (students.js)
   Lazy-loaded ONLY when authorized staff (ICT / Report Team:
   Glen, Keating, Ryan, Peter, Andy — direct edit + approver;
   Leadership: Arsenio, Daniel — view, export + submit for approval)
   open the "Bobaes" tab.
   ════════════════════════════════════════════════════════════════ */

const SA_TRANSPORT_PRESETS = ["Personal Trans", "BUS 1", "BUS 2", "Dorm"];
const SA_REQUESTS_TITLE = "studentRequests";

const SA = {
  subTab: "directory",       // "directory" | "add" | "master" | "pictures" | "promote" | "approvals"
  q: "",
  grade: "ALL",
  status: "Active",          // "Active" | "Withdrawn" | "ALL"
  program: "ALL",            // "ALL" | "WZFS" | "ZSA"
  transport: "ALL",          // "ALL" | preset | "__NONE__"
  missingPhoto: false,
  editId: null,              // SharePoint item id currently open in editor
  confirmLeaveId: null,      // Inline 2-click confirm for Mark Left in Directory table
  unlockId: false,           // Explicit admin toggle to edit Student ID
  showRecent: false,         // Toggle recent master changes drawer
  recentRows: null,
  // SharePoint optional columns check (KoreanName, Transport)
  colsChecked: false,
  hasKoreanCol: true,
  hasTransportCol: true,
  // Pending approval requests (stored in Reporting Settings -> studentRequests)
  requests: [],
  requestsLoaded: false,
  // Korean & Transport Excel supplement panel
  showImportPanel: false,
  importPreview: null,
  // Add Bobae form state
  addProgram: "WZFS",        // "WZFS" | "ZSA"
  addGrade: "G1",
  addZsaGrade: "G10",
  addManualId: false,
  addPhotoFile: null,
  addPhotoPreview: "",
  // Master List state
  masterHighlight: null,     // Joined semester filter to highlight green (null = auto current term)
  // Picture List state
  picGrade: "ALL",
  // Grade Promotion state
  promoGradeFilter: "ALL",
  promoPlan: null,           // Map<itemId, { include, targetGrade, targetStatus }>
  promoConfirm: "",
  // Photo drive cache
  photoDriveId: null,
  busy: false,
};

function saIsDirect() {
  return typeof canStudentAdminDirect === "function" ? canStudentAdminDirect() : isReportTeam();
}

// ── Academic year & WZFS Student ID engine ──────────────────────
// Rule agreed by WZFS:
//   Format: WZFS + 2-digit Year of Graduation + 4-digit running sequence
//   - Regular WZFS: 0001–8999 (global running sequence, never reused even if Withdrawn)
//   - ZSA:          9001–9999 (ZSA running sequence, never reused)
//   - Legacy IDs (e.g. WZFS38183S1 → 0183, bare 9001 → 9001) are also scanned so numbers never collide.
function saAcademicEndYear(academicYear) {
  const s = String(academicYear || "").trim();
  const m = s.match(/^(\d{4})\s*[-–/]\s*(\d{2,4})$/);
  if (m) {
    const end = m[2].length === 2 ? Math.floor(Number(m[1]) / 100) * 100 + Number(m[2]) : Number(m[2]);
    if (end >= 2000 && end <= 2150) return end;
  }
  const y4 = s.match(/^(\d{4})/);
  if (y4) return Number(y4[1]) + 1;
  return new Date().getFullYear() + 1;
}

function saGradeNumber(grade) {
  const m = String(grade || "").trim().match(/^G(\d{1,2})\b/i);
  return m ? Number(m[1]) : null;
}

function saGradYearForGrade(grade, academicYear) {
  const num = saGradeNumber(grade);
  if (!num || num < 1 || num > 12) return null;
  return saAcademicEndYear(academicYear) + (12 - num);
}

function saDepartmentForGrade(grade) {
  const g = String(grade || "").trim();
  if (g === "ZSA") return "ZSA";
  const num = saGradeNumber(g);
  if (!num) return "";
  if (num <= 5) return "Primary";
  if (num <= 8) return "Middle";
  return "High";
}

function saParseSequence(studentId) {
  const raw = String(studentId || "").trim().toUpperCase();
  if (!raw) return null;
  // Standard new format: WZFS + 2-digit YY + 4-digit sequence (e.g. WZFS270206, WZFS299001)
  const mNew = raw.match(/^WZFS(\d{2})(\d{4})$/);
  if (mNew) {
    const seq = Number(mNew[2]);
    return { seq, isZsa: seq >= 9000, gradYY: mNew[1], legacy: false };
  }
  // Legacy format: WZFS + 2-digit YY + 3 or 4 digits + optional S1/S2 suffix (e.g. WZFS38183S1)
  const mOld = raw.match(/^WZFS(\d{2})(\d{3,4})(?:S\d+)?$/);
  if (mOld) {
    const seq = Number(mOld[2]);
    return { seq, isZsa: seq >= 9000, gradYY: mOld[1], legacy: true };
  }
  // Legacy bare ZSA number (e.g. 9001)
  const mZsa = raw.match(/^(9\d{3})$/);
  if (mZsa) {
    return { seq: Number(mZsa[1]), isZsa: true, gradYY: "", legacy: true };
  }
  return null;
}

function saComputeNextId(students, opts) {
  const academicYear = (opts && opts.academicYear) || (typeof P === "function" ? P().academicYear : "2026-27");
  const isZsa = Boolean(opts && (opts.isZsa || opts.grade === "ZSA"));
  const effectiveGrade = isZsa ? (opts.academicGrade || "G10") : (opts.grade || "G1");
  const gradYear = (opts && Number(opts.gradYear)) || saGradYearForGrade(effectiveGrade, academicYear) || (saAcademicEndYear(academicYear) + 2);
  const yy = String(gradYear).slice(-2).padStart(2, "0");

  let maxRegular = 0;
  let maxZsa = 9000;
  const existing = new Set();

  for (const row of students || []) {
    const id = String((row && row.f ? row.f.Title : row && row.Title) || "").trim().toUpperCase();
    if (!id) continue;
    existing.add(id);
    const parsed = saParseSequence(id);
    if (!parsed) continue;
    if (parsed.isZsa) {
      if (parsed.seq >= 9000 && parsed.seq <= 9999 && parsed.seq > maxZsa) maxZsa = parsed.seq;
    } else if (parsed.seq > 0 && parsed.seq < 9000 && parsed.seq > maxRegular) {
      maxRegular = parsed.seq;
    }
  }

  let nextSeq = isZsa ? maxZsa + 1 : maxRegular + 1;
  let candidate = `WZFS${yy}${String(nextSeq).padStart(4, "0")}`;
  while (existing.has(candidate) && nextSeq < 9999) {
    nextSeq++;
    candidate = `WZFS${yy}${String(nextSeq).padStart(4, "0")}`;
  }

  return {
    id: candidate,
    gradYear,
    yy,
    seq: nextSeq,
    seqPadded: String(nextSeq).padStart(4, "0"),
    isZsa,
    maxSeen: isZsa ? maxZsa : maxRegular,
  };
}

// ── Grade promotion mapping ─────────────────────────────────────
function saNextGradeDefault(grade) {
  const g = String(grade || "").trim();
  const map = {
    G1: "G2", G2: "G3", G3: "G4", G4: "G5", G5: "G6",
    G6: "G7", G7: "G8", G8: "G9-1",
    "G9-1": "G10", "G9-2": "G10",
    G10: "G11", G11: "G12",
    G12: "__GRADUATED__",
    ZSA: "ZSA",
  };
  return map[g] || g;
}

// ── Formatting helpers ──────────────────────────────────────────
function saCurrentTermJoined() {
  const p = P();
  const yr = String(p.academicYear || "").slice(0, 4);
  return `${p.semester || "Fall"} ${yr}`.trim();
}

function saIsZsaStudent(f) {
  if (!f) return false;
  if (f.Grade === "ZSA" || /zsa/i.test(f.Department || "")) return true;
  const parsed = saParseSequence(f.Title);
  return Boolean(parsed && parsed.isZsa);
}

function saFormatDobMmDdYyyy(raw) {
  const s = String(raw || "").trim();
  if (!s) return "";
  // ISO YYYY-MM-DD or YYYY-MM-DDTHH:mm...
  const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) return `${iso[2].padStart(2, "0")}/${iso[3].padStart(2, "0")}/${iso[1]}`;
  // Already MM/DD/YYYY
  const us = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (us) return `${us[1].padStart(2, "0")}/${us[2].padStart(2, "0")}/${us[3]}`;
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return `${String(d.getMonth() + 1).padStart(2, "0")}/${String(d.getDate()).padStart(2, "0")}/${d.getFullYear()}`;
  }
  return s;
}

function saFormatDateNice(d = new Date()) {
  const months = ["Jan.", "Feb.", "Mar.", "Apr.", "May", "Jun.", "Jul.", "Aug.", "Sep.", "Oct.", "Nov.", "Dec."];
  return `${months[d.getMonth()]} ${d.getDate()}, ${d.getFullYear()}`;
}

function saFormatStamp(iso) {
  if (!iso) return "—";
  const d = new Date(iso);
  if (isNaN(d.getTime())) return String(iso);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")} ${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;
}

function saVerCode(d = new Date()) {
  return `Ver. ${String(d.getFullYear()).slice(-2)}${String(d.getMonth() + 1).padStart(2, "0")}${String(d.getDate()).padStart(2, "0")}`;
}

function saMatchesHighlight(joined, termFilter) {
  const t = lc(termFilter).trim();
  const j = lc(joined).trim();
  if (!t || !j) return false;
  if (j.includes(t)) return true;
  // Also match "2026 Fall" vs "Fall 2026"
  const parts = t.split(/\s+/).filter(Boolean);
  return parts.length >= 2 && parts.every((w) => j.includes(w));
}

function saSortedStudents(list) {
  const order = new Map((P().grades || []).map((g, i) => [g, i]));
  return [...list].sort((a, b) => {
    const ga = order.has(a.f.Grade) ? order.get(a.f.Grade) : 99;
    const gb = order.has(b.f.Grade) ? order.get(b.f.Grade) : 99;
    if (ga !== gb) return ga - gb;
    const na = String(a.f.CalledName || a.f.FullName || "").toLowerCase();
    const nb = String(b.f.CalledName || b.f.FullName || "").toLowerCase();
    return na.localeCompare(nb);
  });
}

// ── Photo normalization & SharePoint upload ─────────────────────
async function saNormalizePhotoToJpeg(file) {
  // Resize huge camera uploads cleanly to max 600px JPEG (90%) so SharePoint stays fast & filenames are always {StudentID}.jpg
  try {
    if (file.type === "image/jpeg" && file.size <= 900 * 1024) return file;
    const bitmapUrl = URL.createObjectURL(file);
    try {
      const img = await new Promise((resolve, reject) => {
        const el = new Image();
        el.onload = () => resolve(el);
        el.onerror = reject;
        el.src = bitmapUrl;
      });
      const maxDim = 640;
      const scale = Math.min(1, maxDim / Math.max(img.width || 1, img.height || 1));
      const w = Math.max(1, Math.round(img.width * scale));
      const h = Math.max(1, Math.round(img.height * scale));
      const canvas = document.createElement("canvas");
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(img, 0, 0, w, h);
      const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/jpeg", 0.9));
      return blob || file;
    } finally {
      URL.revokeObjectURL(bitmapUrl);
    }
  } catch (_) {
    return file;
  }
}

async function saGetPhotoDriveId() {
  if (SA.photoDriveId) return SA.photoDriveId;
  const list = S.lists[L.photos];
  if (!list) throw new Error("Student Photos library was not found in SharePoint.");
  const drive = await graph("GET", `/sites/${S.siteId}/lists/${list.id}/drive?$select=id`);
  SA.photoDriveId = drive.id;
  return drive.id;
}

async function saUploadSinglePhoto(studentId, file) {
  if (S.viewAs) throw new Error("Preview only: switch back to yourself before uploading photos.");
  const sid = String(studentId || "").trim();
  if (!sid) throw new Error("Student ID is required before uploading a photo.");
  const driveId = await saGetPhotoDriveId();
  const payload = await saNormalizePhotoToJpeg(file);
  const fileName = `${sid}.jpg`;
  const r = await fetch(`${GRAPH}/drives/${driveId}/root:/${encodeURIComponent(fileName)}:/content`, {
    method: "PUT",
    headers: { Authorization: "Bearer " + await token(), "Content-Type": "image/jpeg" },
    body: payload,
  });
  if (!r.ok) {
    let m = r.statusText;
    try { m = (await r.json()).error.message || m; } catch (_) {}
    throw new Error(`Photo upload failed (${r.status}): ${m}. Ask ICT to run Setup → step 4 if access was denied.`);
  }
  // Immediately show uploaded photo in UI without waiting for SharePoint thumbnail indexing
  const localPreview = URL.createObjectURL(payload);
  S.photos[sid] = localPreview;
  // Refresh SharePoint thumbnail URL in the background after 2s
  setTimeout(async () => {
    try {
      const item = await graph("GET", `/drives/${driveId}/root:/${encodeURIComponent(fileName)}:?$select=id&$expand=thumbnails($select=medium)`);
      const t = item && item.thumbnails && item.thumbnails[0] && item.thumbnails[0].medium;
      if (t && t.url) {
        S.photos[sid] = t.url;
        URL.revokeObjectURL(localPreview);
      }
    } catch (_) { /* local preview remains valid for this session */ }
  }, 2200);
  return fileName;
}

// ── Live SharePoint refresh, schema check & audit log ───────────
async function saRefreshStudents() {
  S.students = await readList(L.students);
  SA.recentRows = null;
}

async function saCheckExtraColumns(main) {
  if (SA.colsChecked) return;
  const list = S.lists && S.lists[L.students];
  if (!list) return;
  try {
    const res = await graph("GET", `/sites/${S.siteId}/lists/${list.id}/columns?$select=name`);
    const names = new Set((res.value || []).map((c) => c.name));
    SA.hasKoreanCol = names.has("KoreanName");
    SA.hasTransportCol = names.has("Transport");
    SA.colsChecked = true;
    if ((!SA.hasKoreanCol || !SA.hasTransportCol) && S.tab === "students" && main) {
      saRenderColBanner(main);
    }
  } catch (_) {
    // Keep defaults if metadata read fails
  }
}

async function saProvisionExtraColumns(main) {
  if (S.viewAs) throw new Error("Preview only: switch back to yourself first.");
  const list = S.lists && S.lists[L.students];
  if (!list) throw new Error("Students list not found.");
  const missing = [];
  if (!SA.hasKoreanCol) missing.push({ name: "KoreanName", text: {} });
  if (!SA.hasTransportCol) missing.push({ name: "Transport", text: {} });
  for (const colDef of missing) {
    await graph("POST", `/sites/${S.siteId}/lists/${list.id}/columns`, colDef);
  }
  SA.hasKoreanCol = true;
  SA.hasTransportCol = true;
  SA.colsChecked = true;
  flash("ok", "Added KoreanName and Transport columns to SharePoint Students list.");
  if (main) viewStudentAdmin(main);
}

function saRenderColBanner(main) {
  const slot = $("#saColNotice", main);
  if (!slot) return;
  if (SA.hasKoreanCol && SA.hasTransportCol) { slot.innerHTML = ""; return; }
  const missing = [!SA.hasKoreanCol && "KoreanName", !SA.hasTransportCol && "Transport"].filter(Boolean).join(" and ");
  slot.innerHTML = notice("warn", `
    <div class="row" style="justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap">
      <span><b>One-time SharePoint column update:</b> Add <code>${esc(missing)}</code> to the Students list so Korean names and Transport/Boarding can be saved. (All other fields &amp; Status changes already work.)</span>
      ${isAdmin()
        ? `<button type="button" class="btn small primary" id="saAddColsBtn">Add columns now</button>`
        : `<span class="muted" style="font-size:12.5px">Ask ICT to click Setup → step 1 once.</span>`}
    </div>
  `);
  const btn = $("#saAddColsBtn", slot);
  if (btn) {
    btn.onclick = async () => {
      btn.disabled = true;
      btn.textContent = "Adding…";
      try {
        await saProvisionExtraColumns(main);
      } catch (e) {
        flash("error", e.message || "Could not add columns.");
        btn.disabled = false;
        btn.textContent = "Add columns now";
      }
    };
  }
}

function saTransportOptions() {
  const seen = new Set(SA_TRANSPORT_PRESETS.map(lc));
  const out = [...SA_TRANSPORT_PRESETS];
  for (const s of S.students || []) {
    const v = String((s.f && s.f.Transport) || "").trim();
    if (v && !seen.has(lc(v))) {
      seen.add(lc(v));
      out.push(v);
    }
  }
  return out;
}

function saTransportDatalistHtml() {
  return `<datalist id="saTransportList">${saTransportOptions().map((v) => `<option value="${esc(v)}"></option>`).join("")}</datalist>`;
}

// ── Pending Approval Requests (Reporting Settings -> studentRequests) ──
async function saLoadRequests() {
  try {
    const items = await readList(L.settings);
    const row = items.find((x) => x.f.Title === SA_REQUESTS_TITLE);
    let arr = [];
    if (row && row.f.Json) {
      const parsed = JSON.parse(row.f.Json);
      if (Array.isArray(parsed)) arr = parsed;
    }
    SA.requests = arr;
    SA.requestsLoaded = true;
    return arr;
  } catch (_) {
    SA.requestsLoaded = true;
    return SA.requests || [];
  }
}

async function saMutateRequests(mutator) {
  if (S.viewAs) throw new Error("Preview only: switch back to yourself first.");
  const items = await readList(L.settings);
  const row = items.find((x) => x.f.Title === SA_REQUESTS_TITLE);
  let arr = [];
  if (row && row.f.Json) {
    try {
      const parsed = JSON.parse(row.f.Json);
      if (Array.isArray(parsed)) arr = parsed;
    } catch (_) { arr = []; }
  }
  const next = (await mutator(arr)) || arr;
  // Keep all pending requests + latest 30 resolved requests so Settings JSON stays lean
  const pending = next.filter((r) => r.status === "pending");
  const resolved = next
    .filter((r) => r.status !== "pending")
    .sort((a, b) => String(b.resolvedAt || b.requestedAt || "").localeCompare(String(a.resolvedAt || a.requestedAt || "")))
    .slice(0, 30);
  const trimmed = [...pending, ...resolved];
  const Json = JSON.stringify(trimmed);
  if (row) await graph("PATCH", `${itemsUrl(L.settings)}/${row.id}/fields`, { Json });
  else await graph("POST", itemsUrl(L.settings), { fields: { Title: SA_REQUESTS_TITLE, Json } });
  SA.requests = trimmed;
  SA.requestsLoaded = true;
  return trimmed;
}

function saPendingRequests() {
  return (SA.requests || []).filter((r) => r.status === "pending");
}

function saMyRequests() {
  return (SA.requests || []).filter((r) => lc(r.requestedBy) === lc(S.me));
}

async function saSubmitRequest({ type, student, fields, note, addMeta }) {
  const req = {
    id: `req_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    type,
    status: "pending",
    requestedBy: S.me,
    requestedByName: (typeof nameOf === "function" ? nameOf(S.me) : "") || S.meName || S.me,
    requestedAt: new Date().toISOString(),
    studentItemId: student ? student.id : null,
    studentId: student ? String(student.f.Title || "") : String((fields && fields.Title) || ""),
    studentName: student ? String(student.f.FullName || "") : String((fields && fields.FullName) || ""),
    grade: student ? String(student.f.Grade || "") : String((fields && fields.Grade) || ""),
    before: student ? {
      Title: student.f.Title || "",
      FullName: student.f.FullName || "",
      KoreanName: student.f.KoreanName || "",
      CalledName: student.f.CalledName || "",
      CertificateName: student.f.CertificateName || "",
      Grade: student.f.Grade || "",
      Department: student.f.Department || "",
      Transport: student.f.Transport || "",
      DOB: student.f.DOB || "",
      Email: student.f.Email || "",
      Joined: student.f.Joined || "",
      Status: student.f.Status || "Active",
    } : null,
    fields: fields || {},
    addMeta: addMeta || null,
    note: String(note || "").trim(),
  };
  await saMutateRequests((arr) => {
    arr.unshift(req);
    return arr;
  });
  return req;
}

async function saCancelRequest(reqId) {
  await saMutateRequests((arr) => {
    const target = arr.find((r) => r.id === reqId && r.status === "pending");
    if (!target) throw new Error("This request is no longer pending.");
    if (!saIsDirect() && lc(target.requestedBy) !== lc(S.me)) throw new Error("You can only cancel your own request.");
    target.status = "cancelled";
    target.resolvedBy = S.me;
    target.resolvedByName = (typeof nameOf === "function" ? nameOf(S.me) : "") || S.meName || S.me;
    target.resolvedAt = new Date().toISOString();
    return arr;
  });
}

async function saDeclineRequest(reqId, reason) {
  if (!saIsDirect()) throw new Error("Only Administration can decline requests.");
  await saMutateRequests((arr) => {
    const target = arr.find((r) => r.id === reqId && r.status === "pending");
    if (!target) throw new Error("This request is no longer pending.");
    target.status = "declined";
    target.resolvedBy = S.me;
    target.resolvedByName = (typeof nameOf === "function" ? nameOf(S.me) : "") || S.meName || S.me;
    target.resolvedAt = new Date().toISOString();
    target.declineReason = String(reason || "").trim();
    return arr;
  });
}

async function saApproveRequest(reqId) {
  if (!saIsDirect()) throw new Error("Only Administration can approve requests.");
  await saLoadRequests();
  const req = (SA.requests || []).find((r) => r.id === reqId && r.status === "pending");
  if (!req) throw new Error("This request was already processed.");

  let assignedId = req.studentId || "";
  if (req.type === "add") {
    const live = await readList(L.students);
    S.students = live;
    const isZsa = Boolean((req.addMeta && req.addMeta.isZsa) || req.fields.Grade === "ZSA");
    const freshNext = saComputeNextId(live, {
      isZsa,
      grade: isZsa ? "ZSA" : (req.fields.Grade || "G1"),
      academicGrade: (req.addMeta && req.addMeta.academicGrade) || "G10",
      academicYear: P().academicYear,
    });
    assignedId = freshNext.id;
    const payload = { ...req.fields, Title: assignedId, Status: "Active" };
    if (!SA.hasKoreanCol) delete payload.KoreanName;
    if (!SA.hasTransportCol) delete payload.Transport;
    await graph("POST", itemsUrl(L.students), { fields: payload });
  } else {
    const live = await readList(L.students);
    S.students = live;
    const target = live.find((s) => s.id === req.studentItemId) || live.find((s) => lc(s.f.Title) === lc(req.studentId));
    if (!target) throw new Error(`Bobae ${req.studentId || req.studentName} was not found in SharePoint.`);
    const payload = { ...req.fields };
    if (!SA.hasKoreanCol) delete payload.KoreanName;
    if (!SA.hasTransportCol) delete payload.Transport;
    await graph("PATCH", `${itemsUrl(L.students)}/${target.id}/fields`, payload);
    assignedId = payload.Title || target.f.Title;
  }

  await saRefreshStudents();
  await saMutateRequests((arr) => {
    const t = arr.find((r) => r.id === reqId);
    if (t) {
      t.status = "approved";
      t.assignedId = assignedId;
      t.resolvedBy = S.me;
      t.resolvedByName = (typeof nameOf === "function" ? nameOf(S.me) : "") || S.meName || S.me;
      t.resolvedAt = new Date().toISOString();
    }
    return arr;
  });
  return { req, assignedId };
}

function saDiffRows(req) {
  const labels = {
    Title: "Student ID", FullName: "Full name", KoreanName: "Korean name", CalledName: "Called name",
    CertificateName: "Certificate name", Grade: "Grade", Department: "Department", Transport: "Transport",
    DOB: "Date of birth", Email: "Email", Joined: "Joined", Status: "Status",
  };
  const before = req.before || {};
  const after = req.fields || {};
  const out = [];
  for (const k of Object.keys(after)) {
    const oldVal = String(before[k] || "").trim();
    const newVal = String(after[k] || "").trim();
    if (req.type === "add") {
      if (newVal) out.push({ label: labels[k] || k, oldVal: "", newVal });
    } else if (oldVal !== newVal) {
      out.push({ label: labels[k] || k, oldVal: oldVal || "—", newVal: newVal || "—" });
    }
  }
  return out;
}

// ── Smart Korean Name & Transport Excel Importer ────────────────
function saNormKey(s) {
  return String(s || "").toLowerCase().replace(/\([^)]*\)/g, "").replace(/[^a-z0-9\uac00-\ud7a3]/g, "");
}

function saNormDobIso(v) {
  const s = String(v || "").trim();
  if (!s) return "";
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
  if (m) {
    const yr = m[3].length === 2 ? `20${m[3]}` : m[3];
    return `${yr}-${m[1].padStart(2, "0")}-${m[2].padStart(2, "0")}`;
  }
  return "";
}

function saMatchRowToStudent(row, students) {
  const sid = String(row.sid || "").trim();
  if (sid) {
    const byId = students.find((s) => lc(s.f.Title) === lc(sid));
    if (byId) return byId;
  }
  const gNorm = lc(row.grade).replace(/\s+/g, "");
  const inGrade = gNorm ? students.filter((s) => lc(s.f.Grade).replace(/\s+/g, "") === gNorm) : students;
  const pool = inGrade.length ? inGrade : students;

  const fullK = saNormKey(row.fullName);
  const calledK = saNormKey(row.calledName);
  const dobIso = saNormDobIso(row.dob);

  if (fullK) {
    const exactFull = pool.filter((s) => saNormKey(s.f.FullName) === fullK);
    if (exactFull.length === 1) return exactFull[0];
    if (exactFull.length > 1 && calledK) {
      const narrowed = exactFull.find((s) => saNormKey(s.f.CalledName) === calledK);
      if (narrowed) return narrowed;
    }
  }
  if (calledK) {
    const exactCalled = pool.filter((s) => saNormKey(s.f.CalledName) === calledK);
    if (exactCalled.length === 1) return exactCalled[0];
    if (exactCalled.length > 1 && fullK) {
      const surname = String(row.fullName || "").trim().split(/\s+/).slice(-1)[0] || "";
      const snKey = saNormKey(surname);
      const bySn = exactCalled.filter((s) => snKey && saNormKey(s.f.FullName).includes(snKey));
      if (bySn.length === 1) return bySn[0];
    }
  }
  if (dobIso) {
    const byDob = pool.filter((s) => saNormDobIso(s.f.DOB) === dobIso);
    if (byDob.length === 1) return byDob[0];
  }
  if (fullK && calledK) {
    const surname = String(row.fullName || "").trim().split(/\s+/).slice(-1)[0] || "";
    const snKey = saNormKey(surname);
    const fuzzy = pool.filter((s) => snKey && saNormKey(s.f.FullName).includes(snKey) && saNormKey(s.f.CalledName) === calledK);
    if (fuzzy.length === 1) return fuzzy[0];
  }
  return null;
}

async function saPreviewKoreanTransportFile(file) {
  await loadXlsx();
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const sheetName = wb.SheetNames.find((n) => /korean|transport|student/i.test(n)) || wb.SheetNames[0];
  const raw = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: "" });
  const pick = (r, ...keys) => {
    for (const k of keys) {
      const found = Object.keys(r).find((rk) => lc(rk).replace(/[\s_-]+/g, "") === lc(k).replace(/[\s_-]+/g, ""));
      if (found && String(r[found] ?? "").trim() !== "") return String(r[found]).trim();
    }
    return "";
  };

  const updates = [];
  const unmatched = [];
  let matchedCount = 0;
  let unchangedCount = 0;
  let koreanCount = 0;
  let transportCount = 0;
  let dobCount = 0;

  for (const r of raw) {
    const entry = {
      sid: pick(r, "Student_ID", "StudentID", "ID"),
      grade: pick(r, "Grade"),
      fullName: pick(r, "Full_Name", "FullName", "Name"),
      calledName: pick(r, "Called_Name", "CalledName", "Nickname"),
      koreanName: pick(r, "Korean_Name", "KoreanName", "Korean"),
      transport: pick(r, "Transport", "Transportation", "Boarding"),
      dob: pick(r, "DOB", "Date_of_Birth", "Date of birth", "BOD"),
    };
    if (!entry.sid && !entry.fullName && !entry.calledName) continue;
    const st = saMatchRowToStudent(entry, S.students || []);
    if (!st) {
      unmatched.push(entry);
      continue;
    }
    matchedCount++;
    const patch = {};
    if (entry.koreanName && entry.koreanName !== String(st.f.KoreanName || "").trim()) {
      patch.KoreanName = entry.koreanName;
      koreanCount++;
    }
    if (entry.transport && entry.transport !== String(st.f.Transport || "").trim()) {
      patch.Transport = entry.transport;
      transportCount++;
    }
    if (entry.dob && !String(st.f.DOB || "").trim()) {
      patch.DOB = entry.dob;
      dobCount++;
    }
    if (Object.keys(patch).length) {
      updates.push({ student: st, patch });
    } else {
      unchangedCount++;
    }
  }

  return {
    fileName: file.name,
    totalRows: matchedCount + unmatched.length,
    matchedCount,
    unchangedCount,
    koreanCount,
    transportCount,
    dobCount,
    updates,
    unmatched,
  };
}

async function saApplyKoreanTransportImport(preview, main) {
  if (!saIsDirect()) throw new Error("Only Administration can apply bulk imports.");
  if (!preview || !preview.updates.length) return { sent: 0, failed: 0 };
  if ((!SA.hasKoreanCol || !SA.hasTransportCol) && isAdmin()) {
    await saProvisionExtraColumns(null);
  }
  const reqs = preview.updates.map(({ student, patch }) => {
    const clean = { ...patch };
    if (!SA.hasKoreanCol) delete clean.KoreanName;
    if (!SA.hasTransportCol) delete clean.Transport;
    return {
      method: "PATCH",
      url: `${itemsUrl(L.students)}/${student.id}/fields`,
      body: clean,
    };
  }).filter((r) => Object.keys(r.body).length > 0);
  if (!reqs.length) throw new Error("KoreanName / Transport columns must be added in SharePoint first (click Add columns now).");
  const res = await batch(reqs);
  const failed = batchFailures(res);
  await saRefreshStudents();
  return { sent: reqs.length - failed.length, failed: failed.length };
}

async function saLoadRecentChanges() {
  const l = S.lists[L.students];
  if (!l) return [];
  const raw = await graphAll(`/sites/${S.siteId}/lists/${l.id}/items?$select=id,lastModifiedDateTime,lastModifiedBy&$expand=fields($select=Title,FullName,CalledName,Grade,Status)&$top=500`);
  const sorted = raw
    .map((it) => ({
      id: it.id,
      modified: it.lastModifiedDateTime || "",
      by: (it.lastModifiedBy && it.lastModifiedBy.user && (it.lastModifiedBy.user.displayName || it.lastModifiedBy.user.email)) || "SharePoint",
      f: it.fields || {},
    }))
    .sort((a, b) => String(b.modified).localeCompare(String(a.modified)));
  SA.recentRows = sorted.slice(0, 35);
  return SA.recentRows;
}

function saEnsureStyles() {
  if (typeof document === "undefined" || document.getElementById("saRuntimeStyles")) return;
  const st = document.createElement("style");
  st.id = "saRuntimeStyles";
  st.textContent = `
    .sa-wrap { display: flex; flex-direction: column; gap: 14px; }
    .sa-head { display: flex; justify-content: space-between; align-items: flex-end; gap: 12px; flex-wrap: wrap; }
    .sa-subtabs { display: flex; gap: 6px; flex-wrap: wrap; border-bottom: 1px solid var(--border); padding-bottom: 10px; }
    .sa-subtab { border: 1px solid var(--border); background: var(--surface); color: var(--text); border-radius: 7px; padding: 7px 14px; font: inherit; font-size: 13.5px; font-weight: 500; cursor: pointer; }
    .sa-subtab:hover { border-color: var(--accent); background: var(--surface-2); }
    .sa-subtab.active { background: var(--accent); color: var(--accent-ink); border-color: var(--accent); font-weight: 600; }
    .sa-kpis { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px; margin-bottom: 14px; }
    .sa-kpi { text-align: left; border: 1px solid var(--border); background: var(--surface); color: var(--text); border-radius: 10px; padding: 12px 14px; cursor: pointer; display: flex; flex-direction: column; gap: 3px; font: inherit; }
    .sa-kpi:hover { border-color: var(--accent); }
    .sa-kpi.active { border-color: var(--accent); background: var(--accent-soft); }
    .sa-kpi-num { font-size: 24px; font-weight: 700; font-variant-numeric: tabular-nums; line-height: 1.1; }
    .sa-kpi-num.warn-txt { color: var(--warn); }
    .sa-kpi-lbl { font-size: 12.5px; color: var(--muted); }
    .sa-toolbar { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
    .sa-toolbar input[type="search"] { width: auto; flex: 1 1 220px; min-width: 200px; }
    .sa-toolbar select { width: auto; flex: 0 0 auto; min-width: 128px; }
    .sa-inline-ctl select, .sa-inline-ctl input:not([type="checkbox"]) { width: auto; }
    .sa-table { width: 100%; border-collapse: collapse; font-size: 13.5px; }
    .sa-table th, .sa-table td { padding: 9px 12px; border-bottom: 1px solid var(--border); text-align: left; vertical-align: middle; }
    .sa-table th { font-size: 12px; color: var(--muted); font-weight: 600; background: var(--surface-2); }
    .sa-table.sa-compact th, .sa-table.sa-compact td { padding: 6px 10px; font-size: 13px; }
    .sa-row-active { background: var(--accent-soft); }
    .sa-row-muted { opacity: 0.7; }
    .sa-id { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 12.5px; background: var(--surface-2); padding: 2px 6px; border-radius: 5px; }
    .sa-editor { border-color: var(--accent); }
    .sa-edit-grid { display: grid; grid-template-columns: 160px minmax(0, 1fr); gap: 20px; align-items: start; }
    .sa-photo-col { display: flex; flex-direction: column; align-items: center; }
    .sa-photo-box { width: 136px; height: 170px; border-radius: 10px; border: 1px solid var(--border); overflow: hidden; background: var(--surface-2); display: flex; align-items: center; justify-content: center; }
    .sa-photo-box img { width: 100%; height: 100%; object-fit: cover; display: block; }
    .sa-photo-empty { font-size: 46px; font-weight: 700; color: var(--muted); }
    .sa-photo-thumb-sm { width: 64px; height: 80px; border-radius: 8px; border: 1px solid var(--border); background: var(--surface-2); overflow: hidden; display: flex; align-items: center; justify-content: center; font-size: 11px; flex-shrink: 0; }
    .sa-photo-thumb-sm img { width: 100%; height: 100%; object-fit: cover; display: block; }
    .sa-form-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px; }
    .sa-field { display: flex; flex-direction: column; gap: 4px; font-size: 13px; }
    .sa-field > span { font-weight: 600; color: var(--text); }
    .sa-readonly { opacity: 0.8; background: var(--surface-2) !important; cursor: not-allowed; }
    .sa-form-actions { grid-column: 1 / -1; display: flex; flex-wrap: wrap; align-items: center; gap: 10px; padding-top: 6px; border-top: 1px solid var(--border); margin-top: 4px; }
    .sa-id-preview { padding: 10px 14px; border-radius: 10px; border: 1px solid var(--border); background: var(--surface-2); text-align: right; min-width: 220px; }
    .sa-id-big { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 20px; font-weight: 700; color: var(--accent); letter-spacing: 0.03em; margin: 2px 0; }
    .sa-promo-stats { display: flex; flex-wrap: wrap; gap: 12px; }
    .sa-promo-stat { padding: 9px 14px; border-radius: 8px; background: var(--surface-2); border: 1px solid var(--border); display: flex; align-items: baseline; gap: 8px; }
    .sa-promo-stat b { font-size: 19px; font-variant-numeric: tabular-nums; }
    .sa-promo-stat span { font-size: 12.5px; color: var(--muted); }
    .sa-legend-dot { display: inline-block; width: 14px; height: 14px; border-radius: 3px; background: #92d050; border: 1px solid #6ba232; }
    .sa-master-sheet { background: #ffffff; color: #111111; border: 1px solid var(--border); border-radius: 10px; padding: 14px; }
    .sa-master-banner { background: #fff9c4; border: 1.5px solid #222; border-bottom: 0; text-align: center; font-size: 16px; font-weight: 700; padding: 7px 10px; color: #111; }
    .sa-master-tbl { width: 100%; border-collapse: collapse; font-size: 10.5px; color: #111; background: #fff; table-layout: fixed; }
    .sa-master-tbl th, .sa-master-tbl td { border: 1px solid #333; padding: 3px 3px; text-align: center; vertical-align: middle; line-height: 1.2; word-wrap: break-word; }
    .sa-m-ver { width: 52px; font-size: 9.5px; background: #f8f9fa; }
    .sa-m-div { background: #f3f4f6; font-weight: 700; font-size: 11.5px; }
    .sa-m-grade { background: #f9fafb; font-weight: 700; font-size: 10.5px; }
    .sa-m-counts th { background: #ffffff; font-weight: 600; font-size: 10.5px; }
    .sa-m-num { font-weight: 700; background: #fafafa; font-size: 10px; }
    .sa-m-cell { height: 28px; }
    .sa-m-cell.sa-m-new { background: #a8e063; }
    .sa-m-name { font-weight: 600; font-size: 10px; }
    .sa-m-called { font-size: 9.5px; color: #333; }
    .sa-pic-book { display: flex; flex-direction: column; gap: 18px; align-items: center; }
    .sa-pic-page { width: 210mm; max-width: 100%; background: #ffffff; color: #111111; border: 1px solid var(--border); border-radius: 8px; padding: 12mm 11mm 10mm; box-sizing: border-box; box-shadow: 0 4px 18px rgba(0, 0, 0, 0.14); }
    .sa-pic-top { display: flex; justify-content: space-between; font-size: 11px; line-height: 1.35; margin-bottom: 8px; }
    .sa-pic-heading { text-align: center; margin: 4px 0 8px; }
    .sa-pic-heading h2 { margin: 0; font-size: 20px; font-weight: 600; color: #111; }
    .sa-pic-co { font-size: 13px; color: #222; margin-top: 2px; }
    .sa-pic-meta { display: flex; justify-content: space-between; font-size: 12px; margin-bottom: 5px; }
    .sa-pic-grid { display: grid; grid-template-columns: repeat(6, minmax(0, 1fr)); border-top: 1px solid #222; border-left: 1px solid #222; }
    .sa-pic-cell { border-right: 1px solid #222; border-bottom: 1px solid #222; display: flex; flex-direction: column; min-height: 148px; }
    .sa-pic-imgwrap { height: 102px; border-bottom: 1px solid #222; background: #f3f4f6; display: flex; align-items: center; justify-content: center; overflow: hidden; }
    .sa-pic-imgwrap img { width: 100%; height: 100%; object-fit: cover; display: block; }
    .sa-pic-placeholder { font-size: 28px; font-weight: 700; color: #888; }
    .sa-pic-info { padding: 4px 3px; text-align: center; font-size: 9px; line-height: 1.25; }
    .sa-pic-called { font-weight: 700; font-size: 10px; }
    .sa-pic-full { font-weight: 600; font-size: 8.5px; letter-spacing: 0.01em; }
    .sa-pic-dob { font-size: 8.5px; color: #333; }
    .sa-pic-trans { font-size: 8.5px; font-weight: 600; color: #111; }
    .sa-pic-sid { font-size: 7.5px; color: #555; font-family: ui-monospace, SFMono-Regular, Menlo, monospace; }
    .sa-pic-end { align-items: center; justify-content: center; font-size: 12px; font-weight: 600; color: #333; text-align: center; }
    .sa-pic-foot { text-align: right; font-size: 10px; color: #555; margin-top: 8px; }
    .sa-btn-danger { border-color: var(--bad) !important; color: var(--bad) !important; }
    .sa-btn-danger-solid { background: var(--bad) !important; border-color: var(--bad) !important; color: #fff !important; }
    @media (max-width: 820px) { .sa-kpis { grid-template-columns: repeat(2, minmax(0, 1fr)); } .sa-edit-grid, .sa-form-grid { grid-template-columns: 1fr; } }
    @media print {
      body.sa-printing-master, body.sa-printing-pics { background: #fff !important; color: #111 !important; }
      body.sa-printing-master main, body.sa-printing-pics main { max-width: none !important; padding: 0 !important; margin: 0 !important; }
      body.sa-printing-master .sa-master-sheet { border: 0; border-radius: 0; padding: 0; }
      body.sa-printing-master .sa-master-tbl { font-size: 8.5px; }
      body.sa-printing-master .sa-m-cell { height: auto; padding: 2px; }
      body.sa-printing-master .sa-m-cell.sa-m-new { background: #a8e063 !important; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
      body.sa-printing-master .sa-master-banner { background: #fff9c4 !important; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
      body.sa-printing-pics .sa-pic-book { gap: 0; }
      body.sa-printing-pics .sa-pic-page { width: 100%; border: 0; border-radius: 0; box-shadow: none; padding: 6mm 6mm 4mm; break-after: page; page-break-after: always; }
      body.sa-printing-pics .sa-pic-page:last-child { break-after: auto; page-break-after: auto; }
    }
  `;
  document.head.appendChild(st);
}

// ── Main entry point called by app.js ───────────────────────────
function viewStudentAdmin(main) {
  if (!canStudentAdmin()) {
    main.innerHTML = `<p class="muted">Not available.</p>`;
    return;
  }
  saEnsureStyles();
  if (SA.masterHighlight === null) SA.masterHighlight = saCurrentTermJoined();

  const direct = saIsDirect();
  if (!direct && SA.subTab === "promote") SA.subTab = "directory";

  const pendingAll = saPendingRequests();
  const myPending = saMyRequests().filter((r) => r.status === "pending");
  const myAll = saMyRequests();

  const tabs = [
    ["directory", "Directory & Photos"],
    ["add", "+ Add Bobae"],
    ["master", "Administrator Master List"],
    ["pictures", "Picture List"],
  ];
  if (direct) {
    tabs.push(["promote", "Promote Grades"]);
    tabs.push(["approvals", pendingAll.length ? `Pending Approvals (${pendingAll.length})` : "Approvals"]);
  } else if (myAll.length) {
    tabs.push(["approvals", myPending.length ? `Pending (${myPending.length})` : "Submissions"]);
  }

  main.innerHTML = `
    <div class="sa-wrap">
      ${saTransportDatalistHtml()}
      <div class="sa-head no-print">
        <div>
          <h1 style="margin:0 0 4px">Bobae Administration</h1>
          <p class="muted" style="margin:0">
            Live SharePoint student roster, Student IDs, Administrator Master List, and Picture List.
            <span class="badge info" style="margin-left:6px">${esc(termLabel())}</span>
          </p>
        </div>
        <div class="row" style="gap:8px">
          <button class="btn small" id="saRefreshBtn">Refresh from SharePoint</button>
        </div>
      </div>

      <div id="saColNotice" class="no-print"></div>
      <div id="saReqNotice" class="no-print"></div>
      <div id="flash" class="no-print"></div>

      <div class="sa-subtabs no-print" role="tablist">
        ${tabs.map(([k, label]) => `<button type="button" class="sa-subtab ${SA.subTab === k ? "active" : ""}" data-sa-tab="${k}">${esc(label)}</button>`).join("")}
      </div>

      <div id="saBody"></div>
    </div>
  `;

  if (direct) {
    saRenderColBanner(main);
    if (!SA.colsChecked) saCheckExtraColumns(main);
  }

  if (direct && pendingAll.length && SA.subTab !== "approvals") {
    const reqSlot = $("#saReqNotice", main);
    if (reqSlot) {
      reqSlot.innerHTML = notice("info", `
        <div class="row" style="justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap">
          <span><b>${pendingAll.length} pending bobae ${pendingAll.length === 1 ? "request" : "requests"}</b> waiting for Administration confirmation.</span>
          <button type="button" class="btn small primary" id="saJumpApprovals">Review now</button>
        </div>
      `);
      const jb = $("#saJumpApprovals", reqSlot);
      if (jb) jb.onclick = () => { SA.subTab = "approvals"; viewStudentAdmin(main); };
    }
  }

  if (!SA.requestsLoaded) {
    saLoadRequests().then(() => {
      if (S.tab === "students" && main.isConnected) viewStudentAdmin(main);
    });
  }

  $$("[data-sa-tab]", main).forEach((b) => {
    b.onclick = () => {
      SA.subTab = b.dataset.saTab;
      viewStudentAdmin(main);
    };
  });

  $("#saRefreshBtn", main).onclick = async () => {
    const btn = $("#saRefreshBtn", main);
    btn.disabled = true;
    btn.textContent = "Refreshing…";
    try {
      await Promise.all([saRefreshStudents(), loadPhotos(), saLoadRequests()]);
      flash("ok", `Loaded ${S.students.length} bobaes and ${Object.keys(S.photos).length} photos from SharePoint.`);
      viewStudentAdmin(main);
    } catch (e) {
      flash("error", e.message || "Could not refresh from SharePoint.");
      btn.disabled = false;
      btn.textContent = "Refresh from SharePoint";
    }
  };

  const body = $("#saBody", main);
  if (SA.subTab === "directory") saRenderDirectory(body, main);
  else if (SA.subTab === "add") saRenderAddForm(body, main);
  else if (SA.subTab === "master") saRenderMasterList(body, main);
  else if (SA.subTab === "pictures") saRenderPictureList(body, main);
  else if (SA.subTab === "promote" && direct) saRenderPromote(body, main);
  else if (SA.subTab === "approvals") saRenderApprovals(body, main);
}

// ════════════════════════════════════════════════════════════════
// 1. DIRECTORY & SINGLE PHOTO EDITOR
// ════════════════════════════════════════════════════════════════
function saRenderDirectory(body, rootMain) {
  const all = S.students || [];
  const active = all.filter((s) => s.f.Status !== "Withdrawn");
  const withdrawn = all.filter((s) => s.f.Status === "Withdrawn");
  const missingPhotos = active.filter((s) => !S.photos[s.f.Title]);
  const zsaActive = active.filter((s) => saIsZsaStudent(s.f));

  const q = lc(SA.q).trim();
  const filtered = saSortedStudents(all).filter((s) => {
    const f = s.f;
    if (SA.status === "Active" && f.Status === "Withdrawn") return false;
    if (SA.status === "Withdrawn" && f.Status !== "Withdrawn") return false;
    if (SA.grade !== "ALL" && f.Grade !== SA.grade) return false;
    if (SA.program === "ZSA" && !saIsZsaStudent(f)) return false;
    if (SA.program === "WZFS" && saIsZsaStudent(f)) return false;
    if (SA.transport === "__NONE__" && (f.Transport || "").trim()) return false;
    if (SA.transport !== "ALL" && SA.transport !== "__NONE__" && lc(f.Transport) !== lc(SA.transport)) return false;
    if (SA.missingPhoto && S.photos[f.Title]) return false;
    if (q) {
      const hay = lc(`${f.Title} ${f.FullName} ${f.KoreanName || ""} ${f.CalledName} ${f.CertificateName} ${f.Email} ${f.Grade} ${f.Transport || ""}`);
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  const editing = SA.editId ? all.find((s) => s.id === SA.editId) : null;

  body.innerHTML = `
    <div class="sa-kpis no-print">
      <button type="button" class="sa-kpi ${SA.status === "Active" && !SA.missingPhoto && SA.program === "ALL" ? "active" : ""}" data-kpi="active">
        <span class="sa-kpi-num">${active.length}</span>
        <span class="sa-kpi-lbl">Active bobaes</span>
      </button>
      <button type="button" class="sa-kpi ${SA.missingPhoto ? "active" : ""}" data-kpi="missing">
        <span class="sa-kpi-num ${missingPhotos.length ? "warn-txt" : ""}">${missingPhotos.length}</span>
        <span class="sa-kpi-lbl">Missing photos</span>
      </button>
      <button type="button" class="sa-kpi ${SA.program === "ZSA" ? "active" : ""}" data-kpi="zsa">
        <span class="sa-kpi-num">${zsaActive.length}</span>
        <span class="sa-kpi-lbl">Active ZSA</span>
      </button>
      <button type="button" class="sa-kpi ${SA.status === "Withdrawn" ? "active" : ""}" data-kpi="withdrawn">
        <span class="sa-kpi-num">${withdrawn.length}</span>
        <span class="sa-kpi-lbl">Withdrawn / Graduated</span>
      </button>
    </div>

    ${editing ? saEditorCardHtml(editing) : ""}

    <section class="card no-print" style="margin-bottom:14px">
      <div class="sa-toolbar">
        <input id="saSearch" type="search" value="${esc(SA.q)}" placeholder="Search name, Korean name, called name, ID, or email…" style="min-width:220px;flex:1">
        <select id="saGrade">
          <option value="ALL">All grades</option>
          ${(P().grades || []).map((g) => `<option value="${esc(g)}" ${SA.grade === g ? "selected" : ""}>${esc(g)}</option>`).join("")}
        </select>
        <select id="saStatus">
          <option value="Active" ${SA.status === "Active" ? "selected" : ""}>Active only</option>
          <option value="Withdrawn" ${SA.status === "Withdrawn" ? "selected" : ""}>Withdrawn only</option>
          <option value="ALL" ${SA.status === "ALL" ? "selected" : ""}>All statuses</option>
        </select>
        <select id="saProgram">
          <option value="ALL" ${SA.program === "ALL" ? "selected" : ""}>All programs</option>
          <option value="WZFS" ${SA.program === "WZFS" ? "selected" : ""}>Regular WZFS</option>
          <option value="ZSA" ${SA.program === "ZSA" ? "selected" : ""}>ZSA only</option>
        </select>
        <select id="saTransport">
          <option value="ALL" ${SA.transport === "ALL" ? "selected" : ""}>All transport</option>
          ${saTransportOptions().map((t) => `<option value="${esc(t)}" ${SA.transport === t ? "selected" : ""}>${esc(t)}</option>`).join("")}
          <option value="__NONE__" ${SA.transport === "__NONE__" ? "selected" : ""}>Transport not set</option>
        </select>
        <label class="row" style="gap:6px;font-size:13px;cursor:pointer;white-space:nowrap">
          <input type="checkbox" id="saMissingPhoto" ${SA.missingPhoto ? "checked" : ""}> Missing photo
        </label>
      </div>
      <div class="row" style="justify-content:space-between;margin-top:10px;flex-wrap:wrap;gap:8px">
        <span class="muted" style="font-size:13px">Showing <b>${filtered.length}</b> of ${all.length} records · To withdraw a departing bobae, click <b>Mark left</b> on their row (keeps Student ID &amp; past reports safe).</span>
        <div class="row" style="gap:8px;flex-wrap:wrap">
          <button type="button" class="btn small" id="saToggleRecent">${SA.showRecent ? "Hide recent changes" : "Recent master changes"}</button>
          ${saIsDirect() ? `<button type="button" class="btn small" id="saToggleImport">${SA.showImportPanel ? "Hide Korean & Transport import" : "Korean & Transport (.xlsx)"}</button>` : ""}
          ${saIsDirect() ? `<button type="button" class="btn small" id="saExportM365" title="Download Microsoft 365 Admin Center bulk-add users CSV for the shown bobaes">Export M365 (.csv)</button>` : ""}
          <button type="button" class="btn small" id="saExportRoster">Export Excel (.xlsx)</button>
          <button type="button" class="btn small primary" id="saGoAdd">+ Add Bobae</button>
        </div>
      </div>
      ${saIsDirect() && SA.showImportPanel ? saImportPanelHtml() : ""}
      ${SA.showRecent ? `<div id="saRecentBox" style="margin-top:12px;border-top:1px solid var(--border);padding-top:10px"><div class="muted" style="font-size:13px">Loading recent SharePoint changes…</div></div>` : ""}
    </section>

    <section class="card" style="padding:0;overflow:hidden">
      <div style="overflow-x:auto">
        <table class="sa-table">
          <thead>
            <tr>
              <th style="width:52px">Photo</th>
              <th>Student ID</th>
              <th>Bobae</th>
              <th>Grade</th>
              <th>Transport</th>
              <th>Joined</th>
              <th>Status</th>
              <th style="text-align:right">Actions</th>
            </tr>
          </thead>
          <tbody>
            ${filtered.length ? filtered.map((s) => {
              const f = s.f;
              const isWithdrawn = f.Status === "Withdrawn";
              const isEditing = SA.editId === s.id;
              const confirmingLeave = SA.confirmLeaveId === s.id;
              const pendingForRow = saPendingRequests().find((r) => r.studentItemId === s.id || lc(r.studentId) === lc(f.Title));
              return `
                <tr class="${isEditing ? "sa-row-active" : ""} ${isWithdrawn ? "sa-row-muted" : ""}">
                  <td>${photo(f.Title, 34)}</td>
                  <td><code class="sa-id">${esc(f.Title)}</code></td>
                  <td>
                    <div style="font-weight:600">
                      ${esc(f.FullName || "—")}${f.KoreanName ? ` · <span>${esc(f.KoreanName)}</span>` : ""}${f.CalledName && lc(f.CalledName) !== lc(f.FullName) ? ` <span class="muted" style="font-weight:400">(${esc(f.CalledName)})</span>` : ""}
                    </div>
                    <div class="muted" style="font-size:12px">${esc(f.Email || "No email")}${f.DOB ? ` · DOB ${esc(saFormatDobMmDdYyyy(f.DOB))}` : ""}${pendingForRow ? ` · <span style="color:var(--warn)">Pending confirmation</span>` : ""}</div>
                  </td>
                  <td><span class="badge">${esc(f.Grade || "—")}</span></td>
                  <td style="white-space:nowrap;font-size:13px">${f.Transport ? `<span class="badge">${esc(f.Transport)}</span>` : `<span class="muted">—</span>`}</td>
                  <td style="white-space:nowrap;font-size:13px">${esc(f.Joined || "—")}</td>
                  <td><span class="badge ${isWithdrawn ? "warn" : "ok"}">${isWithdrawn ? "Withdrawn" : "Active"}</span></td>
                  <td style="text-align:right;white-space:nowrap">
                    <div class="row" style="justify-content:flex-end;gap:6px">
                      <button type="button" class="btn small" data-sa-edit="${esc(s.id)}">${isEditing ? "Close" : (saIsDirect() ? "Edit / Photo" : "Edit")}</button>
                      ${isWithdrawn
                        ? `<button type="button" class="btn small" data-sa-restore="${esc(s.id)}">Restore</button>`
                        : confirmingLeave
                          ? `<button type="button" class="btn small sa-btn-danger-solid" data-sa-leave-confirm="${esc(s.id)}">${saIsDirect() ? "Confirm left" : "Submit left"}</button><button type="button" class="btn small" data-sa-leave-cancel="${esc(s.id)}">Cancel</button>`
                          : `<button type="button" class="btn small sa-btn-danger" data-sa-leave="${esc(s.id)}">Mark left</button>`}
                    </div>
                  </td>
                </tr>
              `;
            }).join("") : `<tr><td colspan="8" class="center muted" style="padding:28px">No bobaes match this filter.</td></tr>`}
          </tbody>
        </table>
      </div>
    </section>
  `;

  // Bind KPI quick-filters (reset conflicting filters so row count always matches the clicked KPI card)
  $$("[data-kpi]", body).forEach((btn) => {
    btn.onclick = () => {
      const k = btn.dataset.kpi;
      SA.grade = "ALL";
      SA.transport = "ALL";
      SA.q = "";
      if (k === "active") { SA.status = "Active"; SA.missingPhoto = false; SA.program = "ALL"; }
      if (k === "missing") { SA.status = "Active"; SA.program = "ALL"; SA.missingPhoto = !SA.missingPhoto; }
      if (k === "zsa") { SA.status = "Active"; SA.missingPhoto = false; SA.program = SA.program === "ZSA" ? "ALL" : "ZSA"; }
      if (k === "withdrawn") { SA.status = SA.status === "Withdrawn" ? "Active" : "Withdrawn"; SA.program = "ALL"; SA.missingPhoto = false; }
      saRenderDirectory(body, rootMain);
    };
  });

  // Bind search & filter controls
  const searchEl = $("#saSearch", body);
  let searchTimer;
  searchEl.oninput = () => {
    SA.q = searchEl.value;
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      const pos = searchEl.selectionStart;
      saRenderDirectory(body, rootMain);
      const next = $("#saSearch", body);
      if (next) { next.focus(); try { next.setSelectionRange(pos, pos); } catch (_) {} }
    }, 120);
  };
  $("#saGrade", body).onchange = (e) => { SA.grade = e.target.value; saRenderDirectory(body, rootMain); };
  $("#saStatus", body).onchange = (e) => { SA.status = e.target.value; saRenderDirectory(body, rootMain); };
  $("#saProgram", body).onchange = (e) => { SA.program = e.target.value; saRenderDirectory(body, rootMain); };
  $("#saTransport", body).onchange = (e) => { SA.transport = e.target.value; saRenderDirectory(body, rootMain); };
  $("#saMissingPhoto", body).onchange = (e) => { SA.missingPhoto = e.target.checked; saRenderDirectory(body, rootMain); };

  $("#saGoAdd", body).onclick = () => { SA.subTab = "add"; viewStudentAdmin(rootMain); };
  $("#saExportRoster", body).onclick = () => saExportDirectoryExcel(filtered);
  const m365Btn = $("#saExportM365", body);
  if (m365Btn) m365Btn.onclick = () => saExportM365Csv(filtered, SA.grade !== "ALL" ? SA.grade : "");
  $("#saToggleRecent", body).onclick = async () => {
    SA.showRecent = !SA.showRecent;
    saRenderDirectory(body, rootMain);
  };
  const toggleImp = $("#saToggleImport", body);
  if (toggleImp) {
    toggleImp.onclick = () => {
      SA.showImportPanel = !SA.showImportPanel;
      saRenderDirectory(body, rootMain);
    };
  }
  if (saIsDirect() && SA.showImportPanel) saBindImportPanelEvents(body, rootMain);

  if (SA.showRecent) saMountRecentBox($("#saRecentBox", body));

  $$("[data-sa-edit]", body).forEach((btn) => {
    btn.onclick = () => {
      const id = btn.dataset.saEdit;
      SA.editId = SA.editId === id ? null : id;
      SA.confirmLeaveId = null;
      SA.unlockId = false;
      saRenderDirectory(body, rootMain);
      if (SA.editId) window.scrollTo({ top: 0, behavior: "smooth" });
    };
  });

  // Direct or Approval-queued Mark Left / Restore buttons
  $$("[data-sa-leave]", body).forEach((btn) => {
    btn.onclick = () => {
      SA.confirmLeaveId = btn.dataset.saLeave;
      saRenderDirectory(body, rootMain);
    };
  });
  $$("[data-sa-leave-cancel]", body).forEach((btn) => {
    btn.onclick = () => {
      SA.confirmLeaveId = null;
      saRenderDirectory(body, rootMain);
    };
  });
  $$("[data-sa-leave-confirm]", body).forEach((btn) => {
    btn.onclick = async () => {
      const id = btn.dataset.saLeaveConfirm;
      const st = all.find((x) => x.id === id);
      if (!st) return;
      btn.disabled = true;
      btn.textContent = saIsDirect() ? "Saving…" : "Submitting…";
      try {
        if (saIsDirect()) {
          await graph("PATCH", `${itemsUrl(L.students)}/${st.id}/fields`, { Status: "Withdrawn" });
          await saRefreshStudents();
          SA.confirmLeaveId = null;
          if (SA.editId === st.id) SA.editId = null;
          flash("ok", `${st.f.FullName} (${st.f.Title}) marked as Withdrawn. Removed from active lists while preserving history.`);
          saRenderDirectory(body, rootMain);
        } else {
          await saSubmitRequest({ type: "status", student: st, fields: { Status: "Withdrawn" }, note: "Marked left from Directory" });
          SA.confirmLeaveId = null;
          if (SA.editId === st.id) SA.editId = null;
          flash("ok", `Submitted withdrawal for ${st.f.FullName} (${st.f.Title}) for Administration confirmation.`);
          viewStudentAdmin(rootMain);
        }
      } catch (err) {
        flash("error", err.message || "Could not update status.");
        SA.confirmLeaveId = null;
        saRenderDirectory(body, rootMain);
      }
    };
  });
  $$("[data-sa-restore]", body).forEach((btn) => {
    btn.onclick = async () => {
      const id = btn.dataset.saRestore;
      const st = all.find((x) => x.id === id);
      if (!st) return;
      btn.disabled = true;
      btn.textContent = saIsDirect() ? "Restoring…" : "Submitting…";
      try {
        if (saIsDirect()) {
          await graph("PATCH", `${itemsUrl(L.students)}/${st.id}/fields`, { Status: "Active" });
          await saRefreshStudents();
          flash("ok", `${st.f.FullName} (${st.f.Title}) restored to Active.`);
          saRenderDirectory(body, rootMain);
        } else {
          await saSubmitRequest({ type: "status", student: st, fields: { Status: "Active" }, note: "Restore to Active" });
          flash("ok", `Submitted restore request for ${st.f.FullName} (${st.f.Title}) for Administration confirmation.`);
          viewStudentAdmin(rootMain);
        }
      } catch (err) {
        flash("error", err.message || "Could not restore bobae.");
        saRenderDirectory(body, rootMain);
      }
    };
  });

  if (editing) saBindEditorEvents(editing, body, rootMain);
}

const SA_FALL2026_KT = [
  ["G1","Isaac","Seungwoo Jang","장승우","12/10/2020","Personal Trans",""],
  ["G1","Luke","Lujia Gong","공루가","06/25/2020","Personal Trans",""],
  ["G1","Trevor","Trevor Joshua","","02/07/2021","Personal Trans",""],
  ["G1","Aria","Yuna Jung","정유나","11/12/2020","Personal Trans",""],
  ["G1","Vivian","Seoyeon Lee","이서연","09/10/2020","Personal Trans",""],
  ["G2","Alex","Hyunho Choi","최현호","08/11/2019","BUS 2",""],
  ["G2","Ethan","Eden An","안이든","02/20/2019","BUS 1",""],
  ["G2","Ezekiel","Ezekiel Birkenstock","","02/25/2019","Personal Trans",""],
  ["G2","Ezra","Ezra Patole","","08/09/2019","Personal Trans",""],
  ["G2","Freddie","Hyukjin Yun","윤혁진","12/19/2019","BUS 1",""],
  ["G2","Kelvin","Chaehwan Kim","김채환","08/22/2019","Personal Trans",""],
  ["G2","Leo","Jiseong Kim","김지성","04/03/2019","BUS 1",""],
  ["G2","Liam","Jihoo Kim","김지후","04/03/2019","BUS 1",""],
  ["G2","Lucas","Seungho Baek","백승호","02/07/2019","BUS 2",""],
  ["G2","Roi","Roi Mun","문로이","12/30/2019","Personal Trans",""],
  ["G2","Hannah","Hyeeun Jeong","정혜은","08/14/2019","BUS 1",""],
  ["G2","Isabelle","Sarang Yang","양사랑","09/18/2019","Dorm",""],
  ["G2","Jenny","Chaehui Kim","김채희","08/22/2019","Personal Trans",""],
  ["G2","Lucy","Rahee Kim","김라희","01/30/2020","BUS 2",""],
  ["G2","Yena","Yena Shin","신예나","03/19/2019","Personal Trans",""],
  ["G3","Andre","Deure Ahn","안드레","07/05/2018","BUS 1",""],
  ["G3","Brian","Yunho Kim","김윤호","12/25/2018","BUS 2",""],
  ["G3","Daniel","Mideum Yang","양믿음","06/25/2018","Dorm",""],
  ["G3","James","Minwoo Seo","서민우","05/26/2018","Personal Trans",""],
  ["G3","Jihu","Jihu Kim","김지후","04/21/2018","Personal Trans",""],
  ["G3","Lucas","Taeu Lee","이태우","07/12/2018","BUS 1",""],
  ["G3","Sean","Jiheon Yoon","윤지헌","10/01/2018","BUS 1",""],
  ["G3","Ava","Zhiyu Xuan","현지우","08/28/2018","BUS 2",""],
  ["G3","Chloe","Ahjin Cho","조아진","08/19/2017","",""],
  ["G3","Elin","Hayeon Jeon","전하연","07/11/2018","Personal Trans",""],
  ["G3","Miso","Miso Kim","김미소","02/11/2018","BUS 2","G2"],
  ["G3","Seobin","Seobin Yun","윤서빈","12/07/2017","BUS 2",""],
  ["G4","Anson","Taeho Kim","김태호","12/15/2016","Personal Trans",""],
  ["G4","Faith","Youxin Feng","","05/03/2017","Personal Trans",""],
  ["G4","Isaac","Songhyun Cho","조송현","06/08/2016","BUS 2",""],
  ["G4","Jakob","Jakob Elias Kaiser","","08/05/2016","BUS 1",""],
  ["G4","Robin","Junhyun Park","박준현","04/08/2017","Personal Trans",""],
  ["G4","Takio","Takio Sankara Joseph Jerome","","09/18/2017","Personal Trans",""],
  ["G4","William","William Liu","","07/13/2017","BUS 1",""],
  ["G4","Amelia","Sion Kim","김시온","02/07/2015","BUS 2","G5"],
  ["G4","Grace","Yeseul An","안이설","04/01/2016","BUS 1",""],
  ["G4","Jiye","Jiye Kang","강지예","02/17/2017","BUS 2",""],
  ["G4","Lina","Seyoung Park","박세영","05/10/2017","Personal Trans",""],
  ["G5","Aaron","Sehyeok Park","박세혁","09/12/2015","Personal Trans",""],
  ["G5","Caleb","Doyul Kim","김도율","07/22/2016","Personal Trans",""],
  ["G5","Daniel","Jiyul Kim","김지율","02/26/2016","Personal Trans",""],
  ["G5","Jason","Jiwan Yoon","윤지완","03/11/2015","BUS 1",""],
  ["G5","Jun","Junwoo Ha","하준우","07/15/2016","BUS 1",""],
  ["G5","Leo","Gangmin Heo","허강민","10/17/2016","BUS 2",""],
  ["G5","Louis","Huijun Gu","구희준","03/22/2016","BUS 1",""],
  ["G5","Lucas","Eunho Kim","김은호","05/01/2016","BUS 2",""],
  ["G5","Min","Haemin Jung","정해민","03/06/2016","Personal Trans",""],
  ["G5","Noel","Rael Kim","김라엘","03/04/2016","BUS 2",""],
  ["G5","Alice","Yeri Im","임예리","04/15/2015","BUS 2",""],
  ["G5","Celina","Jiwoo Han","한지우","03/22/2016","Personal Trans",""],
  ["G5","Chloe","Minseo Seo","서민서","01/07/2016","Personal Trans",""],
  ["G5","Lia","Youmi Chung","정유미","09/22/2015","Personal Trans",""],
  ["G5","Olivia","Olivia Suzi-Kay Parker","","08/04/2016","Personal Trans",""],
  ["G5","Rosa","Kyuli Kim","김규리","11/30/2016","Personal Trans",""],
  ["G5","Ruha","Ruha Mun","문루하","07/22/2016","Personal Trans",""],
  ["G5","Sooin","Sooin Kim","김수인","08/10/2015","BUS 1",""],
  ["G5","Yuna","Yuna Ahn","안유나","05/14/2015","BUS 2",""],
  ["G6","Eden","Eunseong Choi","최은성","08/06/2015","",""],
  ["G6","Joshua","Williams Joshua Reacher","","10/23/2015","",""],
  ["G6","Liwu","Liwu Kwon","권리우","04/29/2015","",""],
  ["G6","Luya","Luya Gong","공루아","06/25/2014","",""],
  ["G6","Noah","Doyun Lim","임도윤","10/20/2015","",""],
  ["G6","Noel","Noel Jang","장노엘","01/06/2014","",""],
  ["G6","Roy","Jiyu Hwang","황지유","11/28/2015","",""],
  ["G6","Priscilla","Patole Priscilla Jayesh","","10/07/2015","",""],
  ["G6","Romy","Yehee Seo","서예희","10/25/2014","",""],
  ["G6","Sarah","Suhwon Cho","조서원","07/15/2014","",""],
  ["G6","Veby-Anne","Veby-Anne Stark Nonog","","08/24/2015","",""],
  ["G7","Kevin","Jibeen Kang","강지빈","12/10/2013","",""],
  ["G7","Leo","Yujun Lee","이유준","07/24/2014","",""],
  ["G7","Noah","Raon Kim","김라온","10/20/2013","",""],
  ["G7","Ryan","Mingeon Kim","김민건","10/17/2014","",""],
  ["G7","Amber","Minseon Kim","김민선","01/10/2013","Dorm",""],
  ["G7","Elena","Hyunjeong Lim","임현정","05/27/2014","",""],
  ["G7","Emma","Emma Carussi","","10/18/2014","",""],
  ["G7","Esther","Esther Yoon","윤에스더","11/20/2013","Dorm",""],
  ["G7","Joy","Jimin Park","박지민","10/19/2014","",""],
  ["G8","Breck","Seungyun Lee","이승윤","08/19/2013","",""],
  ["G8","Chris","Jeongyeon Lee","이정연","07/04/2012","Dorm",""],
  ["G8","Dennis","Yeonseok Kim","김연석","11/06/2012","Dorm",""],
  ["G8","Emmanuel","Emmanuel Ridolfi Duarte","","10/17/2012","",""],
  ["G8","Jeremy","Hyunwoo Jeon","전현우","11/28/2012","",""],
  ["G8","Joseph","Junwoo Park","박준우","08/01/2011","",""],
  ["G8","Jun","Junghyun Kim","김정현","03/31/2012","",""],
  ["G8","Junu","Junu Kim","김준우","06/28/2012","",""],
  ["G8","Owain","Owain Rhys Parker","","12/16/2012","",""],
  ["G8","Ryan","Yechan Im","임예찬","09/02/2012","",""],
  ["G8","Timothy","Xuanya Gong","공선아","11/21/2012","",""],
  ["G8","Yeajun","Yeajun Kim","김예준","02/03/2013","",""],
  ["G8","Annie","Youai Feng","","11/27/2013","",""],
  ["G8","Coleta","Yeseo Han","한예서","03/25/2013","",""],
  ["G8","Jane","Jaein Kim","김재인","12/27/2013","",""],
  ["G8","Mary","Jiso Park","박지소","03/02/2013","",""],
  ["G8","Mila","Mila Pauline Kaiser","","06/01/2013","",""],
  ["G8","Poco","Hyolin Choi","최효린","04/15/2012","",""],
  ["G8","Sia","Siah Kim","김시아","07/01/2013","Dorm",""],
  ["G8","Silvia","Eunbi Choi","최은비","03/22/2012","",""],
  ["G9-1","Aiden","Haseung Kim","김하승","07/05/2011","Dorm",""],
  ["G9-1","Ben","Gyuwon Ko","고규원","03/03/2012","",""],
  ["G9-1","Daniel","Jaehyeok Lee","이재혁","01/17/2011","Dorm",""],
  ["G9-1","David","Jiyul Park","박지율","11/21/2010","Dorm","G10"],
  ["G9-1","Enzo","Enzo Herve Carussi","","06/11/2012","",""],
  ["G9-1","Ethan","Myeonghyun Cho","조명현","08/24/2011","",""],
  ["G9-1","Hansol","Hansol Kim","김한솔","10/26/2010","Dorm","G10"],
  ["G9-1","Jihu","Jihu Kim","김지후","11/14/2011","",""],
  ["G9-1","Josiah","Patole Josiah Jayesh","","11/20/2012","",""],
  ["G9-1","Kai","Sehyun Park","박세현","11/07/2011","",""],
  ["G9-1","Leo","Riho Song","송리호","12/24/2011","",""],
  ["G9-1","Lucas","Yejun Lee","이예준","02/01/2011","",""],
  ["G9-1","Minwoo","Minwoo Park","박민우","04/08/2011","Dorm",""],
  ["G9-1","Noah","Nuoya Gong","공노아","05/06/2011","",""],
  ["G9-1","Oscar","Beomgeun Kim","김범근","06/16/2012","",""],
  ["G9-1","Alice","Hyoju Park","박효주","02/17/2011","Dorm",""],
  ["G9-1","Evelyn","Munyoung Kang","강문영","09/15/2011","",""],
  ["G9-1","Jean","Jinkyo Yang","양진교","11/12/2011","",""],
  ["G9-1","Lily","Riwoo Lee","이리우","02/11/2013","",""],
  ["G9-1","Vicky","Yewon Zhang","장예원","02/04/2012","",""],
  ["G9-1","Mike","Seunghoo Yun","윤승후","06/23/2010","Dorm","G10"],
  ["G9-1","Marcus","Jihu Park","박지후","08/29/2009","Dorm","G10"],
  ["G9-2","Aiden","Jihun Kim","김지훈","06/03/2010","Dorm","G10"],
  ["G9-2","Alex","Hanbeom Ji","지한범","10/05/2009","Dorm","G10"],
  ["G9-2","Edward","Jaemin Park","박재민","08/05/2010","Dorm","G10"],
  ["G9-2","Eric","Dohyeon Nam","남도현","10/29/2009","Dorm","G10"],
  ["G9-2","Jake","Sihyun Sung","성시현","10/04/2010","Dorm","G10"],
  ["G9-2","Jun","Jun Kim","김준","11/17/2010","Dorm","G10"],
  ["G9-2","Sean","Shinwoo Choi","최신우","05/04/2009","Dorm","G10"],
  ["G9-2","Theo","Hwansin Jang","장환신","12/25/2010","Dorm","G10"],
  ["G9-2","Zayden","Seunghu Ko","고승후","06/27/2010","Dorm","G10"],
  ["G9-2","Elena","Yeyun So","소예윤","11/03/2010","Dorm","G10"],
  ["G9-2","Claire","Yeji Jeong","정예지","04/01/2010","Dorm","G10"],
  ["G10","Jude","Seonu Woo","우선우","09/25/2010","Dorm",""],
  ["G10","Liam","Minjae Kim","김민재","12/22/2010","Dorm",""],
  ["G10","Nathan","Woonseok Yang","양운석","10/29/2010","",""],
  ["G10","Noah","Wonyoung Yun","윤원영","05/20/2011","",""],
  ["G10","Robin","Geonwoo Heo","허건우","03/08/2011","",""],
  ["G10","Roy","Junki Li","이준기","12/15/2010","",""],
  ["G10","Ryan","Junseo Kim","김준서","02/28/2009","","G11"],
  ["G10","Blair","Hyowon Choi","최효원","08/01/2008","","G11"],
  ["G10","Cherry","Cheamin Song","송채민","08/11/2009","Dorm","G11"],
  ["G10","Diane","Yugyeong Jung","정유경","10/24/2010","",""],
  ["G10","Gemma","Zhiyuan Lee","이지원","03/22/2011","Dorm",""],
  ["G10","Lexi","Yebin Nam","남예빈","04/30/2010","",""],
  ["G10","Stefy","Stefania Petrariu","","01/21/2011","",""],
  ["G11","Albert","Jangyoung Yun","윤장영","11/04/2009","Dorm",""],
  ["G11","Asher","Eunwoo Yu","유은우","12/08/2009","",""],
  ["G11","Hanul","Hanul Yoon","윤한울","01/01/2010","",""],
  ["G11","James","Sangsu An","안상수","02/05/2009","",""],
  ["G11","Jason","Siyul Park","박시율","07/27/2009","",""],
  ["G11","Jiwon","Jiwon Zhang","장지원","05/01/2010","",""],
  ["G11","Nick","Dogeun Kim","김도근","11/06/2009","",""],
  ["G11","Smith","Myeonghwi Lee","이명휘","05/26/2010","",""],
  ["G11","Isis","Isis Ifea Philippa Joseph Jerome","","02/12/2011","",""],
  ["G11","Lioba","Jiyou Han","한지유","09/19/2009","",""],
  ["G11","Lisa","Sihyeon Oh","오시현","01/27/2009","",""],
  ["G11","Luna","Doyeon Lee","이도연","10/16/2009","",""],
  ["G11","Mia","Mia Stahuliak","","04/10/2010","",""],
  ["G11","Muriel","Minju Park","박민주","07/18/2009","Dorm",""],
  ["G11","Nancy","Hee Im","임희","10/10/2009","",""],
  ["G11","Olivia","Gaeun Kim","김가은","02/03/2010","Dorm",""],
  ["G11","Stella","Haram Jeon","전하람","12/30/2009","",""],
  ["G12","Ben","Sangbeen Lee","이상빈","06/17/2008","",""],
  ["G12","Jake","Eunchan Hwang","황은찬","07/31/2008","",""],
  ["G12","Jaden","Minhyeok Kwon","권민혁","05/05/2008","Dorm",""],
  ["G12","JK","Jekyung Lee","이제경","12/16/2008","",""],
  ["G12","Jonathan","Yoonseo Baik","백윤서","09/10/2008","Dorm",""],
  ["G12","Justin","Junsung Jeong","정준성","05/01/2008","Dorm",""],
  ["G12","Mount","Seojun Lee","이서준","12/11/2009","",""],
  ["G12","Ted","Mincheol Shin","신민철","11/06/2009","",""],
  ["G12","Amy","Gayeong Kim","김가영","04/28/2008","",""],
  ["G12","Bella","Daeum Kim","김다은","02/25/2009","",""],
  ["G12","Jenna","Dawon Lee","이다원","10/26/2008","",""],
  ["G12","Lily","Chanju Kim","김찬주","05/15/2009","",""],
  ["G12","Lola","Rahui Kim","김라희","01/20/2009","",""],
  ["G12","Olivia","Yinuo Wu","","03/19/2009","",""],
  ["G12","Siena","Soyeong Chu","추소영","04/23/2009","Dorm",""],
  ["ZSA","Doyun","Doyun Lee","이도윤","08/13/2012","Dorm","Baseball · G8"],
  ["ZSA","Kai","Dohwan Kim","김도환","11/03/2010","Dorm","Baseball · G10"],
  ["ZSA","Logan","Junyoung Jeon","전준영","01/09/2012","Dorm","Baseball · G8"],
  ["ZSA","Varek","Jinjae Park","박진재","11/07/2012","Dorm","Baseball · G8"],
  ["ZSA","Milo","Minjun Ka","가민준","07/23/2012","Dorm","Baseball · G8"],
  ["ZSA","Ian","Chanwoo Lee","이찬우","10/14/2011","Dorm","Volleyball · G9"],
  ["ZSA","Leo","Donghyeon Ki","기동현","07/15/2009","Dorm","Volleyball · G10"],
  ["ZSA","Sam","Jisang Eom","엄지상","02/11/2011","Dorm","Volleyball · G9"],
  ["ZSA","Sirius","Sihyun Youn","윤시현","09/30/2009","Dorm","Volleyball · G10"],
  ["ZSA","Subin","Subin Ha","하수빈","01/31/2012","Dorm","Volleyball · G8"],
  ["ZSA","Yohan","Yohan Choi","최요한","12/22/2011","Dorm","Volleyball · G9"],
  ["ZSA","Hazel","Hyein Lee","이혜인","01/09/2011","Dorm","Volleyball · G9"],
  ["ZSA","Sophia","Soyul Park","박소율","03/08/2011","Dorm","Volleyball · G9"],
  ["ZSA","Serena","Soyoon Kim","김소윤","03/21/2011","Dorm","Volleyball · G9"],
];

async function saDownloadKoreanTransportWorkbook() {
  try {
    await loadXlsx();
    const data = SA_FALL2026_KT.map(([Grade, Called_Name, Full_Name, Korean_Name, DOB, Transport, Notes]) => {
      const matched = saMatchRowToStudent({ grade: Grade, fullName: Full_Name, calledName: Called_Name, dob: DOB }, S.students || []);
      return {
        Student_ID: matched ? (matched.f.Title || "") : "",
        Grade,
        Full_Name: matched ? (matched.f.FullName || Full_Name) : Full_Name,
        Called_Name,
        Korean_Name,
        Transport,
        DOB,
        Notes,
      };
    });
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(data);
    ws["!cols"] = [{ wch: 13 }, { wch: 8 }, { wch: 30 }, { wch: 14 }, { wch: 12 }, { wch: 16 }, { wch: 13 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(wb, ws, "Korean_Transport");
    XLSX.writeFile(wb, "WZFS_Korean_Transport_Fall2026.xlsx", { compression: true });
    flash("ok", "Downloaded WZFS_Korean_Transport_Fall2026.xlsx (194 bobaes, matched with live Student IDs).");
  } catch (err) {
    flash("error", err.message || "Could not generate Excel file.");
  }
}

function saPreviewBuiltInFall2026() {
  const updates = [];
  const unmatched = [];
  let matchedCount = 0, unchangedCount = 0, koreanCount = 0, transportCount = 0, dobCount = 0;
  for (const [grade, calledName, fullName, koreanName, dob, transport] of SA_FALL2026_KT) {
    const entry = { sid: "", grade, fullName, calledName, koreanName, transport, dob };
    const st = saMatchRowToStudent(entry, S.students || []);
    if (!st) { unmatched.push(entry); continue; }
    matchedCount++;
    const patch = {};
    if (koreanName && koreanName !== String(st.f.KoreanName || "").trim()) { patch.KoreanName = koreanName; koreanCount++; }
    if (transport && transport !== String(st.f.Transport || "").trim()) { patch.Transport = transport; transportCount++; }
    if (dob && !String(st.f.DOB || "").trim()) { patch.DOB = dob; dobCount++; }
    if (Object.keys(patch).length) updates.push({ student: st, patch });
    else unchangedCount++;
  }
  return {
    fileName: "Fall 2026 PDF Master + Picture List (194 bobaes)",
    totalRows: SA_FALL2026_KT.length,
    matchedCount,
    unchangedCount,
    koreanCount,
    transportCount,
    dobCount,
    updates,
    unmatched,
  };
}

function saImportPanelHtml() {
  const p = SA.importPreview;
  return `
    <div style="margin-top:12px;border-top:1px solid var(--border);padding-top:12px">
      <div class="row" style="justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px">
        <div>
          <div style="font-weight:600;font-size:13.5px">Korean Names &amp; Transport (.xlsx)</div>
          <div class="muted" style="font-size:12.5px">Download the prepared Fall 2026 Excel (with live Student IDs), load it directly to preview, or upload an edited Excel to update SharePoint.</div>
        </div>
        <div class="row" style="gap:8px;flex-wrap:wrap">
          <button type="button" class="btn small" id="saDownloadKtBtn">Download Fall 2026 Excel (.xlsx)</button>
          <button type="button" class="btn small" id="saLoadBuiltInKtBtn">Preview Fall 2026 list</button>
          <label class="btn small primary" style="cursor:pointer">
            <span>Upload Excel to preview…</span>
            <input type="file" id="saImportKtFile" accept=".xlsx,.xls" hidden>
          </label>
        </div>
      </div>
      ${p ? `
        <div style="margin-top:10px;padding:10px 12px;border-radius:8px;border:1px solid var(--border);background:var(--surface-2)">
          <div class="row" style="justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px">
            <div style="font-size:13px">
              <b>${esc(p.fileName)}</b>: ${p.totalRows} rows read · <b>${p.matchedCount} matched</b> ·
              <b>${p.updates.length} to update</b> (${p.koreanCount} Korean names, ${p.transportCount} Transport${p.dobCount ? `, ${p.dobCount} DOBs` : ""}) · ${p.unchangedCount} already up to date
              ${p.unmatched.length ? ` · <span style="color:var(--warn)"><b>${p.unmatched.length} unmatched</b></span>` : ""}
            </div>
            <div class="row" style="gap:8px">
              <button type="button" class="btn small" id="saClearKtPreview">Clear</button>
              <button type="button" class="btn small primary" id="saApplyKtBtn" ${p.updates.length ? "" : "disabled"}>Apply ${p.updates.length} update${p.updates.length === 1 ? "" : "s"} to SharePoint</button>
            </div>
          </div>
          ${p.unmatched.length ? `
            <details style="margin-top:8px;font-size:12.5px">
              <summary style="cursor:pointer;color:var(--warn)">Show ${p.unmatched.length} unmatched row${p.unmatched.length === 1 ? "" : "s"}</summary>
              <div class="muted" style="margin-top:4px">${p.unmatched.map((u) => `${esc(u.grade || "?")} · ${esc(u.fullName || u.calledName || u.sid)}`).join(" · ")}</div>
            </details>
          ` : ""}
        </div>
      ` : ""}
    </div>
  `;
}

function saBindImportPanelEvents(body, rootMain) {
  const dl = $("#saDownloadKtBtn", body);
  if (dl) dl.onclick = () => saDownloadKoreanTransportWorkbook();
  const bi = $("#saLoadBuiltInKtBtn", body);
  if (bi) {
    bi.onclick = () => {
      SA.importPreview = saPreviewBuiltInFall2026();
      saRenderDirectory(body, rootMain);
    };
  }
  const fi = $("#saImportKtFile", body);
  if (fi) {
    fi.onchange = async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        SA.importPreview = await saPreviewKoreanTransportFile(file);
        saRenderDirectory(body, rootMain);
      } catch (err) {
        flash("error", err.message || "Could not read Excel file.");
      }
    };
  }
  const clr = $("#saClearKtPreview", body);
  if (clr) clr.onclick = () => { SA.importPreview = null; saRenderDirectory(body, rootMain); };
  const apply = $("#saApplyKtBtn", body);
  if (apply) {
    apply.onclick = async () => {
      apply.disabled = true;
      apply.textContent = "Updating SharePoint…";
      try {
        const res = await saApplyKoreanTransportImport(SA.importPreview, rootMain);
        SA.importPreview = null;
        flash(res.failed ? "warn" : "ok", `Updated ${res.sent} bobae records in SharePoint${res.failed ? ` (${res.failed} failed)` : ""}. Master List & Picture List are now up to date.`);
        viewStudentAdmin(rootMain);
      } catch (err) {
        flash("error", err.message || "Import failed.");
        apply.disabled = false;
        apply.textContent = "Apply updates to SharePoint";
      }
    };
  }
}

function saEditorCardHtml(item) {
  const f = item.f;
  const isWithdrawn = f.Status === "Withdrawn";
  const photoUrl = S.photos[f.Title];
  const grades = P().grades || [];
  const direct = saIsDirect();
  return `
    <section class="card sa-editor no-print" style="margin-bottom:16px">
      <div class="row" style="justify-content:space-between;align-items:flex-start;margin-bottom:14px;gap:12px">
        <div>
          <h2 style="margin:0 0 2px">${esc(f.FullName || f.Title)}</h2>
          <p class="muted" style="margin:0;font-size:13px">
            ID: <code>${esc(f.Title)}</code> · ${esc(f.Grade || "—")} · Last updated ${esc(saFormatStamp(item.modified))}
          </p>
        </div>
        <div class="row" style="gap:8px;flex-wrap:wrap">
          ${direct ? `<button type="button" class="btn small" id="saEditExportM365" title="Download Microsoft 365 Admin Center CSV for this bobae">Export M365 (.csv)</button>` : ""}
          <button type="button" class="btn small" id="saCloseEdit">Close</button>
        </div>
      </div>

      <div class="sa-edit-grid">
        <div class="sa-photo-col">
          <div class="sa-photo-box" id="saEditPhotoPreview">
            ${photoUrl
              ? `<img src="${esc(photoUrl)}" alt="${esc(f.FullName || "")}">`
              : `<div class="sa-photo-empty">${esc((f.CalledName || f.FullName || "?").slice(0, 1))}</div>`}
          </div>
          ${direct ? `
            <label class="btn small primary" style="width:100%;text-align:center;cursor:pointer;margin-top:10px">
              <span id="saPhotoUploadLbl">${photoUrl ? "Replace photo" : "Upload photo"}</span>
              <input type="file" id="saSinglePhoto" accept="image/jpeg,image/png,image/webp" hidden>
            </label>
            <p class="muted" style="font-size:11.5px;margin:6px 0 0;line-height:1.4;text-align:center">
              Auto-saved as <code>${esc(f.Title)}.jpg</code> in SharePoint Student Photos.
            </p>
            <div id="saPhotoMsg" style="font-size:12px;margin-top:6px;text-align:center"></div>
          ` : `
            <p class="muted" style="font-size:11.5px;margin:8px 0 0;line-height:1.4;text-align:center">
              Student photo is managed by Administration.
            </p>
          `}
        </div>

        <form id="saEditForm" class="sa-form-grid">
          <label class="sa-field">
            <span>Student ID ${isAdmin() ? `<a href="#" id="saUnlockIdLink" style="font-weight:400;margin-left:6px;font-size:11.5px">${SA.unlockId ? "Lock ID" : "Unlock ID"}</a>` : ""}</span>
            <input name="Title" value="${esc(f.Title || "")}" ${SA.unlockId && isAdmin() ? "" : "readonly"} class="${SA.unlockId && isAdmin() ? "" : "sa-readonly"}">
          </label>
          <label class="sa-field">
            <span>Status</span>
            <select name="Status">
              <option value="Active" ${!isWithdrawn ? "selected" : ""}>Active</option>
              <option value="Withdrawn" ${isWithdrawn ? "selected" : ""}>Withdrawn</option>
            </select>
          </label>

          <label class="sa-field">
            <span>Full name *</span>
            <input name="FullName" value="${esc(f.FullName || "")}" required>
          </label>
          <label class="sa-field">
            <span>Korean name (optional — shown on Master List)</span>
            <input name="KoreanName" value="${esc(f.KoreanName || "")}" placeholder="e.g. 이서연">
          </label>

          <label class="sa-field">
            <span>Called name (English / nickname)</span>
            <input name="CalledName" value="${esc(f.CalledName || "")}">
          </label>
          <label class="sa-field">
            <span>Certificate name</span>
            <input name="CertificateName" value="${esc(f.CertificateName || "")}" placeholder="Defaults to full name">
          </label>

          <label class="sa-field">
            <span>Grade *</span>
            <select name="Grade" id="saEditGrade">
              ${grades.map((g) => `<option value="${esc(g)}" ${f.Grade === g ? "selected" : ""}>${esc(g)}</option>`).join("")}
            </select>
          </label>
          <label class="sa-field">
            <span>Department</span>
            <select name="Department" id="saEditDept">
              ${["Primary", "Middle", "High", "ZSA", ""].map((d) => `<option value="${esc(d)}" ${(f.Department || "") === d ? "selected" : ""}>${d || "—"}</option>`).join("")}
            </select>
          </label>

          <label class="sa-field">
            <span>Transport / Boarding</span>
            <input name="Transport" list="saTransportList" value="${esc(f.Transport || "")}" placeholder="Personal Trans, School Bus, or Dorm">
          </label>
          <label class="sa-field">
            <span>Date of birth (YYYY-MM-DD or MM/DD/YYYY)</span>
            <input name="DOB" value="${esc(f.DOB || "")}" placeholder="e.g. 2014-05-19">
          </label>

          <label class="sa-field">
            <span>School email</span>
            <input name="Email" type="email" value="${esc(f.Email || "")}" placeholder="bobae@zhongshischool.org">
          </label>
          <label class="sa-field">
            <span>Joined semester</span>
            <input name="Joined" value="${esc(f.Joined || "")}" placeholder="e.g. Fall 2026">
          </label>

          ${!direct ? `
            <label class="sa-field" style="grid-column:1 / -1">
              <span>Note for Administration (optional)</span>
              <input name="RequestNote" placeholder="e.g. Moved to Dorm, or left school on Dec 15">
            </label>
          ` : ""}

          <div class="sa-form-actions">
            <button type="submit" class="btn primary" id="saSaveEditBtn">${direct ? "Save changes" : "Submit changes"}</button>
            <button type="button" class="btn ${isWithdrawn ? "" : "sa-btn-danger"}" id="saToggleStatusBtn">${isWithdrawn ? (direct ? "Restore to Active" : "Submit restore") : (direct ? "Mark left (Withdrawn)" : "Submit withdrawal")}</button>
            <span class="muted" style="font-size:12px">${direct ? "Records are never deleted so past report cards and transcripts remain intact." : "Queued for Administration confirmation before updating the master roster."}</span>
          </div>
        </form>
      </div>
    </section>
  `;
}

function saBindEditorEvents(item, body, rootMain) {
  $("#saCloseEdit", body).onclick = () => {
    SA.editId = null;
    SA.unlockId = false;
    saRenderDirectory(body, rootMain);
  };
  const editM365 = $("#saEditExportM365", body);
  if (editM365) editM365.onclick = () => saExportM365Csv([item], item.f.Title || "");

  const unlockLink = $("#saUnlockIdLink", body);
  if (unlockLink) {
    unlockLink.onclick = (e) => {
      e.preventDefault();
      SA.unlockId = !SA.unlockId;
      saRenderDirectory(body, rootMain);
    };
  }

  const gradeSel = $("#saEditGrade", body);
  const deptSel = $("#saEditDept", body);
  if (gradeSel && deptSel) {
    gradeSel.onchange = () => {
      const auto = saDepartmentForGrade(gradeSel.value);
      if (auto) deptSel.value = auto;
    };
  }

  // Instant single photo upload (direct Admin/Report Team only)
  const fileInput = $("#saSinglePhoto", body);
  if (fileInput) {
    fileInput.onchange = async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const lbl = $("#saPhotoUploadLbl", body);
      const msg = $("#saPhotoMsg", body);
      lbl.textContent = "Uploading…";
      msg.innerHTML = `<span class="muted">Optimizing & uploading to SharePoint…</span>`;
      try {
        const savedName = await saUploadSinglePhoto(item.f.Title, file);
        msg.innerHTML = `<span style="color:var(--ok)">Saved ${esc(savedName)}</span>`;
        lbl.textContent = "Replace photo";
        const box = $("#saEditPhotoPreview", body);
        if (box && S.photos[item.f.Title]) box.innerHTML = `<img src="${esc(S.photos[item.f.Title])}" alt="">`;
        flash("ok", `Photo uploaded for ${item.f.FullName} (${savedName}).`);
        setTimeout(() => saRenderDirectory(body, rootMain), 400);
      } catch (err) {
        lbl.textContent = "Upload photo";
        msg.innerHTML = `<span style="color:var(--danger)">${esc(err.message)}</span>`;
      }
    };
  }

  // Save profile edits (direct) or submit for Administration confirmation
  const form = $("#saEditForm", body);
  form.onsubmit = async (e) => {
    e.preventDefault();
    const direct = saIsDirect();
    const btn = $("#saSaveEditBtn", body);
    const fd = new FormData(form);
    const newId = String(fd.get("Title") || "").trim().toUpperCase();
    const fullName = String(fd.get("FullName") || "").trim();
    if (!newId || !fullName) {
      flash("error", "Student ID and Full Name are required.");
      return;
    }
    if (newId !== item.f.Title) {
      const dup = S.students.find((s) => s.id !== item.id && lc(s.f.Title) === lc(newId));
      if (dup) {
        flash("error", `Student ID ${newId} already belongs to ${dup.f.FullName}.`);
        return;
      }
    }
    const fields = {
      Title: newId,
      FullName: fullName,
      CalledName: String(fd.get("CalledName") || "").trim(),
      CertificateName: String(fd.get("CertificateName") || "").trim() || fullName,
      Grade: String(fd.get("Grade") || "").trim(),
      Department: String(fd.get("Department") || "").trim() || saDepartmentForGrade(fd.get("Grade")),
      DOB: String(fd.get("DOB") || "").trim(),
      Email: lc(String(fd.get("Email") || "").trim()),
      Joined: String(fd.get("Joined") || "").trim(),
      Status: fd.get("Status") === "Withdrawn" ? "Withdrawn" : "Active",
      ...((!direct || SA.hasKoreanCol) ? { KoreanName: String(fd.get("KoreanName") || "").trim() } : {}),
      ...((!direct || SA.hasTransportCol) ? { Transport: String(fd.get("Transport") || "").trim() } : {}),
    };

    btn.disabled = true;
    btn.textContent = direct ? "Saving…" : "Submitting…";
    try {
      if (direct) {
        await graph("PATCH", `${itemsUrl(L.students)}/${item.id}/fields`, fields);
        await saRefreshStudents();
        SA.unlockId = false;
        flash("ok", `Saved changes for ${fields.FullName} (${fields.Title}).`);
        saRenderDirectory(body, rootMain);
      } else {
        const note = String(fd.get("RequestNote") || "").trim();
        await saSubmitRequest({ type: "edit", student: item, fields, note });
        SA.editId = null;
        flash("ok", `Submitted updates for ${fields.FullName} (${fields.Title}) for Administration confirmation.`);
        viewStudentAdmin(rootMain);
      }
    } catch (err) {
      flash("error", err.message || "Could not save changes.");
      btn.disabled = false;
      btn.textContent = direct ? "Save changes" : "Submit changes";
    }
  };

  // Quick Withdraw / Restore toggle
  $("#saToggleStatusBtn", body).onclick = async () => {
    const direct = saIsDirect();
    const nextStatus = item.f.Status === "Withdrawn" ? "Active" : "Withdrawn";
    const btn = $("#saToggleStatusBtn", body);
    btn.disabled = true;
    btn.textContent = direct ? "Updating…" : "Submitting…";
    try {
      if (direct) {
        await graph("PATCH", `${itemsUrl(L.students)}/${item.id}/fields`, { Status: nextStatus });
        await saRefreshStudents();
        flash("ok", `${item.f.FullName} is now ${nextStatus}.`);
        saRenderDirectory(body, rootMain);
      } else {
        const noteEl = form.querySelector('[name="RequestNote"]');
        const note = noteEl ? noteEl.value.trim() : "";
        await saSubmitRequest({ type: "status", student: item, fields: { Status: nextStatus }, note });
        SA.editId = null;
        flash("ok", `Submitted ${nextStatus === "Withdrawn" ? "withdrawal" : "restore"} for ${item.f.FullName} for Administration confirmation.`);
        viewStudentAdmin(rootMain);
      }
    } catch (err) {
      flash("error", err.message || "Could not update status.");
      btn.disabled = false;
    }
  };
}

async function saMountRecentBox(box) {
  if (!box) return;
  try {
    const rows = SA.recentRows || (await saLoadRecentChanges());
    if (!rows.length) {
      box.innerHTML = `<div class="muted" style="font-size:13px">No recent updates found.</div>`;
      return;
    }
    box.innerHTML = `
      <div style="font-size:13px;font-weight:600;margin-bottom:8px">Recent master roster changes (SharePoint history)</div>
      <div style="max-height:240px;overflow:auto">
        <table class="sa-table sa-compact">
          <thead><tr><th>When</th><th>Updated by</th><th>Student ID</th><th>Bobae</th><th>Grade</th><th>Status</th></tr></thead>
          <tbody>
            ${rows.map((r) => `
              <tr>
                <td style="white-space:nowrap">${esc(saFormatStamp(r.modified))}</td>
                <td>${esc(r.by)}</td>
                <td><code class="sa-id">${esc(r.f.Title || "—")}</code></td>
                <td>${esc(r.f.FullName || "—")}${r.f.CalledName ? ` (${esc(r.f.CalledName)})` : ""}</td>
                <td>${esc(r.f.Grade || "—")}</td>
                <td><span class="badge ${r.f.Status === "Withdrawn" ? "warn" : "ok"}">${esc(r.f.Status || "Active")}</span></td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      </div>
    `;
  } catch (err) {
    box.innerHTML = `<div class="muted" style="font-size:13px">Could not load change history: ${esc(err.message)}</div>`;
  }
}

async function saExportDirectoryExcel(rows) {
  try {
    await loadXlsx();
    const data = rows.map((s) => ({
      Student_ID: s.f.Title || "",
      Full_Name: s.f.FullName || "",
      Korean_Name: s.f.KoreanName || "",
      Called_Name: s.f.CalledName || "",
      Certificate_Name: s.f.CertificateName || "",
      Grade: s.f.Grade || "",
      Department: s.f.Department || "",
      Transport: s.f.Transport || "",
      DOB: s.f.DOB || "",
      Email: s.f.Email || "",
      Joined: s.f.Joined || "",
      Status: s.f.Status || "Active",
      Has_Photo: S.photos[s.f.Title] ? "Yes" : "No",
    }));
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(data);
    XLSX.utils.book_append_sheet(wb, ws, "Students");
    const stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `WZFS_Students_${stamp}.xlsx`);
  } catch (err) {
    flash("error", err.message || "Could not export Excel.");
  }
}

function saCsvCell(v) {
  const s = String(v ?? "");
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

function saSplitFirstLast(fullName) {
  const parts = String(fullName || "").trim().split(/\s+/).filter(Boolean);
  if (!parts.length) return { first: "", last: "" };
  if (parts.length === 1) return { first: parts[0], last: "" };
  return { first: parts.slice(0, -1).join(" "), last: parts[parts.length - 1] };
}

function saGradYearFromStudent(f) {
  const m = String(f.Title || "").match(/^WZFS(\d{2})/i);
  if (m) return 2000 + Number(m[1]);
  const gNum = Number(String(f.Grade || "").replace(/\D/g, ""));
  if (gNum >= 1 && gNum <= 12) return saGraduationYear(f.Grade, P().academicYear);
  return "";
}

function saExportM365Csv(rows, label) {
  if (!rows || !rows.length) {
    flash("warn", "No bobaes in the current view to export.");
    return;
  }
  const headers = [
    "Username",
    "First name",
    "Last name",
    "Display name",
    "Job title",
    "Department",
    "Office number",
    "Office phone",
    "Mobile phone",
    "Fax",
    "Alternate email address",
    "Address",
    "City",
    "State or province",
    "ZIP or postal code",
    "Country or region",
  ];
  let autoCount = 0;
  const lines = [headers.map(saCsvCell).join(",")];
  for (const item of rows) {
    const f = item.f || item;
    let username = lc(f.Email || "").trim();
    if (!username) {
      const gy = saGradYearFromStudent(f);
      username = saSuggestStudentEmail({
        studentId: f.Title || "",
        gradYY: gy ? String(gy).slice(-2) : "",
        gradYear: gy,
        fullName: f.FullName || "",
        calledName: f.CalledName || "",
      }, S.students);
      if (username) autoCount++;
    }
    const { first, last } = saSplitFirstLast(f.FullName || f.CalledName || "");
    const displayName = String(f.FullName || f.CalledName || f.Title || "").trim();
    const dept = f.Grade || f.Department || "Student";
    const row = [
      username,
      first,
      last,
      displayName,
      "Student",
      dept,
      f.Title || "",
      "",
      "",
      "",
      "",
      "",
      "Weihai",
      "Shandong",
      "",
      "China",
    ];
    lines.push(row.map(saCsvCell).join(","));
  }
  const csv = "\uFEFF" + lines.join("\r\n") + "\r\n";
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  const stamp = new Date().toISOString().slice(0, 10);
  const safeTag = String(label || "").replace(/[^A-Za-z0-9_-]+/g, "_").replace(/^_|_$/g, "");
  a.href = url;
  a.download = `WZFS_M365_Users_${safeTag ? safeTag + "_" : ""}${stamp}.csv`;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { a.remove(); URL.revokeObjectURL(url); }, 1000);
  flash(
    "ok",
    `Downloaded M365 CSV for ${rows.length} bobae${rows.length === 1 ? "" : "s"}${autoCount ? ` (${autoCount} email${autoCount === 1 ? "" : "s"} auto-filled)` : ""}. Upload in Microsoft 365 Admin Center → Users → Active users → Add multiple users.`
  );
}

// ════════════════════════════════════════════════════════════════
// 2. ADD NEW BOBAE + AUTO WZFS ID & SCHOOL EMAIL GENERATOR
// ════════════════════════════════════════════════════════════════
function saEmailSlug(s) {
  return String(s || "").toLowerCase().normalize("NFKD").replace(/[^a-z0-9]/g, "");
}

function saDetectEmailPattern(students) {
  const counts = {
    first_grad4: 0,
    called_grad4: 0,
    id: 0,
    first_dot_last: 0,
    called_dot_last: 0,
    initial_last: 0,
    first_last: 0,
    called_last: 0,
    yy_called: 0,
  };
  let domain = "zhongshischool.org";
  for (const s of students || []) {
    const em = lc(s && s.f && s.f.Email).trim();
    if (!em || !em.includes("@")) continue;
    const [local, dom] = em.split("@");
    if (dom) domain = dom;
    const idSlug = saEmailSlug(s.f.Title);
    const parts = String(s.f.FullName || "").trim().split(/\s+/).filter(Boolean);
    const first = saEmailSlug(parts[0] || "");
    const last = saEmailSlug(parts.length > 1 ? parts[parts.length - 1] : "");
    const called = saEmailSlug(String(s.f.CalledName || "").replace(/\([^)]*\)/g, ""));
    const mGrad4 = local.match(/^([a-z]+)(20\d{2})$/);
    if (mGrad4) {
      if (first && mGrad4[1] === first) counts.first_grad4++;
      else if (called && mGrad4[1] === called) counts.called_grad4++;
      else counts.first_grad4++;
    } else if (idSlug && local === idSlug) counts.id++;
    else if (first && last && local === `${first}.${last}`) counts.first_dot_last++;
    else if (called && last && local === `${called}.${last}`) counts.called_dot_last++;
    else if (first && last && local === `${first[0]}${last}`) counts.initial_last++;
    else if (first && last && local === `${first}${last}`) counts.first_last++;
    else if (called && last && local === `${called}${last}`) counts.called_last++;
    else if (called && /^\d{2}/.test(local) && local.endsWith(called)) counts.yy_called++;
  }
  let best = "first_grad4";
  let max = 0;
  for (const [k, v] of Object.entries(counts)) {
    if (v > max) { max = v; best = k; }
  }
  return { pattern: best, domain };
}

function saSuggestStudentEmail({ studentId, gradYY, gradYear, fullName, calledName }, students) {
  const { pattern, domain } = saDetectEmailPattern(students);
  const existing = new Set((students || []).map((s) => lc(s && s.f && s.f.Email).trim()).filter(Boolean));
  const parts = String(fullName || "").trim().split(/\s+/).filter(Boolean);
  const first = saEmailSlug(parts[0] || "");
  const last = saEmailSlug(parts.length > 1 ? parts[parts.length - 1] : "");
  const called = saEmailSlug(String(calledName || "").replace(/\([^)]*\)/g, ""));
  const idSlug = saEmailSlug(studentId);
  const y4 = String(gradYear || (gradYY ? `20${gradYY}` : "")).trim();

  let base = "";
  if (pattern === "first_grad4") {
    base = first ? `${first}${y4}` : (called ? `${called}${y4}` : "");
  } else if (pattern === "called_grad4") {
    base = (called || first) ? `${called || first}${y4}` : "";
  } else if (pattern === "id") {
    base = idSlug;
  } else if (pattern === "called_dot_last") {
    base = (called || first) && last ? `${called || first}.${last}` : (called || first);
  } else if (pattern === "initial_last") {
    base = first && last ? `${first[0]}${last}` : (first || called);
  } else if (pattern === "first_last") {
    base = first && last ? `${first}${last}` : (first || called);
  } else if (pattern === "called_last") {
    base = (called || first) && last ? `${called || first}${last}` : (called || first);
  } else if (pattern === "yy_called") {
    base = (called || first) ? `${gradYY || ""}${called || first}` : "";
  } else {
    base = first && last ? `${first}.${last}` : (first || called);
  }
  if (!base) return "";

  let candidate = `${base}@${domain}`;
  if (!existing.has(candidate)) return candidate;
  // Collision avoidance: for grad4 patterns try first+lastInitial+year first (e.g. seunghob2037@), then numeric suffix
  if ((pattern === "first_grad4" || pattern === "called_grad4") && last && y4) {
    const withInit = `${(pattern === "called_grad4" ? (called || first) : first)}${last[0]}${y4}@${domain}`;
    if (!existing.has(withInit)) return withInit;
  }
  for (let i = 2; i < 99; i++) {
    candidate = `${base}${i}@${domain}`;
    if (!existing.has(candidate)) return candidate;
  }
  return `${base}@${domain}`;
}

function saRenderAddForm(body, rootMain) {
  const direct = saIsDirect();
  const grades = (P().grades || []).filter((g) => g !== "ZSA");
  const isZsa = SA.addProgram === "ZSA";
  const nextInfo = saComputeNextId(S.students, {
    isZsa,
    grade: isZsa ? "ZSA" : SA.addGrade,
    academicGrade: SA.addZsaGrade,
    academicYear: P().academicYear,
  });
  const defaultJoined = saCurrentTermJoined();

  body.innerHTML = `
    <section class="card" style="max-width:860px">
      <div class="row" style="justify-content:space-between;align-items:flex-start;margin-bottom:14px;gap:12px;flex-wrap:wrap">
        <div>
          <h2 style="margin:0 0 4px">Add New Bobae</h2>
          <p class="muted" style="margin:0;font-size:13px">
            ${direct
              ? "Student ID is generated automatically from the live SharePoint roster and never reuses past numbers."
              : "Student ID is assigned automatically when confirmed by Administration."}
          </p>
        </div>
        <div class="sa-id-preview">
          <div class="muted" style="font-size:11px;text-transform:uppercase;letter-spacing:.04em">${direct ? "Next Student ID" : "Estimated Student ID"}</div>
          <div class="sa-id-big" id="saNextIdDisplay">${esc(nextInfo.id)}</div>
          <div class="muted" style="font-size:11.5px">
            Graduates <b>${nextInfo.gradYear}</b> (<code>${nextInfo.yy}</code>) · #${nextInfo.seqPadded} ${isZsa ? "(ZSA 9001+)" : "(WZFS global)"}
          </div>
        </div>
      </div>

      ${direct && SA.lastCreated ? `
        <div class="notice ok" style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:14px">
          <div>
            <b>Created ${esc(SA.lastCreated.FullName)}</b> (<code>${esc(SA.lastCreated.Title)}</code> · ${esc(SA.lastCreated.Grade)})${SA.lastCreated.Email ? ` · <code>${esc(SA.lastCreated.Email)}</code>` : ""}
          </div>
          <div class="row" style="gap:8px">
            <button type="button" class="btn small primary" id="saNewExportM365">Export M365 (.csv)</button>
            <button type="button" class="btn small" id="saDismissCreated">Dismiss</button>
          </div>
        </div>
      ` : ""}

      <form id="saAddForm">
        <div class="sa-form-grid">
          <label class="sa-field">
            <span>Program</span>
            <select id="saAddProgram" name="Program">
              <option value="WZFS" ${!isZsa ? "selected" : ""}>Regular WZFS (0001–8999)</option>
              <option value="ZSA" ${isZsa ? "selected" : ""}>ZSA (9001–9999)</option>
            </select>
          </label>

          ${isZsa ? `
            <label class="sa-field">
              <span>Academic Grade (for Graduation Year)</span>
              <select id="saAddZsaGrade" name="AcademicGrade">
                ${["G6", "G7", "G8", "G9", "G10", "G11", "G12"].map((g) => `<option value="${g}" ${SA.addZsaGrade === g ? "selected" : ""}>${g} (graduating ${saGradYearForGrade(g, P().academicYear)})</option>`).join("")}
              </select>
            </label>
          ` : `
            <label class="sa-field">
              <span>Grade *</span>
              <select id="saAddGrade" name="Grade">
                ${grades.map((g) => `<option value="${esc(g)}" ${SA.addGrade === g ? "selected" : ""}>${esc(g)} (graduating ${saGradYearForGrade(g, P().academicYear)})</option>`).join("")}
              </select>
            </label>
          `}

          <label class="sa-field">
            <span>
              Student ID
              ${direct ? `<label style="font-weight:400;margin-left:8px;font-size:11.5px;cursor:pointer">
                <input type="checkbox" id="saAddManualId" ${SA.addManualId ? "checked" : ""}> Override manually
              </label>` : ""}
            </span>
            <input id="saAddIdInput" name="Title" value="${esc(nextInfo.id)}" ${direct && SA.addManualId ? "" : "readonly"} class="${direct && SA.addManualId ? "" : "sa-readonly"}">
          </label>

          <label class="sa-field">
            <span>Department</span>
            <input name="Department" value="${esc(isZsa ? "ZSA" : saDepartmentForGrade(SA.addGrade))}" readonly class="sa-readonly">
          </label>

          <label class="sa-field">
            <span>Full name *</span>
            <input name="FullName" id="saAddFullName" required placeholder="e.g. Seoyeon Lee">
          </label>
          <label class="sa-field">
            <span>Korean name (optional — for Korean bobaes)</span>
            <input name="KoreanName" placeholder="e.g. 이서연">
          </label>

          <label class="sa-field">
            <span>Called name (English / nickname)</span>
            <input name="CalledName" id="saAddCalledName" placeholder="e.g. Vivian">
          </label>
          <label class="sa-field">
            <span>Certificate name</span>
            <input name="CertificateName" placeholder="Leave blank to match full name">
          </label>

          <label class="sa-field">
            <span>Transport / Boarding</span>
            <input name="Transport" list="saTransportList" placeholder="Personal Trans, BUS 1, BUS 2, or Dorm">
          </label>
          <label class="sa-field">
            <span>Date of birth</span>
            <input name="DOB" type="date">
          </label>

          <label class="sa-field">
            <span>
              School email
              <span id="saEmailAutoTag" class="muted" style="font-weight:400;margin-left:6px;font-size:11.5px">(auto-generated)</span>
            </span>
            <input name="Email" id="saAddEmail" type="email" value="${esc(saSuggestStudentEmail({ studentId: nextInfo.id, gradYY: nextInfo.yy, gradYear: nextInfo.gradYear, fullName: "", calledName: "" }, S.students))}" placeholder="name2038@zhongshischool.org">
          </label>
          <label class="sa-field">
            <span>Joined semester</span>
            <input name="Joined" value="${esc(defaultJoined)}" placeholder="e.g. Fall 2026">
          </label>

          ${direct ? `
            <div class="sa-field" style="grid-column:1 / -1">
              <span>Bobae photo (optional — auto-renamed to <code>${esc(nextInfo.id)}.jpg</code>)</span>
              <div class="row" style="gap:12px;align-items:center;margin-top:4px">
                <div class="sa-photo-thumb-sm" id="saAddPhotoThumb">
                  ${SA.addPhotoPreview ? `<img src="${esc(SA.addPhotoPreview)}" alt="">` : `<span class="muted">No photo</span>`}
                </div>
                <div>
                  <input type="file" id="saAddPhotoFile" accept="image/jpeg,image/png,image/webp">
                  <div class="muted" style="font-size:12px;margin-top:4px">JPG or PNG. You can also upload or replace the photo later in Directory.</div>
                </div>
              </div>
            </div>
          ` : `
            <label class="sa-field" style="grid-column:1 / -1">
              <span>Note for Administration (optional)</span>
              <input name="RequestNote" placeholder="e.g. Starts Monday, transfer student">
            </label>
          `}

          <div class="sa-form-actions">
            <button type="submit" class="btn primary" id="saCreateBtn">${direct ? "Create Bobae in SharePoint" : "Submit New Bobae"}</button>
            <span class="muted" style="font-size:12.5px">${direct
              ? "Re-checks live SharePoint IDs right before saving so concurrent admins never duplicate an ID."
              : "Queued for Administration confirmation. Photo can be added once the record is confirmed."}</span>
          </div>
        </div>
      </form>
    </section>
  `;

  let emailEditedManually = false;
  const emailInp = $("#saAddEmail", body);
  const emailTag = $("#saEmailAutoTag", body);
  const fullInp = $("#saAddFullName", body);
  const calledInp = $("#saAddCalledName", body);
  const idInp = $("#saAddIdInput", body);

  const refreshAutoEmail = () => {
    if (emailEditedManually || !emailInp) return;
    const suggestion = saSuggestStudentEmail({
      studentId: (idInp && idInp.value) || nextInfo.id,
      gradYY: nextInfo.yy,
      gradYear: nextInfo.gradYear,
      fullName: fullInp ? fullInp.value : "",
      calledName: calledInp ? calledInp.value : "",
    }, S.students);
    emailInp.value = suggestion;
    if (emailTag) emailTag.textContent = suggestion ? "(auto-generated)" : "(auto-fills from name)";
  };

  if (fullInp) fullInp.oninput = refreshAutoEmail;
  if (calledInp) calledInp.oninput = refreshAutoEmail;
  if (idInp) idInp.oninput = refreshAutoEmail;
  if (emailInp) {
    emailInp.oninput = () => {
      emailEditedManually = emailInp.value.trim().length > 0;
      if (emailTag) emailTag.textContent = emailEditedManually ? "(custom)" : "(auto-generated)";
    };
  }
  refreshAutoEmail();

  const newM365Btn = $("#saNewExportM365", body);
  if (newM365Btn && SA.lastCreated) {
    newM365Btn.onclick = () => saExportM365Csv([{ f: SA.lastCreated }], SA.lastCreated.Title || "");
  }
  const dismissCreated = $("#saDismissCreated", body);
  if (dismissCreated) {
    dismissCreated.onclick = () => { SA.lastCreated = null; saRenderAddForm(body, rootMain); };
  }

  $("#saAddProgram", body).onchange = (e) => {
    SA.addProgram = e.target.value;
    saRenderAddForm(body, rootMain);
  };
  const gSel = $("#saAddGrade", body);
  if (gSel) gSel.onchange = (e) => { SA.addGrade = e.target.value; saRenderAddForm(body, rootMain); };
  const zSel = $("#saAddZsaGrade", body);
  if (zSel) zSel.onchange = (e) => { SA.addZsaGrade = e.target.value; saRenderAddForm(body, rootMain); };

  const manualCb = $("#saAddManualId", body);
  if (manualCb) {
    manualCb.onchange = (e) => {
      SA.addManualId = e.target.checked;
      const inp = $("#saAddIdInput", body);
      inp.readOnly = !SA.addManualId;
      inp.classList.toggle("sa-readonly", !SA.addManualId);
      if (!SA.addManualId) inp.value = nextInfo.id;
      refreshAutoEmail();
    };
  }

  const photoInp = $("#saAddPhotoFile", body);
  if (photoInp) {
    photoInp.onchange = (e) => {
      const f = e.target.files && e.target.files[0];
      if (SA.addPhotoPreview) { try { URL.revokeObjectURL(SA.addPhotoPreview); } catch (_) {} }
      SA.addPhotoFile = f || null;
      SA.addPhotoPreview = f ? URL.createObjectURL(f) : "";
      const thumb = $("#saAddPhotoThumb", body);
      if (thumb) thumb.innerHTML = SA.addPhotoPreview ? `<img src="${esc(SA.addPhotoPreview)}" alt="">` : `<span class="muted">No photo</span>`;
    };
  }

  $("#saAddForm", body).onsubmit = async (e) => {
    e.preventDefault();
    const btn = $("#saCreateBtn", body);
    const fd = new FormData(e.target);
    const fullName = String(fd.get("FullName") || "").trim();
    if (!fullName) {
      flash("error", "Full name is required.");
      return;
    }

    const grade = isZsa ? "ZSA" : SA.addGrade;
    if (!direct) {
      btn.disabled = true;
      btn.textContent = "Submitting…";
      try {
        const fields = {
          FullName: fullName,
          CalledName: String(fd.get("CalledName") || "").trim(),
          CertificateName: String(fd.get("CertificateName") || "").trim() || fullName,
          Grade: grade,
          Department: isZsa ? "ZSA" : saDepartmentForGrade(grade),
          Email: lc(String(fd.get("Email") || "").trim()),
          Joined: String(fd.get("Joined") || "").trim() || defaultJoined,
          Status: "Active",
          ...(String(fd.get("DOB") || "").trim() ? { DOB: String(fd.get("DOB") || "").trim() } : {}),
          ...(String(fd.get("KoreanName") || "").trim() ? { KoreanName: String(fd.get("KoreanName") || "").trim() } : {}),
          ...(String(fd.get("Transport") || "").trim() ? { Transport: String(fd.get("Transport") || "").trim() } : {}),
        };
        const note = String(fd.get("RequestNote") || "").trim();
        await saSubmitRequest({
          type: "add",
          student: null,
          fields,
          note,
          addMeta: { isZsa, academicGrade: SA.addZsaGrade },
        });
        flash("ok", `Submitted ${fields.FullName} (${fields.Grade}) for Administration confirmation.`);
        viewStudentAdmin(rootMain);
      } catch (err) {
        flash("error", err.message || "Could not submit request.");
        btn.disabled = false;
        btn.textContent = "Submit New Bobae";
      }
      return;
    }

    btn.disabled = true;
    btn.textContent = "Checking live IDs…";

    try {
      const live = await readList(L.students);
      S.students = live;

      const freshNext = saComputeNextId(live, {
        isZsa,
        grade,
        academicGrade: SA.addZsaGrade,
        academicYear: P().academicYear,
      });

      const finalId = SA.addManualId
        ? String(fd.get("Title") || "").trim().toUpperCase()
        : freshNext.id;

      if (!finalId) throw new Error("Student ID cannot be empty.");
      if (live.some((s) => lc(s.f.Title) === lc(finalId))) {
        throw new Error(`Student ID ${finalId} already exists in SharePoint. Please pick a different ID.`);
      }

      const fields = {
        Title: finalId,
        FullName: fullName,
        CalledName: String(fd.get("CalledName") || "").trim(),
        CertificateName: String(fd.get("CertificateName") || "").trim() || fullName,
        Grade: grade,
        Department: isZsa ? "ZSA" : saDepartmentForGrade(grade),
        Email: lc(String(fd.get("Email") || "").trim()),
        Joined: String(fd.get("Joined") || "").trim() || defaultJoined,
        Status: "Active",
        ...(String(fd.get("DOB") || "").trim() ? { DOB: String(fd.get("DOB") || "").trim() } : {}),
        ...(SA.hasKoreanCol && String(fd.get("KoreanName") || "").trim() ? { KoreanName: String(fd.get("KoreanName") || "").trim() } : {}),
        ...(SA.hasTransportCol && String(fd.get("Transport") || "").trim() ? { Transport: String(fd.get("Transport") || "").trim() } : {}),
      };

      btn.textContent = "Saving bobae…";
      await graph("POST", itemsUrl(L.students), { fields });

      let photoNote = "";
      if (SA.addPhotoFile) {
        btn.textContent = "Uploading photo…";
        try {
          const fname = await saUploadSinglePhoto(finalId, SA.addPhotoFile);
          photoNote = ` Photo saved as ${fname}.`;
        } catch (photoErr) {
          photoNote = ` (Bobae saved, but photo upload failed: ${photoErr.message})`;
        }
      }

      await saRefreshStudents();
      if (SA.addPhotoPreview) { try { URL.revokeObjectURL(SA.addPhotoPreview); } catch (_) {} }
      SA.addPhotoFile = null;
      SA.addPhotoPreview = "";
      SA.addManualId = false;

      SA.lastCreated = { ...fields };
      flash("ok", `Added ${fields.FullName} (${finalId}) to ${fields.Grade}.${photoNote}`);
      saRenderAddForm(body, rootMain);
    } catch (err) {
      flash("error", err.message || "Could not create bobae.");
      btn.disabled = false;
      btn.textContent = "Create Bobae in SharePoint";
    }
  };
}

// ════════════════════════════════════════════════════════════════
// 3. ADMINISTRATOR MASTER LIST (WHOLE-SCHOOL MATRIX)
// ════════════════════════════════════════════════════════════════
function saMasterGroups() {
  const grades = P().grades || [];
  const prim = grades.filter((g) => saDepartmentForGrade(g) === "Primary");
  const mid = grades.filter((g) => saDepartmentForGrade(g) === "Middle");
  const high = grades.filter((g) => saDepartmentForGrade(g) === "High");
  const zsa = grades.filter((g) => g === "ZSA");
  return [
    { label: "Primary", grades: prim },
    { label: "Middle", grades: mid },
    { label: "High", grades: high },
    ...(zsa.length ? [{ label: "ZSA", grades: zsa }] : []),
  ].filter((d) => d.grades.length > 0);
}

function saMasterCellLines(f) {
  const kr = String(f.KoreanName || "").trim();
  const full = String(f.FullName || "").trim();
  const called = String(f.CalledName || "").trim();
  if (kr) {
    // Korean bobae: Korean name on line 1 (e.g. 이서연), Called / English name on line 2 (e.g. Vivian)
    return { line1: kr, line2: called || full };
  }
  return {
    line1: full,
    line2: called && lc(called) !== lc(full) ? called : "",
  };
}

function saRenderMasterList(body) {
  const active = (S.students || []).filter((s) => s.f.Status !== "Withdrawn");
  const groups = saMasterGroups();
  const cols = groups.flatMap((g) => g.grades);
  const byGrade = {};
  for (const g of cols) {
    byGrade[g] = active
      .filter((s) => s.f.Grade === g)
      .sort((a, b) => String(a.f.FullName || "").localeCompare(String(b.f.FullName || "")));
  }
  const maxRows = Math.max(15, ...cols.map((g) => byGrade[g].length));
  const currentTerm = saCurrentTermJoined();
  const titleTerm = `${String(P().academicYear || "").slice(0, 4)} ${P().semester || "Fall"} Semester`;
  const joinedTerms = [...new Set([currentTerm, ...active.map((s) => String(s.f.Joined || "").trim()).filter(Boolean)])];

  body.innerHTML = `
    <div class="card sa-inline-ctl no-print" style="margin-bottom:14px">
      <div class="row" style="justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px">
        <div class="row" style="gap:10px;align-items:center;flex-wrap:wrap">
          <label class="row" style="gap:6px;font-size:13px">
            <span class="muted">Highlight new this semester:</span>
            <select id="saMasterHl">
              ${joinedTerms.map((t) => `<option value="${esc(t)}" ${SA.masterHighlight === t ? "selected" : ""}>${esc(t)}${t === currentTerm ? " (current semester)" : ""}</option>`).join("")}
              <option value="" ${SA.masterHighlight === "" ? "selected" : ""}>No highlight</option>
            </select>
          </label>
          ${SA.masterHighlight ? `<span class="sa-legend-dot"></span><span class="muted" style="font-size:12.5px">Joined ${esc(SA.masterHighlight)} (auto-updates each semester)</span>` : ""}
        </div>
        <div class="row" style="gap:8px">
          <button type="button" class="btn small" id="saMasterXlsx">Export Excel (.xlsx)</button>
          <button type="button" class="btn small primary" id="saMasterPrint">Print Master List (Landscape)</button>
        </div>
      </div>
    </div>

    <div class="sa-print-sheet sa-master-sheet">
      <div class="sa-master-banner">${esc(titleTerm)} (${active.length})</div>
      <div style="overflow-x:auto">
        <table class="sa-master-tbl">
          <thead>
            <tr>
              <th rowspan="2" class="sa-m-ver">${esc(saVerCode())}</th>
              ${groups.map((d) => {
                const divCount = d.grades.reduce((sum, g) => sum + byGrade[g].length, 0);
                return `<th colspan="${d.grades.length}" class="sa-m-div">${esc(d.label)} (${divCount})</th>`;
              }).join("")}
            </tr>
            <tr>
              ${cols.map((g) => `<th class="sa-m-grade">${esc(g)}</th>`).join("")}
            </tr>
            <tr class="sa-m-counts">
              <th>Number</th>
              ${cols.map((g) => `<th>${byGrade[g].length}</th>`).join("")}
            </tr>
          </thead>
          <tbody>
            ${Array.from({ length: maxRows }, (_, idx) => `
              <tr>
                <td class="sa-m-num">${idx + 1}</td>
                ${cols.map((g) => {
                  const st = byGrade[g][idx];
                  if (!st) return `<td class="sa-m-cell"></td>`;
                  const isNew = saMatchesHighlight(st.f.Joined, SA.masterHighlight);
                  const { line1, line2 } = saMasterCellLines(st.f);
                  return `
                    <td class="sa-m-cell ${isNew ? "sa-m-new" : ""}" title="${esc(st.f.Title)} · ${esc(st.f.FullName || "")} · Joined ${esc(st.f.Joined || "—")}${st.f.Transport ? ` · ${esc(st.f.Transport)}` : ""}">
                      <div class="sa-m-name">${esc(line1)}</div>
                      ${line2 ? `<div class="sa-m-called">${esc(line2)}</div>` : ""}
                    </td>
                  `;
                }).join("")}
              </tr>
            `).join("")}
          </tbody>
        </table>
      </div>
    </div>
  `;

  $("#saMasterHl", body).onchange = (e) => {
    SA.masterHighlight = e.target.value;
    saRenderMasterList(body);
  };
  $("#saMasterPrint", body).onclick = () => {
    document.body.classList.add("sa-printing-master");
    const cleanup = () => document.body.classList.remove("sa-printing-master");
    window.addEventListener("afterprint", cleanup, { once: true });
    window.print();
  };
  $("#saMasterXlsx", body).onclick = () => saExportMasterExcel(groups, cols, byGrade, maxRows, titleTerm, active.length);
}

async function saExportMasterExcel(groups, cols, byGrade, maxRows, titleTerm, totalActive) {
  try {
    await loadXlsx();
    const aoa = [];
    aoa.push([`${titleTerm} (${totalActive})`]);
    const divRow = [saVerCode()];
    for (const d of groups) {
      const cnt = d.grades.reduce((s, g) => s + byGrade[g].length, 0);
      divRow.push(`${d.label} (${cnt})`);
      for (let i = 1; i < d.grades.length; i++) divRow.push("");
    }
    aoa.push(divRow);
    aoa.push(["Grade", ...cols]);
    aoa.push(["Number", ...cols.map((g) => byGrade[g].length)]);
    for (let i = 0; i < maxRows; i++) {
      const r = [i + 1];
      for (const g of cols) {
        const st = byGrade[g][i];
        if (!st) { r.push(""); continue; }
        const { line1, line2 } = saMasterCellLines(st.f);
        r.push(line2 ? `${line1}\n${line2}` : line1);
      }
      aoa.push(r);
    }
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, "Master List");
    const stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `WZFS_Administrator_Master_List_${stamp}.xlsx`);
  } catch (err) {
    flash("error", err.message || "Could not export Administrator Master List.");
  }
}

// ════════════════════════════════════════════════════════════════
// 4. PRINTABLE BOBAE'S PICTURE LIST (A4 PHOTO BOOK)
// ════════════════════════════════════════════════════════════════
function saRenderPictureList(body) {
  const allGrades = P().grades || [];
  const active = (S.students || []).filter((s) => s.f.Status !== "Withdrawn");
  const gradesToShow = SA.picGrade === "ALL" ? allGrades : allGrades.filter((g) => g === SA.picGrade);
  const termShort = `${String(P().academicYear || "").slice(0, 4)} ${P().semester || "Fall"}`;
  const updatedDate = saFormatDateNice(new Date());

  body.innerHTML = `
    <div class="card sa-inline-ctl no-print" style="margin-bottom:14px">
      <div class="row" style="justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px">
        <div class="row" style="gap:10px;align-items:center;flex-wrap:wrap">
          <label class="row" style="gap:6px;font-size:13px">
            <span class="muted">Grade:</span>
            <select id="saPicGrade">
              <option value="ALL" ${SA.picGrade === "ALL" ? "selected" : ""}>All grades (full photo book · ${allGrades.length} pages)</option>
              ${allGrades.map((g) => `<option value="${esc(g)}" ${SA.picGrade === g ? "selected" : ""}>${esc(g)} (${active.filter((s) => s.f.Grade === g).length} bobaes)</option>`).join("")}
            </select>
          </label>
          <span class="muted" style="font-size:12.5px">One A4 page per grade · 6-column grid</span>
        </div>
        <button type="button" class="btn small primary" id="saPicPrint">Print Picture List (A4)</button>
      </div>
    </div>

    <div class="sa-pic-book">
      ${gradesToShow.map((g, pageIdx) => {
        const list = active
          .filter((s) => s.f.Grade === g)
          .sort((a, b) => String(a.f.CalledName || a.f.FullName || "").localeCompare(String(b.f.CalledName || b.f.FullName || "")));
        const adv = (P().advisors && P().advisors[g]) || {};
        const advLine = adv.name ? `${g} / ${adv.name}` : g;
        const coLine = adv.co ? `(Co-advisor: ${adv.co})` : "";
        const missingCnt = list.filter((s) => !S.photos[s.f.Title]).length;
        // Pad grid to complete 6-column rows (minimum 1 row; add an "End of list" cell right after last bobae)
        const cells = [...list, { __end: true }];
        const totalSlots = Math.max(6, Math.ceil(cells.length / 6) * 6);
        while (cells.length < totalSlots) cells.push(null);

        return `
          <article class="sa-pic-page">
            <div class="sa-pic-top">
              <div>
                <div>${esc(termShort)} Total: ${active.length}</div>
                <div>BOD: mm/dd/yyyy</div>
              </div>
              <div style="text-align:right">Most-updated on ${esc(updatedDate)}</div>
            </div>

            <div class="sa-pic-heading">
              <h2>${esc(advLine)}</h2>
              ${coLine ? `<div class="sa-pic-co">${esc(coLine)}</div>` : ""}
            </div>

            <div class="sa-pic-meta">
              <span>Class size: ${list.length}</span>
              ${missingCnt ? `<span class="no-print muted" style="font-size:11.5px">${missingCnt} missing photo${missingCnt === 1 ? "" : "s"}</span>` : ""}
            </div>

            <div class="sa-pic-grid">
              ${cells.map((item) => {
                if (!item) return `<div class="sa-pic-cell sa-pic-blank"></div>`;
                if (item.__end) return `<div class="sa-pic-cell sa-pic-end">End of list</div>`;
                const f = item.f;
                const url = S.photos[f.Title];
                const dob = saFormatDobMmDdYyyy(f.DOB);
                return `
                  <div class="sa-pic-cell">
                    <div class="sa-pic-imgwrap">
                      ${url
                        ? `<img src="${esc(url)}" alt="${esc(f.FullName || "")}">`
                        : `<div class="sa-pic-placeholder">${esc((f.CalledName || f.FullName || "?").slice(0, 1))}</div>`}
                    </div>
                    <div class="sa-pic-info">
                      <div class="sa-pic-called">${esc(f.CalledName || f.FullName || "")}</div>
                      <div class="sa-pic-full">${esc((f.FullName || "").toUpperCase())}</div>
                      ${dob ? `<div class="sa-pic-dob">${esc(dob)}</div>` : ""}
                      ${f.Transport ? `<div class="sa-pic-trans">${esc(f.Transport)}</div>` : ""}
                      <div class="sa-pic-sid">${esc(f.Title || "")}</div>
                    </div>
                  </div>
                `;
              }).join("")}
            </div>
            <div class="sa-pic-foot">${pageIdx + 1}</div>
          </article>
        `;
      }).join("")}
    </div>
  `;

  $("#saPicGrade", body).onchange = (e) => {
    SA.picGrade = e.target.value;
    saRenderPictureList(body);
  };
  $("#saPicPrint", body).onclick = () => {
    document.body.classList.add("sa-printing-pics");
    const cleanup = () => document.body.classList.remove("sa-printing-pics");
    window.addEventListener("afterprint", cleanup, { once: true });
    window.print();
  };
}

// ════════════════════════════════════════════════════════════════
// 5. YEAR-END GRADE PROMOTION TOOL (PREVIEW FIRST)
// ════════════════════════════════════════════════════════════════
function saEnsurePromoPlan() {
  const active = saSortedStudents((S.students || []).filter((s) => s.f.Status !== "Withdrawn"));
  if (!SA.promoPlan) SA.promoPlan = new Map();
  const activeIds = new Set(active.map((s) => s.id));
  for (const id of SA.promoPlan.keys()) {
    if (!activeIds.has(id)) SA.promoPlan.delete(id);
  }
  for (const st of active) {
    if (!SA.promoPlan.has(st.id)) {
      const next = saNextGradeDefault(st.f.Grade);
      SA.promoPlan.set(st.id, {
        include: next !== st.f.Grade,
        target: next,
      });
    }
  }
  return active;
}

function saRenderPromote(body, rootMain) {
  const active = saEnsurePromoPlan();
  const allGrades = P().grades || [];
  const filtered = SA.promoGradeFilter === "ALL" ? active : active.filter((s) => s.f.Grade === SA.promoGradeFilter);

  let cntPromote = 0, cntGrad = 0, cntStay = 0;
  for (const st of active) {
    const p = SA.promoPlan.get(st.id);
    if (!p || !p.include || p.target === st.f.Grade) cntStay++;
    else if (p.target === "__GRADUATED__") cntGrad++;
    else cntPromote++;
  }
  const totalChanging = cntPromote + cntGrad;
  const confirmReady = SA.promoConfirm.trim().toUpperCase() === "PROMOTE" && totalChanging > 0;

  body.innerHTML = `
    <section class="card" style="margin-bottom:14px">
      <h2 style="margin:0 0 6px">End-of-Year Grade Promotion</h2>
      <p class="muted" style="margin:0 0 12px;font-size:13.5px;line-height:1.5">
        Use this <b>only between academic years</b> (after Spring report cards are finished).
        Every Student ID stays permanent — only <b>Grade</b>, <b>Department</b>, and (for graduating G12) <b>Status</b> are updated in SharePoint.
        For G8 bobaes, you can split each bobae into <b>G9-1</b> or <b>G9-2</b> below before applying.
      </p>

      <div class="sa-promo-stats">
        <div class="sa-promo-stat"><b>${cntPromote}</b><span>Moving up a grade</span></div>
        <div class="sa-promo-stat"><b>${cntGrad}</b><span>G12 Graduating → Withdrawn</span></div>
        <div class="sa-promo-stat"><b>${cntStay}</b><span>Staying / skipped</span></div>
      </div>

      <div class="row sa-inline-ctl" style="justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;margin-top:12px">
        <div class="row" style="gap:8px;align-items:center">
          <span class="muted" style="font-size:13px">Filter current grade:</span>
          <select id="saPromoFilter">
            <option value="ALL" ${SA.promoGradeFilter === "ALL" ? "selected" : ""}>All active grades (${active.length})</option>
            ${allGrades.map((g) => `<option value="${esc(g)}" ${SA.promoGradeFilter === g ? "selected" : ""}>${esc(g)} (${active.filter((s) => s.f.Grade === g).length})</option>`).join("")}
          </select>
        </div>
        <button type="button" class="btn small" id="saPromoReset">Reset defaults</button>
      </div>
    </section>

    <section class="card" style="padding:0;overflow:hidden;margin-bottom:14px">
      <div style="overflow-x:auto">
        <table class="sa-table sa-compact">
          <thead>
            <tr>
              <th style="width:44px">Apply</th>
              <th>Student ID</th>
              <th>Bobae</th>
              <th>Current Grade</th>
              <th>Next Year Assignment</th>
              <th>Next Dept</th>
            </tr>
          </thead>
          <tbody>
            ${filtered.map((st) => {
              const f = st.f;
              const plan = SA.promoPlan.get(st.id);
              const isGrad = plan.target === "__GRADUATED__";
              const unchanged = !plan.include || plan.target === f.Grade;
              const nextDept = isGrad ? "Graduated" : saDepartmentForGrade(plan.target);
              return `
                <tr class="${unchanged ? "sa-row-muted" : ""}">
                  <td><input type="checkbox" data-promo-chk="${esc(st.id)}" ${plan.include ? "checked" : ""}></td>
                  <td><code class="sa-id">${esc(f.Title)}</code></td>
                  <td><b>${esc(f.FullName)}</b>${f.CalledName ? ` <span class="muted">(${esc(f.CalledName)})</span>` : ""}</td>
                  <td><span class="badge">${esc(f.Grade)}</span></td>
                  <td>
                    <select data-promo-sel="${esc(st.id)}">
                      ${allGrades.map((g) => `<option value="${esc(g)}" ${plan.target === g ? "selected" : ""}>${esc(g)}${g === f.Grade ? " (stay)" : ""}</option>`).join("")}
                      <option value="__GRADUATED__" ${isGrad ? "selected" : ""}>Graduated → Withdrawn</option>
                    </select>
                  </td>
                  <td style="font-size:13px">${isGrad ? `<span class="badge warn">Withdrawn</span>` : esc(nextDept || "—")}</td>
                </tr>
              `;
            }).join("")}
          </tbody>
        </table>
      </div>
    </section>

    <section class="card">
      <div class="row" style="justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px">
        <div class="row" style="gap:10px;align-items:center;flex-wrap:wrap">
          <label style="font-size:13px">Type <code>PROMOTE</code> to unlock:</label>
          <input id="saPromoConfirm" value="${esc(SA.promoConfirm)}" placeholder="PROMOTE" style="width:130px;text-transform:uppercase">
        </div>
        <button type="button" class="btn primary" id="saRunPromote" ${confirmReady ? "" : "disabled"}>
          Apply promotion (${totalChanging} bobae${totalChanging === 1 ? "" : "s"})
        </button>
      </div>
      <div id="saPromoLog" class="muted" style="font-size:13px;margin-top:8px"></div>
    </section>
  `;

  $("#saPromoFilter", body).onchange = (e) => {
    SA.promoGradeFilter = e.target.value;
    saRenderPromote(body, rootMain);
  };
  $("#saPromoReset", body).onclick = () => {
    SA.promoPlan = null;
    SA.promoConfirm = "";
    saRenderPromote(body, rootMain);
  };

  $$("[data-promo-chk]", body).forEach((cb) => {
    cb.onchange = () => {
      const p = SA.promoPlan.get(cb.dataset.promoChk);
      if (p) p.include = cb.checked;
      saRenderPromote(body, rootMain);
    };
  });

  $$("[data-promo-sel]", body).forEach((sel) => {
    sel.onchange = () => {
      const st = active.find((s) => s.id === sel.dataset.promoSel);
      const p = SA.promoPlan.get(sel.dataset.promoSel);
      if (p && st) {
        p.target = sel.value;
        p.include = sel.value !== st.f.Grade;
      }
      saRenderPromote(body, rootMain);
    };
  });

  const confirmInput = $("#saPromoConfirm", body);
  confirmInput.oninput = () => {
    SA.promoConfirm = confirmInput.value;
    const runBtn = $("#saRunPromote", body);
    if (runBtn) runBtn.disabled = !(SA.promoConfirm.trim().toUpperCase() === "PROMOTE" && totalChanging > 0);
  };

  $("#saRunPromote", body).onclick = async () => {
    if (SA.promoConfirm.trim().toUpperCase() !== "PROMOTE") return;
    const runBtn = $("#saRunPromote", body);
    const log = $("#saPromoLog", body);

    const reqs = [];
    for (const st of active) {
      const p = SA.promoPlan.get(st.id);
      if (!p || !p.include || p.target === st.f.Grade) continue;
      if (p.target === "__GRADUATED__") {
        reqs.push({
          method: "PATCH",
          url: `${itemsUrl(L.students)}/${st.id}/fields`,
          body: { Status: "Withdrawn" },
        });
      } else {
        reqs.push({
          method: "PATCH",
          url: `${itemsUrl(L.students)}/${st.id}/fields`,
          body: { Grade: p.target, Department: saDepartmentForGrade(p.target) },
        });
      }
    }

    if (!reqs.length) {
      flash("warn", "No grade changes selected.");
      return;
    }

    runBtn.disabled = true;
    runBtn.textContent = "Promoting…";
    log.textContent = `Updating ${reqs.length} bobae records in SharePoint…`;

    try {
      const res = await batch(reqs);
      const failed = batchFailures(res);
      await saRefreshStudents();
      SA.promoPlan = null;
      SA.promoConfirm = "";
      if (failed.length) {
        flash("warn", `Promotion finished: ${reqs.length - failed.length} updated, ${failed.length} failed.`);
      } else {
        flash("ok", `Grade promotion complete: ${reqs.length} bobaes updated in SharePoint.`);
      }
      saRenderPromote(body, rootMain);
    } catch (err) {
      flash("error", err.message || "Grade promotion failed.");
      log.textContent = err.message || "Error";
      runBtn.disabled = false;
      runBtn.textContent = `Apply promotion (${reqs.length})`;
    }
  };
}

// ════════════════════════════════════════════════════════════════
// 6. PENDING CONFIRMATIONS & ADMIN APPROVALS
// ════════════════════════════════════════════════════════════════
function saActionLabel(req) {
  if (req.type === "add") return { text: "Add new bobae", cls: "info" };
  if (req.type === "status") {
    return req.fields && req.fields.Status === "Withdrawn"
      ? { text: "Mark left (Withdrawn)", cls: "warn" }
      : { text: "Restore to Active", cls: "ok" };
  }
  return { text: "Edit bobae details", cls: "" };
}

function saRenderApprovals(body, rootMain) {
  const direct = saIsDirect();
  const list = direct ? (SA.requests || []) : saMyRequests();
  const pending = list.filter((r) => r.status === "pending");
  const resolved = list.filter((r) => r.status !== "pending");

  body.innerHTML = `
    <section class="card" style="margin-bottom:14px">
      <div class="row" style="justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px">
        <div>
          <h2 style="margin:0 0 4px">${direct ? "Pending Administration Approvals" : "Submitted Changes"}</h2>
          <p class="muted" style="margin:0;font-size:13px">
            ${direct
              ? "Review and double-check additions, withdrawals, and profile updates before they update the live SharePoint roster."
              : "Changes you submit appear here until confirmed by Administration."}
          </p>
        </div>
        <button type="button" class="btn small" id="saReloadReqs">Check for updates</button>
      </div>
    </section>

    ${pending.length ? pending.map((req) => {
      const tag = saActionLabel(req);
      const diffs = saDiffRows(req);
      const estId = req.type === "add"
        ? saComputeNextId(S.students || [], {
            isZsa: Boolean((req.addMeta && req.addMeta.isZsa) || req.grade === "ZSA"),
            grade: req.grade || "G1",
            academicGrade: (req.addMeta && req.addMeta.academicGrade) || "G10",
            academicYear: P().academicYear,
          }).id
        : req.studentId;
      return `
        <section class="card" style="margin-bottom:12px">
          <div class="row" style="justify-content:space-between;align-items:flex-start;flex-wrap:wrap;gap:10px;margin-bottom:10px">
            <div>
              <div class="row" style="gap:8px;align-items:center;flex-wrap:wrap">
                <span class="badge ${tag.cls}">${esc(tag.text)}</span>
                <b>${esc(req.studentName || (req.fields && req.fields.FullName) || "Bobae")}</b>
                ${req.grade ? `<span class="badge">${esc(req.grade)}</span>` : ""}
                ${estId ? `<code class="sa-id">${esc(estId)}${req.type === "add" ? " (auto)" : ""}</code>` : ""}
              </div>
              <div class="muted" style="font-size:12.5px;margin-top:4px">
                Requested by <b>${esc(req.requestedByName || req.requestedBy)}</b> · ${esc(saFormatStamp(req.requestedAt))}
                ${req.note ? ` · Note: <i>“${esc(req.note)}”</i>` : ""}
              </div>
            </div>
            <div class="row" style="gap:8px;flex-wrap:wrap">
              ${direct ? `
                <button type="button" class="btn small primary" data-sa-approve="${esc(req.id)}">Approve &amp; Apply</button>
                <button type="button" class="btn small sa-btn-danger" data-sa-decline="${esc(req.id)}">Decline</button>
              ` : `
                <span class="badge warn">Pending confirmation</span>
                <button type="button" class="btn small" data-sa-cancel="${esc(req.id)}">Cancel</button>
              `}
            </div>
          </div>
          ${diffs.length ? `
            <table class="sa-table sa-compact">
              <thead>
                <tr>
                  <th style="width:160px">Field</th>
                  ${req.type === "add" ? `<th>Value</th>` : `<th>Current</th><th>Requested</th>`}
                </tr>
              </thead>
              <tbody>
                ${diffs.map((d) => req.type === "add"
                  ? `<tr><td class="muted">${esc(d.label)}</td><td><b>${esc(d.newVal)}</b></td></tr>`
                  : `<tr><td class="muted">${esc(d.label)}</td><td>${esc(d.oldVal)}</td><td><b>${esc(d.newVal)}</b></td></tr>`).join("")}
              </tbody>
            </table>
          ` : `<div class="muted" style="font-size:13px">No field changes detected.</div>`}
        </section>
      `;
    }).join("") : `
      <section class="card" style="margin-bottom:14px">
        <p class="muted" style="margin:0;font-size:13.5px">${direct ? "No pending requests right now. All roster submissions are up to date." : "You have no pending changes right now."}</p>
      </section>
    `}

    ${resolved.length ? `
      <section class="card">
        <details>
          <summary style="cursor:pointer;font-weight:600;font-size:13.5px">Recent decisions (${resolved.length})</summary>
          <div style="overflow-x:auto;margin-top:10px">
            <table class="sa-table sa-compact">
              <thead><tr><th>Action</th><th>Bobae</th><th>Requested by</th><th>Outcome</th><th>Reviewed by</th></tr></thead>
              <tbody>
                ${resolved.map((r) => {
                  const tag = saActionLabel(r);
                  const stCls = r.status === "approved" ? "ok" : r.status === "declined" ? "warn" : "";
                  const stTxt = r.status === "approved" ? `Confirmed${r.assignedId ? ` · ${r.assignedId}` : ""}` : r.status === "declined" ? "Declined" : "Cancelled";
                  return `
                    <tr>
                      <td>${esc(tag.text)}</td>
                      <td><b>${esc(r.studentName || (r.fields && r.fields.FullName) || "—")}</b> ${r.grade ? `<span class="muted">(${esc(r.grade)})</span>` : ""}</td>
                      <td>${esc(r.requestedByName || r.requestedBy)}<div class="muted" style="font-size:11.5px">${esc(saFormatStamp(r.requestedAt))}</div></td>
                      <td><span class="badge ${stCls}">${esc(stTxt)}</span>${r.declineReason ? `<div class="muted" style="font-size:11.5px">${esc(r.declineReason)}</div>` : ""}</td>
                      <td>${esc(r.resolvedByName || "—")}<div class="muted" style="font-size:11.5px">${esc(saFormatStamp(r.resolvedAt))}</div></td>
                    </tr>
                  `;
                }).join("")}
              </tbody>
            </table>
          </div>
        </details>
      </section>
    ` : ""}
  `;

  $("#saReloadReqs", body).onclick = async () => {
    await saLoadRequests();
    viewStudentAdmin(rootMain);
  };

  $$("[data-sa-approve]", body).forEach((btn) => {
    btn.onclick = async () => {
      const id = btn.dataset.saApprove;
      btn.disabled = true;
      btn.textContent = "Applying…";
      try {
        const { req, assignedId } = await saApproveRequest(id);
        flash("ok", `Confirmed & applied: ${req.studentName || (req.fields && req.fields.FullName)} (${assignedId}).`);
        viewStudentAdmin(rootMain);
      } catch (err) {
        flash("error", err.message || "Could not apply request.");
        btn.disabled = false;
        btn.textContent = "Approve & Apply";
      }
    };
  });

  $$("[data-sa-decline]", body).forEach((btn) => {
    btn.onclick = async () => {
      const id = btn.dataset.saDecline;
      btn.disabled = true;
      btn.textContent = "Declining…";
      try {
        await saDeclineRequest(id, "");
        flash("ok", "Request declined.");
        viewStudentAdmin(rootMain);
      } catch (err) {
        flash("error", err.message || "Could not decline request.");
        btn.disabled = false;
        btn.textContent = "Decline";
      }
    };
  });

  $$("[data-sa-cancel]", body).forEach((btn) => {
    btn.onclick = async () => {
      const id = btn.dataset.saCancel;
      btn.disabled = true;
      btn.textContent = "Cancelling…";
      try {
        await saCancelRequest(id);
        flash("ok", "Request cancelled.");
        viewStudentAdmin(rootMain);
      } catch (err) {
        flash("error", err.message || "Could not cancel request.");
        btn.disabled = false;
        btn.textContent = "Cancel";
      }
    };
  });
}
