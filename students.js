/* ════════════════════════════════════════════════════════════════
   WZFS Student Administration Studio (students.js)
   Lazy-loaded ONLY when an authorized admin (ICT / Report Team:
   Glen, Keating, Ryan, Peter, Andy) opens the "Bobaes" tab.
   Zero footprint and zero API calls for teachers, advisors,
   principals, and bobaes.
   ════════════════════════════════════════════════════════════════ */

const SA_TRANSPORT_PRESETS = ["Personal Trans", "School Bus", "Dorm"];

const SA = {
  subTab: "directory",       // "directory" | "add" | "master" | "pictures" | "promote"
  q: "",
  grade: "ALL",
  status: "Active",          // "Active" | "Withdrawn" | "ALL"
  program: "ALL",            // "ALL" | "WZFS" | "ZSA"
  transport: "ALL",          // "ALL" | "Personal Trans" | "School Bus" | "Dorm" | "__NONE__"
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

function saTransportDatalistHtml() {
  return `<datalist id="saTransportList">${SA_TRANSPORT_PRESETS.map((v) => `<option value="${esc(v)}"></option>`).join("")}</datalist>`;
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

  const tabs = [
    ["directory", "Directory & Photos"],
    ["add", "+ Add Bobae"],
    ["master", "Administrator Master List"],
    ["pictures", "Picture List"],
    ["promote", "Promote Grades"],
  ];

  main.innerHTML = `
    <div class="sa-wrap">
      ${saTransportDatalistHtml()}
      <div class="sa-head no-print">
        <div>
          <h1 style="margin:0 0 4px">Bobae Administration</h1>
          <p class="muted" style="margin:0">
            Manage the live SharePoint roster, student IDs, photos, Administrator Master List, and year-end promotions.
            <span class="badge info" style="margin-left:6px">${esc(termLabel())}</span>
          </p>
        </div>
        <div class="row" style="gap:8px">
          <button class="btn small" id="saRefreshBtn">Refresh from SharePoint</button>
        </div>
      </div>

      <div id="saColNotice" class="no-print"></div>
      <div id="flash" class="no-print"></div>

      <div class="sa-subtabs no-print" role="tablist">
        ${tabs.map(([k, label]) => `<button type="button" class="sa-subtab ${SA.subTab === k ? "active" : ""}" data-sa-tab="${k}">${esc(label)}</button>`).join("")}
      </div>

      <div id="saBody"></div>
    </div>
  `;

  saRenderColBanner(main);
  if (!SA.colsChecked) saCheckExtraColumns(main);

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
      await Promise.all([saRefreshStudents(), loadPhotos()]);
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
  else if (SA.subTab === "promote") saRenderPromote(body, main);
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
          ${SA_TRANSPORT_PRESETS.map((t) => `<option value="${esc(t)}" ${SA.transport === t ? "selected" : ""}>${esc(t)}</option>`).join("")}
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
          <button type="button" class="btn small" id="saExportRoster">Export Excel (.xlsx)</button>
          <button type="button" class="btn small primary" id="saGoAdd">+ Add Bobae</button>
        </div>
      </div>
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
              return `
                <tr class="${isEditing ? "sa-row-active" : ""} ${isWithdrawn ? "sa-row-muted" : ""}">
                  <td>${photo(f.Title, 34)}</td>
                  <td><code class="sa-id">${esc(f.Title)}</code></td>
                  <td>
                    <div style="font-weight:600">
                      ${esc(f.FullName || "—")}${f.KoreanName ? ` · <span>${esc(f.KoreanName)}</span>` : ""}${f.CalledName && lc(f.CalledName) !== lc(f.FullName) ? ` <span class="muted" style="font-weight:400">(${esc(f.CalledName)})</span>` : ""}
                    </div>
                    <div class="muted" style="font-size:12px">${esc(f.Email || "No email")}${f.DOB ? ` · DOB ${esc(saFormatDobMmDdYyyy(f.DOB))}` : ""}</div>
                  </td>
                  <td><span class="badge">${esc(f.Grade || "—")}</span></td>
                  <td style="white-space:nowrap;font-size:13px">${f.Transport ? `<span class="badge">${esc(f.Transport)}</span>` : `<span class="muted">—</span>`}</td>
                  <td style="white-space:nowrap;font-size:13px">${esc(f.Joined || "—")}</td>
                  <td><span class="badge ${isWithdrawn ? "warn" : "ok"}">${isWithdrawn ? "Withdrawn" : "Active"}</span></td>
                  <td style="text-align:right;white-space:nowrap">
                    <div class="row" style="justify-content:flex-end;gap:6px">
                      <button type="button" class="btn small" data-sa-edit="${esc(s.id)}">${isEditing ? "Close" : "Edit / Photo"}</button>
                      ${isWithdrawn
                        ? `<button type="button" class="btn small" data-sa-restore="${esc(s.id)}">Restore</button>`
                        : confirmingLeave
                          ? `<button type="button" class="btn small sa-btn-danger-solid" data-sa-leave-confirm="${esc(s.id)}">Confirm left</button><button type="button" class="btn small" data-sa-leave-cancel="${esc(s.id)}">Cancel</button>`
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
  $("#saToggleRecent", body).onclick = async () => {
    SA.showRecent = !SA.showRecent;
    saRenderDirectory(body, rootMain);
  };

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

  // Direct inline Mark Left / Restore buttons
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
      btn.textContent = "Saving…";
      try {
        await graph("PATCH", `${itemsUrl(L.students)}/${st.id}/fields`, { Status: "Withdrawn" });
        await saRefreshStudents();
        SA.confirmLeaveId = null;
        if (SA.editId === st.id) SA.editId = null;
        flash("ok", `${st.f.FullName} (${st.f.Title}) marked as Withdrawn. Removed from active lists while preserving history.`);
        saRenderDirectory(body, rootMain);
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
      btn.textContent = "Restoring…";
      try {
        await graph("PATCH", `${itemsUrl(L.students)}/${st.id}/fields`, { Status: "Active" });
        await saRefreshStudents();
        flash("ok", `${st.f.FullName} (${st.f.Title}) restored to Active.`);
        saRenderDirectory(body, rootMain);
      } catch (err) {
        flash("error", err.message || "Could not restore bobae.");
        saRenderDirectory(body, rootMain);
      }
    };
  });

  if (editing) saBindEditorEvents(editing, body, rootMain);
}

function saEditorCardHtml(item) {
  const f = item.f;
  const isWithdrawn = f.Status === "Withdrawn";
  const photoUrl = S.photos[f.Title];
  const grades = P().grades || [];
  return `
    <section class="card sa-editor no-print" style="margin-bottom:16px">
      <div class="row" style="justify-content:space-between;align-items:flex-start;margin-bottom:14px;gap:12px">
        <div>
          <h2 style="margin:0 0 2px">${esc(f.FullName || f.Title)}</h2>
          <p class="muted" style="margin:0;font-size:13px">
            ID: <code>${esc(f.Title)}</code> · ${esc(f.Grade || "—")} · Last updated ${esc(saFormatStamp(item.modified))}
          </p>
        </div>
        <button type="button" class="btn small" id="saCloseEdit">Close</button>
      </div>

      <div class="sa-edit-grid">
        <div class="sa-photo-col">
          <div class="sa-photo-box" id="saEditPhotoPreview">
            ${photoUrl
              ? `<img src="${esc(photoUrl)}" alt="${esc(f.FullName || "")}">`
              : `<div class="sa-photo-empty">${esc((f.CalledName || f.FullName || "?").slice(0, 1))}</div>`}
          </div>
          <label class="btn small primary" style="width:100%;text-align:center;cursor:pointer;margin-top:10px">
            <span id="saPhotoUploadLbl">${photoUrl ? "Replace photo" : "Upload photo"}</span>
            <input type="file" id="saSinglePhoto" accept="image/jpeg,image/png,image/webp" hidden>
          </label>
          <p class="muted" style="font-size:11.5px;margin:6px 0 0;line-height:1.4;text-align:center">
            Auto-saved as <code>${esc(f.Title)}.jpg</code> in SharePoint Student Photos.
          </p>
          <div id="saPhotoMsg" style="font-size:12px;margin-top:6px;text-align:center"></div>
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

          <div class="sa-form-actions">
            <button type="submit" class="btn primary" id="saSaveEditBtn">Save changes</button>
            <button type="button" class="btn ${isWithdrawn ? "" : "sa-btn-danger"}" id="saToggleStatusBtn">${isWithdrawn ? "Restore to Active" : "Mark left (Withdrawn)"}</button>
            <span class="muted" style="font-size:12px">Records are never deleted so past report cards and transcripts remain intact.</span>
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

  // Instant single photo upload
  const fileInput = $("#saSinglePhoto", body);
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
      // Refresh table thumbnail too
      setTimeout(() => saRenderDirectory(body, rootMain), 400);
    } catch (err) {
      lbl.textContent = "Upload photo";
      msg.innerHTML = `<span style="color:var(--danger)">${esc(err.message)}</span>`;
    }
  };

  // Save profile edits
  const form = $("#saEditForm", body);
  form.onsubmit = async (e) => {
    e.preventDefault();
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
      ...(SA.hasKoreanCol ? { KoreanName: String(fd.get("KoreanName") || "").trim() } : {}),
      ...(SA.hasTransportCol ? { Transport: String(fd.get("Transport") || "").trim() } : {}),
    };

    btn.disabled = true;
    btn.textContent = "Saving…";
    try {
      await graph("PATCH", `${itemsUrl(L.students)}/${item.id}/fields`, fields);
      await saRefreshStudents();
      SA.unlockId = false;
      flash("ok", `Saved changes for ${fields.FullName} (${fields.Title}).`);
      saRenderDirectory(body, rootMain);
    } catch (err) {
      flash("error", err.message || "Could not save changes.");
      btn.disabled = false;
      btn.textContent = "Save changes";
    }
  };

  // Quick Withdraw / Restore toggle
  $("#saToggleStatusBtn", body).onclick = async () => {
    const nextStatus = item.f.Status === "Withdrawn" ? "Active" : "Withdrawn";
    const btn = $("#saToggleStatusBtn", body);
    btn.disabled = true;
    btn.textContent = "Updating…";
    try {
      await graph("PATCH", `${itemsUrl(L.students)}/${item.id}/fields`, { Status: nextStatus });
      await saRefreshStudents();
      flash("ok", `${item.f.FullName} is now ${nextStatus}.`);
      saRenderDirectory(body, rootMain);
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

// ════════════════════════════════════════════════════════════════
// 2. ADD NEW BOBAE + AUTO WZFS ID GENERATOR
// ════════════════════════════════════════════════════════════════
function saRenderAddForm(body, rootMain) {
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
            Student ID is generated automatically from the live SharePoint roster and never reuses past numbers.
          </p>
        </div>
        <div class="sa-id-preview">
          <div class="muted" style="font-size:11px;text-transform:uppercase;letter-spacing:.04em">Next Student ID</div>
          <div class="sa-id-big" id="saNextIdDisplay">${esc(nextInfo.id)}</div>
          <div class="muted" style="font-size:11.5px">
            Graduates <b>${nextInfo.gradYear}</b> (<code>${nextInfo.yy}</code>) · #${nextInfo.seqPadded} ${isZsa ? "(ZSA 9001+)" : "(WZFS global)"}
          </div>
        </div>
      </div>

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
              <label style="font-weight:400;margin-left:8px;font-size:11.5px;cursor:pointer">
                <input type="checkbox" id="saAddManualId" ${SA.addManualId ? "checked" : ""}> Override manually
              </label>
            </span>
            <input id="saAddIdInput" name="Title" value="${esc(nextInfo.id)}" ${SA.addManualId ? "" : "readonly"} class="${SA.addManualId ? "" : "sa-readonly"}">
          </label>

          <label class="sa-field">
            <span>Department</span>
            <input name="Department" value="${esc(isZsa ? "ZSA" : saDepartmentForGrade(SA.addGrade))}" readonly class="sa-readonly">
          </label>

          <label class="sa-field">
            <span>Full name *</span>
            <input name="FullName" required placeholder="e.g. Seoyeon Lee">
          </label>
          <label class="sa-field">
            <span>Korean name (optional — for Korean bobaes)</span>
            <input name="KoreanName" placeholder="e.g. 이서연">
          </label>

          <label class="sa-field">
            <span>Called name (English / nickname)</span>
            <input name="CalledName" placeholder="e.g. Vivian">
          </label>
          <label class="sa-field">
            <span>Certificate name</span>
            <input name="CertificateName" placeholder="Leave blank to match full name">
          </label>

          <label class="sa-field">
            <span>Transport / Boarding</span>
            <input name="Transport" list="saTransportList" placeholder="Personal Trans, School Bus, or Dorm">
          </label>
          <label class="sa-field">
            <span>Date of birth</span>
            <input name="DOB" type="date">
          </label>

          <label class="sa-field">
            <span>School email (optional)</span>
            <input name="Email" type="email" placeholder="name@zhongshischool.org">
          </label>
          <label class="sa-field">
            <span>Joined semester</span>
            <input name="Joined" value="${esc(defaultJoined)}" placeholder="e.g. Fall 2026">
          </label>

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

          <div class="sa-form-actions">
            <button type="submit" class="btn primary" id="saCreateBtn">Create Bobae in SharePoint</button>
            <span class="muted" style="font-size:12.5px">Re-checks live SharePoint IDs right before saving so concurrent admins never duplicate an ID.</span>
          </div>
        </div>
      </form>
    </section>
  `;

  $("#saAddProgram", body).onchange = (e) => {
    SA.addProgram = e.target.value;
    saRenderAddForm(body, rootMain);
  };
  const gSel = $("#saAddGrade", body);
  if (gSel) gSel.onchange = (e) => { SA.addGrade = e.target.value; saRenderAddForm(body, rootMain); };
  const zSel = $("#saAddZsaGrade", body);
  if (zSel) zSel.onchange = (e) => { SA.addZsaGrade = e.target.value; saRenderAddForm(body, rootMain); };

  $("#saAddManualId", body).onchange = (e) => {
    SA.addManualId = e.target.checked;
    const inp = $("#saAddIdInput", body);
    inp.readOnly = !SA.addManualId;
    inp.classList.toggle("sa-readonly", !SA.addManualId);
    if (!SA.addManualId) inp.value = nextInfo.id;
  };

  $("#saAddPhotoFile", body).onchange = (e) => {
    const f = e.target.files && e.target.files[0];
    if (SA.addPhotoPreview) { try { URL.revokeObjectURL(SA.addPhotoPreview); } catch (_) {} }
    SA.addPhotoFile = f || null;
    SA.addPhotoPreview = f ? URL.createObjectURL(f) : "";
    const thumb = $("#saAddPhotoThumb", body);
    if (thumb) thumb.innerHTML = SA.addPhotoPreview ? `<img src="${esc(SA.addPhotoPreview)}" alt="">` : `<span class="muted">No photo</span>`;
  };

  $("#saAddForm", body).onsubmit = async (e) => {
    e.preventDefault();
    const btn = $("#saCreateBtn", body);
    const fd = new FormData(e.target);
    const fullName = String(fd.get("FullName") || "").trim();
    if (!fullName) {
      flash("error", "Full name is required.");
      return;
    }

    btn.disabled = true;
    btn.textContent = "Checking live IDs…";

    try {
      // Re-fetch live Students list right before allocating ID to guarantee zero collisions across admins
      const live = await readList(L.students);
      S.students = live;

      const grade = isZsa ? "ZSA" : SA.addGrade;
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
