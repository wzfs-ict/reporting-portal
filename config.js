// ─────────────────────────────────────────────────────────────
//  WZFS Reporting Portal — settings
//  This is the ONLY file you normally need to edit.
//  Email addresses must be lower-case school accounts.
//  Once someone saves on the Setup tab, the people/term saved there
//  replace the starting values below.
// ─────────────────────────────────────────────────────────────
window.APP_CONFIG = {
  appName: "WZFS Reporting",
  schoolName: "Weihai Zhongshi Foreign School",
  version: "V3",

  // Microsoft Entra app registration (README step 2)
  tenantId: "59aaa89c-ebfe-417a-bcdf-21065b509cf4",
  clientId: "922cf5c9-1187-420a-af78-ec81f5f58227",   // "WZFS Reporting Portal"

  // The private SharePoint site that stores the data (README step 1)
  siteHostname: "weihaizhongshi.sharepoint.com",
  sitePath: "/sites/WZFSReporting",

  // List names. Marks lists are one per grade: "Marks G6", "Marks G7", …
  lists: {
    students: "Students",
    subjects: "Subjects",
    catalogue: "Award Catalogue",
    awards: "Awards",
    comments: "Advisor Comments",
    settings: "Reporting Settings",
    photos: "Student Photos",          // document library: <StudentID>.jpg, staff read only
    history: "Transcript History",     // final grades from before the portal (imported from the Excel sheets); admin team only
    transcriptInfo: "Transcript Info",  // per bobae: gender, graduation date, yearly attendance; admin team only
    marksPrefix: "Marks ",
  },
  // SharePoint group that gets Contribute on the entry lists (Setup → Permissions)
  staffGroup: "Reporting Staff",

  // PDE: bobae goals live on a SEPARATE private site so bobaes never get access to the marks site.
  pde: {
    sitePath: "/sites/WZFSPDE",
    studentGroup: "PDE Students",
    advisorEntryGrades: ["G1", "G2", "G3", "G4", "G5"],   // advisors enter goals for these grades; the rest enter their own
    // Green Card Award tiers (cumulative green cards per semester).
    greenTiers: [
      { min: 25, tier: "Bronze", award: "Green Card Award (Bronze)" },
      { min: 50, tier: "Silver", award: "Green Card Award (Silver)" },
      { min: 75, tier: "Gold", award: "Green Card Award (Gold)" },
      { min: 150, tier: "Platinum", award: "Green Card Award (Platinum)" },
    ],
    // Yellow Card → English Token % mapping (editable once management finalises exact policy).
    // Starts at 100% and deducts `deductPerYellow`% per yellow card; tiers match the certificate criteria
    // (Gold = 100%, Silver > 98%, Bronze > 95%).
    tokenRules: {
      deductPerYellow: 1.5,
      tiers: [
        { min: 100, tier: "Gold", award: "English Token Award (Gold)" },
        { min: 98.01, tier: "Silver", award: "English Token Award (Silver)" },
        { min: 95.01, tier: "Bronze", award: "English Token Award (Bronze)" },
      ],
    },
  },

  // ── Term ─────────────────────────────────────────────────
  academicYear: "2026-27",
  semester: "Fall",               // Fall | Spring
  semesters: ["Fall", "Spring"],
  // Midterm = marks + remarks for the PTC sheets (not official). Final = the report card.
  // Each period keeps its own marks, so midterm entries are never overwritten by finals.
  // Teachers carry their classes into the new period with one click on My classes (no re-adding students).
  period: "Midterm",
  periods: ["Midterm", "Final"],

  grades: ["G1", "G2", "G3", "G4", "G5", "G6", "G7", "G8", "G9-1", "G9-2", "G10", "G11", "G12", "ZSA"],

  // ── People ───────────────────────────────────────────────
  // Accounts verified against AllUsersM365.csv (Oct 2026). Some differ from the
  // staff list: Bijily = b_reacher@, Andy Kim = mkkim@, Reacher Williams = w_reacher@.
  admins: ["glenj@zhongshischool.org", "gjoshua@zhongshischool.org"],   // Glen has both accounts
  // Read-only across all grades (they must also be site Owners in SharePoint)
  leadership: [
    "mlee@zhongshischool.org",         // Moody Lee, Chairman
    "asumeg-ang@zhongshischool.org",   // Arsenio Sumeg-ang, Principal
    "dlee@zhongshischool.org",         // Daniel Lee, Vice President
    "mkkim@zhongshischool.org",        // Andy Kim, VP Communications
    "rrussell@zhongshischool.org",     // Roger Russell
  ],
  // Principal: reviews every grade (marks, behaviour, comments, awards), can correct them, and gives the
  // go-ahead per grade at Final. The Admin team generates report cards only after the go-ahead.
  // Add next year's principal here too when they take over.
  principals: ["asumeg-ang@zhongshischool.org"],
  // Librarian: sees the Certificates tab (what to print, by class) and marks certificates as printed.
  librarians: ["lbirkenstock@zhongshischool.org"],   // Luna Birkenstock
  // Primary (G1–G5): the subjects a PTC sheet shows. Every award category is offered; teachers choose.
  primary: {
    grades: ["G1", "G2", "G3", "G4", "G5"],
    ptcSubjects: ["Chinese", "English", "Maths", "Science", "Accelerate English", "Accelerated English"],
  },
  // At Midterm only these award categories can be given; everything else waits for the Final.
  midtermAwardCategories: ["Honours & High Honours"],
  // Subject changes waiting to be applied (Setup → card 5 → Apply). Each shows "done" once the live list matches;
  // remove entries after they're applied. A rename also moves every mark row (all periods) to the new name.
  // level: only classes at that class level move (and the level is cleared). optional: hidden if the old name isn't there.
  // A-level Maths, 3 Nov 2026 (Bijily, maths head; Beverly). Each grade lists only its own subjects, so teachers can't pick a wrong one:
  //   G11: AS Mathematics (Pure Math 1 & Probability and Statistics 1), AS Mathematics (Probability and Statistics 1), Mathematics
  //   G12: A2 Mathematics (Pure Math 3 & Probability and Statistics 1), Pure Mathematics 1, Mathematics
  // "Mathematics" is for the bobaes taking neither AS nor A2. Mechanics is gone.
  pendingSubjectChanges: [
    // Michael's G12 classes were made as "AS Maths" with the paper as the class level; both papers are A2 (Beverly).
    // Merging the two papers keeps the row with marks and drops the empty duplicate.
    { grade: "G12", rename: "AS Maths", level: "Pure Mathematics 3", to: "A2 Mathematics (Pure Math 3 & Probability and Statistics 1)", why: "Michael's class" },
    { grade: "G12", rename: "AS Maths", level: "Probability and Statistics 1", to: "A2 Mathematics (Pure Math 3 & Probability and Statistics 1)", why: "Michael's class" },
    { grade: "G12", rename: "A2 Maths", to: "A2 Mathematics (Pure Math 3 & Probability and Statistics 1)", why: "Bijily" },
    { grade: "G12", rename: "Maths", to: "Mathematics", why: "Bijily: for bobaes not taking AS/A2" },
    { grade: "G12", hide: "AS Maths", why: "Beverly: no AS subject in G12" },
    { grade: "G11", rename: "AS Maths (Pure Math 1 and Mechanics)", to: "AS Mathematics (Pure Math 1 & Probability and Statistics 1)", why: "Bijily: Mechanics replaced by P&S 1" },
    { grade: "G11", hide: "A2 Maths", why: "Beverly: A2 is G12 only" },
    // In case these were added by hand under Michael's first request.
    { grade: "G11", rename: "Probability and Statistics 1", to: "AS Mathematics (Probability and Statistics 1)", optional: true, why: "Beverly" },
    { grade: "G11", hide: "Pure Mathematics 3", optional: true, why: "Beverly: A2 is G12 only" },
    { grade: "G12", rename: "Probability and Statistics 1", to: "A2 Mathematics (Pure Math 3 & Probability and Statistics 1)", optional: true, why: "Beverly" },
    { grade: "G12", rename: "Pure Mathematics 3", to: "A2 Mathematics (Pure Math 3 & Probability and Statistics 1)", optional: true, why: "Beverly" },
    { grade: "G11", hide: "Pure Mathematics 1", optional: true, why: "Beverly: Pure Mathematics 1 is G12 only" },
    ...["AS Mathematics (Pure Math 1 & Probability and Statistics 1)", "AS Mathematics (Probability and Statistics 1)", "Mathematics"]
      .map((add) => ({ grade: "G11", add, type: "I", why: "Beverly: G11 maths" })),
    ...["A2 Mathematics (Pure Math 3 & Probability and Statistics 1)", "Pure Mathematics 1", "Mathematics"]
      .map((add) => ({ grade: "G12", add, type: "II", why: "Beverly: G12 maths" })),
    { grade: "G11", hide: "A2 Business Studies", why: "Beverly: no A2 Business this year" },
    { grade: "G12", hide: "A2 Business Studies", why: "Beverly: no A2 Business this year" },
    ...["G1", "G2", "G3", "G4", "G5", "ZSA"].map((grade) => ({ grade, add: "Elective (Science Investigations)", type: "II", why: "Whole school" })),
  ],
  // Award categories only these people (and admins) can give. Everyone else doesn't see the category.
  awardCategoryGivers: {
    "PTL Awards": [
      "asumeg-ang@zhongshischool.org",   // Arsenio Sumeg-ang, Principal
      "randy@zhongshischool.org",        // Randy Wang, Chinese department head
    ],
  },
  // Categories that get the optional "one line for the certificate" box (for example a project name).
  // Matched by words inside the category name, not case-sensitive. Science Fair, Podcast, UNESCO Fair.
  detailLineCategories: ["science fair", "podcast", "unesco", "sports"],
  // Printed certificates (Certificates tab → Print certificates), in the library's Canva house style:
  //   This · CERTIFICATE of <type> · <intro> · NAME · <lead> · AWARD · -LEVEL- · <after> · Semester, School Year · Conferred …
  // Templates are matched by award name first, then category, then "default". The level comes from the award name,
  // e.g. "Outstanding Student Award (Bronze)" → BRONZE. type defaults to the award's certificate type.
  certificates: {
    signatories: [
      { name: "Arsenio Sumeg-ang", title: "School Principal", sig: "cert/sig-principal.png" },
      { name: "Moody Lee", title: "School President", sig: "cert/sig-president.png" },
    ],
    templates: {
      default: { intro: "is awarded to", lead: "for" },
      "Honours & High Honours": { type: "Achievement", lead: "for exemplary academic performance achieving" },
      "Top Students": { type: "Distinction", lead: "for being the", title: "Top Student" },
      "Outstanding Student": { title: "Outstanding Student" },
      "Excellent Behaviour": { title: "Excellent Behaviour" },
      "Core Values": { intro: "hereby recognizes that", lead: "through sustained demonstration of exemplary character is the worthy recipient of the",
        title: "Core Value Award", awardStyle: "blue", levelStyle: "green" },
      PDE: { intro: "hereby recognizes that", lead: "is a worthy recipient of the" },
      "Purpose-Driven Education Goal Master Award": { after: "for consistently achieving their goals." },
      "Purpose-Driven Education Excellence Award": { after: "for exceptional progress towards their goals." },
      "Purpose-Driven Education Resilience Award": { after: "for perseverance through repeated challenges." },
      "English Token": { type: "Recognition", title: "English Token Award",
        afterByLevel: { Gold: "for achieving a 100% token score.", Silver: "for achieving a token score above 98%.", Bronze: "for achieving a token score above 95%." } },
      // Landscape graduation awards. The (quality) in the name goes in the lead line, e.g. exemplary “Academic Effort”.
      "The Principal's Award (Academic Effort)": { theme: "prestige" },
      "The Award of the Chairman of the Board (Servant Leadership)": { theme: "prestige" },
      "The Award of the President of the Parent Organization (Most Valued Member of the Class)": { theme: "prestige",
        kicker: "The Award of the President of", title: "The Parents' Association", lead: "was voted as the “{level}” and is therefore the worthy recipient of" },
      "The Award of the Korean Consulate in Qingdao": { theme: "prestige" },
      "The Award of the National Unification Advisory Council": { theme: "prestige" },
      "The Award of the Director of the Korean Chamber of Commerce and Industry (Excellence in Science and in Mathematics)": { theme: "prestige" },
      "The Award of the Director of the Korean Chamber of Commerce of Shandong Province (Excellent spirit of service)": { theme: "prestige" },
      "Green Cards": { theme: "green", type: "Recognition",
        afterByLevel: { Bronze: "for gaining 25 Green Merits for excellent achievements in school work and behaviour",
          Silver: "for gaining 50 Green Merits for excellent achievements in school work and behaviour",
          Gold: "for gaining 75 Green Merits for excellent achievements in school work and behaviour",
          Platinum: "for gaining 150 Green Merits for excellent achievements in school work and behaviour" } },
    },
  },
  // Division heads: review their grades (marks, comments, awards) and give the report card
  // go-ahead for them, like the Principal does for the rest. E.g. the Vice Principal (Primary) for G1–G5.
  divisionHeads: {
    "xtobias@zhongshischool.org": ["G1", "G2", "G3", "G4", "G5"],   // Xochitl Tobias, Head of Primary
  },
  // Department heads: a read-only "Department view" of their subject's classes across the upper school (marks,
  // progress, averages, teachers). `match` is a regular expression on the subject name. They cannot edit anything.
  // Setup → Permissions gives them read access to those grades' marks lists, so run it after changing this.
  departmentHeads: {
    "jpatole@zhongshischool.org": { name: "Science", grades: ["G6", "G7", "G8", "G9-1", "G9-2", "G10", "G11", "G12", "ZSA"],
      match: "^(?!.*(elective|computer)).*(science|chemistry|physics|biology)" },          // Jayesh Patole
    "b_reacher@zhongshischool.org": { name: "Maths", grades: ["G6", "G7", "G8", "G9-1", "G9-2", "G10", "G11", "G12", "ZSA"],
      match: "math" },                                                                      // Bijily Reacher
    "mparker@zhongshischool.org": { name: "Humanities", grades: ["G6", "G7", "G8", "G9-1", "G9-2", "G10", "G11", "G12", "ZSA"],
      match: "english|literature|grammar|reading|written|ielts|social studies|geography|history" },   // Mae Parker
    "randy@zhongshischool.org": { name: "Chinese", grades: ["G6", "G7", "G8", "G9-1", "G9-2", "G10", "G11", "G12", "ZSA"],
      match: "chinese|hsk|yct" },                                                           // Randy Wang
  },
  // Certificate reps: verify and print their department's certificates. One person per department (English,
  // Science, Maths, Primary...), edited on Setup → step 3 in the same "email = Department" style as division heads.
  // Awards are always entered by teachers (the award is what prints on the report card); the rep only checks and
  // prints. Paper certificates that already exist (DHSS, PTL) are ticked "already prepared" and never print.
  certificateReps: {},
  // Catch-up: show "(Midterm)"-tagged catalogue awards during the Final period, so advisors can finish late entries.
  awardCatchup: false,
  // Admin team: the only people who can generate report cards (Export tab). Admins are included automatically.
  reportTeam: [
    "rpark@zhongshischool.org",        // Ryan Park, Registrar
    "pgao@zhongshischool.org",         // Peter Gao, Administration
    "jbkim@zhongshischool.org",        // Keating Kim, Administrator
    "mkkim@zhongshischool.org",        // Andy Kim, VP Communications
  ],
  // Display names for the admin "View as" menu (advisors' names come from `advisors` below).
  names: {
    "glenj@zhongshischool.org": "Glen Joshua", "gjoshua@zhongshischool.org": "Glen Joshua (2nd account)",
    "rpark@zhongshischool.org": "Ryan Park", "pgao@zhongshischool.org": "Peter Gao", "jbkim@zhongshischool.org": "Keating Kim",
    "mkkim@zhongshischool.org": "Andy Kim", "xtobias@zhongshischool.org": "Xochitl Tobias", "lbirkenstock@zhongshischool.org": "Luna Birkenstock", "asumeg-ang@zhongshischool.org": "Arsenio Sumeg-ang",
    "dlee@zhongshischool.org": "Daniel Lee", "mlee@zhongshischool.org": "Moody Lee", "rrussell@zhongshischool.org": "Roger Russell",
    "jpaa@zhongshischool.org": "Jonathan Pa-a", "agong@zhongshischool.org": "Alan Gong", "mparker@zhongshischool.org": "Mae Parker",
    "gparker@zhongshischool.org": "Gregg Parker", "randy@zhongshischool.org": "Randy Wang", "gliu@zhongshischool.org": "Grace Liu",
    "w_reacher@zhongshischool.org": "Reacher Williams",
    "bbirkenstock@zhongshischool.org": "Brendon Birkenstock", "eduarte@zhongshischool.org": "Eri Duarte", "kyang@zhongshischool.org": "Kimberly Yang",
    "dwakit@zhongshischool.org": "Diana Joy Wakit",
  },
  // Teaching staff — pre-fills Setup → Permissions (the "Reporting Staff" group).
  staff: [
    // Primary School
    "xtobias@zhongshischool.org", "dwakit@zhongshischool.org", "schoe@zhongshischool.org", "smuivah@zhongshischool.org",
    "msiao@zhongshischool.org", "mmabini@zhongshischool.org", "osubira@zhongshischool.org",
    "lrodriguez@zhongshischool.org", "bbirkenstock@zhongshischool.org",
    "eduarte@zhongshischool.org",      // Eri Duarte — PE (Athletics Director)
    "kyang@zhongshischool.org",        // Kimberly Yang — Choir / Orchestra
    // Upper School
    "abagapuro@zhongshischool.org", "b_reacher@zhongshischool.org", "jpatole@zhongshischool.org",
    "jpaa@zhongshischool.org", "ayu@zhongshischool.org", "agong@zhongshischool.org",
    "wli@zhongshischool.org", "gliu@zhongshischool.org", "mparker@zhongshischool.org",
    "gparker@zhongshischool.org", "kbayangan@zhongshischool.org", "sxia@zhongshischool.org",
    "randy@zhongshischool.org", "ppatole@zhongshischool.org", "rxia@zhongshischool.org",
    "sliu@zhongshischool.org", "jwang@zhongshischool.org", "kjoshua@zhongshischool.org",
    "babuan@zhongshischool.org", "awang@zhongshischool.org", "mbardinas@zhongshischool.org",
    "sfeng@zhongshischool.org", "rqi@zhongshischool.org", "cguo@zhongshischool.org",
    "w_reacher@zhongshischool.org", "mcho@zhongshischool.org",
    "rragpa@zhongshischool.org",
    "asumeg-ang@zhongshischool.org",   // Arsenio Sumeg-ang — Principal & G11 Economics
    "glenj@zhongshischool.org", "gjoshua@zhongshischool.org",
  ],
  // Grade → class advisor (from AAO "26 Fall Bobae's Picture List", 15 Sept 2026).
  // `name` prints on the report card. `email` may list the advisor AND co-advisor,
  // comma-separated — everyone listed can see and correct the whole grade.
  // Blank email = not yet confirmed. Edit on the Setup tab.
  advisors: {
    "G1":   { name: "Ms. Diana Joy Wakit",  co: "Ms. So Yeong Choe, Mrs. Grace Liu", email: "dwakit@zhongshischool.org, schoe@zhongshischool.org, gliu@zhongshischool.org" },
    "G2":   { name: "Ms. Singchon Muivah",  co: "Mrs. Alisa Wang",  email: "smuivah@zhongshischool.org, awang@zhongshischool.org" },
    "G3":   { name: "Mrs. Mailyn Siao",     co: "Mrs. Sasha Liu",   email: "msiao@zhongshischool.org, sliu@zhongshischool.org" },
    "G4":   { name: "Mrs. Margaret Mabini", co: "Mrs. Chloe Guo",   email: "mmabini@zhongshischool.org, cguo@zhongshischool.org" },
    "G5":   { name: "Mrs. Ola Fraser",      co: "Mr. Luis Rodriguez", email: "osubira@zhongshischool.org, lrodriguez@zhongshischool.org" },
    "G6":  { name: "Ms. Karen Bayangan",   co: "Mr. Stephen Feng", email: "kbayangan@zhongshischool.org, sfeng@zhongshischool.org" },
    "G7":   { name: "Mrs. Prapti Patole",   co: "Mr. Richard Wang", email: "ppatole@zhongshischool.org, rqi@zhongshischool.org" },
    "G8":   { name: "Mrs. Bijily Reacher",  co: "Mrs. Judy Wang",   email: "b_reacher@zhongshischool.org, jwang@zhongshischool.org" },
    "G9-1": { name: "Mrs. Keren Joshua",    co: "Mr. Glen Joshua",  email: "kjoshua@zhongshischool.org, glenj@zhongshischool.org, gjoshua@zhongshischool.org" },
    "G9-2": { name: "Mr. Arnold Bagapuro",  co: "Mr. Austin Yu",    email: "abagapuro@zhongshischool.org, ayu@zhongshischool.org" },
    "G10":  { name: "Mr. Michael Bardinas", co: "Mrs. Winnie Li",   email: "mbardinas@zhongshischool.org, wli@zhongshischool.org" },
    "G11":  { name: "Mr. Jayesh Patole",    co: "Mrs. Summer Xia",  email: "jpatole@zhongshischool.org, sxia@zhongshischool.org" },
    "G12":  { name: "Ms. Beverly Abuan",    co: "Mrs. Ruth Xia",    email: "babuan@zhongshischool.org, rxia@zhongshischool.org" },
    "ZSA":  { name: "Mrs. May Cho",         co: "",                 email: "mcho@zhongshischool.org" },
  },

  // Class levels: when a subject is split into groups, teachers pick the group from a drop-down
  // (plus "Other…") on "Add a class". The level name is what prints on the report card.
  // From the Chinese department, Oct 2026.
  classLevels: {
    Chinese: [
      { grades: ["G1", "G2", "G3", "G4", "G5"], label: "Primary", levels: ["YCT1", "YCT2-1", "YCT2-2", "YCT3", "YCT4", "HSK3"] },
      { grades: ["G11", "G12"], label: "G11–G12", levels: ["Chinese (HSK4)", "Chinese (HSK5)", "Chinese (HSK6)", "AS Chinese", "A2 Chinese"] },
      { grades: ["G9-1", "G9-2", "G10"], label: "G9–G10", levels: ["Elementary Chinese I", "Elementary Chinese II", "Intermediate Chinese", "Advanced Chinese", "IG Chinese I", "IG Chinese II"] },
      { grades: ["G6", "G7", "G8", "G9-2", "ZSA"], label: "G6–G8 and ZSA", levels: ["Chinese Elementary Class A-1", "Chinese Elementary Class A-2", "Chinese Elementary Class B", "Chinese Intermediate Class", "Chinese Advanced Class A-1", "Chinese Advanced Class A-2", "Chinese Advanced Class B"] },
    ],
  },

  // ── Scales ───────────────────────────────────────────────
  // At Midterm these subjects are optional: left off the PTC sheet (and "Not yet entered") unless the teacher entered something.
  ptcOptionalSubjects: /^(pe|p\.e\.)$|elective/i,
  // Official High School Transcript (Transcripts tab, admin team). GPA = year average x 4 / 100, where each semester's
  // average is credit-weighted over the courses that have a mark (S1 = Fall, S2 = Spring; N/A courses are left out).
  transcript: {
    school: "WEIHAI ZHONGSHI FOREIGN SCHOOL",
    schoolCn: "威海中世外籍人员子女学校",
    title: "Official High School Transcript",
    schoolLogo: "cert/wzfs-logo.png",
    wascLogo: "cert/wasc-logo.png",
    address: "42 East Jiangsu Road, New Industrial District, Weihai, Shandong, China 264211",
    contact: "TEL: +86-631-599-6381      E-MAIL: wzfs@zhongshischool.org",
    web: "www.zhongshischool.org",
    registrar: { name: "Ryan Park", title: "Registrar", sig: "cert/sig-registrar.png", showSig: true },
    gpaMode: "linear",
    cambridgeBasis: "auto",
    cambridgeNotes: {
      school: "This grade reflects internal, school-based assessment only. The student did not sit for the external Cambridge examination for this subject.",
      cambridge: "Grades reported for IGCSE, AS, and A-Level courses incorporate official Cambridge International examination results alongside WZFS school-based assessments.",
    },
    mediumNote: "With the exception of Chinese language courses, the medium of instruction and assessment at WZFS is English.",
    footer: ["Transcript not valid without school seal", "Fully Accredited by the Accrediting Commission for Schools, Western Association of Schools and Colleges"],
    // Credit by course name, first match wins (Ryan Park's "Criteria for Credit Point").
    // AS Global Perspectives (1) comes before general AS / A Level (2). Art & Music default to 0.25 unless overridden to 1 (major) or prefixed IGCSE/AS/A2.
    credits: [
      ["^elective", 0.25],
      ["^as\\s+global\\s+perspectives", 1],
      ["^(as|a2|a[- ]?level)\\b", 2],
      ["^(igcse|ig)\\b", 1],
      ["^academic\\s+english", 1],
      ["chinese|hsk", 1],
      ["^(pe\\b|p\\.e\\.(?:\\s|$))|physical\\s+education", 0.5],
      ["^(psme|pshe|wellbeing|well-being|careers?)\\b", 0.25],
      ["^(art|music)\\b", 0.25],
    ],
    names: { "PE": "PE (Physical Education)", "P.E.": "PE (Physical Education)" },
    // Columns: [Score range, IGCSE Equivalent, A Level Equivalent, Comment, Banded 4.0 GPA (used only if GPA mode = Banded)]
    scale: [
      ["95-100", "A*", "A*", "Outstanding", "4.0"],
      ["90-94", "A", "A", "Excellent", "3.8"],
      ["85-89", "B", "B", "Very Good", "3.5"],
      ["80-84", "B", "C", "Good", "3.2"],
      ["75-79", "C", "D", "Average", "2.9"],
      ["70-74", "C", "E", "Below Average", "2.6"],
      ["60-69", "D", "U", "Below Average", "2.2"],
      ["50-59", "E", "U", "Well Below Average", "1.5"],
      ["40-49", "F", "U", "", "1.0"],
      ["30-39", "G", "U", "", "0.5"],
      ["Below 30", "U", "U", "", "0.0"],
    ],
  },
  // Scores are rounded to this many decimals when saved and shown (0 = whole numbers; 84.5 → 85).
  scoreDecimals: 0,
  // PTC sheet bar colours by score (highest first). Only the labels are shown, never the numbers.
  scoreBands: [
    { min: 85, label: "Excellent" },
    { min: 70, label: "Good" },
    { min: 60, label: "Satisfactory" },
    { min: 0, label: "Needs support" },
  ],
  behaviourScale: [
    { value: 1, label: "Excellent" },
    { value: 2, label: "Good" },
    { value: 3, label: "Satisfactory" },
    { value: 4, label: "Needs Improvement" },
  ],
  remarkMaxLength: 300,
  certificateTypes: [
    "Certificate of Recognition",
    "Certificate of Achievement",
    "Certificate of Distinction",
    "Certificate of Participation",
    "Teacher Award",
    "External Award",
    "Service Points",                // goes to the service points section of the report card
  ],
  // Plain guide to picking a type. Shown as a hint on the Awards tab and as a table on the Setup catalogue page.
  // Wording follows "End of the semester Awards - Criterea.docx" (Staff Resources > Policies & Rubrics).
  certificateTypeGuide: {
    "Certificate of Achievement": "For academic results. Examples: Honours (all scores above 85%), High Honours (all scores above 90%), IGCSE and AS results.",
    "Certificate of Distinction": "For the Top Student Award only - highest average in the class, above 90%.",
    "Certificate of Recognition": "The normal certificate. For behaviour, effort, roles, monthly awards, and competition placements. Examples: Green Cards, Core Value Award, Excellent Behaviour, class officers.",
    "Certificate of Participation": "For taking part in an event, without a placement. Example: UNESCO Fair.",
    "Teacher Award": "For Subject Teacher Awards per class (Best in, Most Improved, High Achievement — multiple students and classes allowed) or a teacher's 1-per-semester personal Teacher Award (e.g. Good Samaritan).",
    "External Award": "For awards decided by an outside organization. Example: the Korean Consulate award at graduation.",
    "Service Points": "Not a certificate. Points print in the service section of the report card. Examples: ZIP Magazine, Student Council officers.",
  },
};

// ── Certificate type guide (temporary runtime patch, 17 Nov 2026) ────────────
// Same result as the app.js patch app-cert-type-guide.patch, done from here
// because app.js (206 KB) could not be pushed from the assistant session.
// It checks for the elements the real patch adds, so once that patch is
// applied to app.js this block does nothing and can be deleted.
(function () {
  function guide() { return window.APP_CONFIG.certificateTypeGuide || {}; }
  function addHint() {
    var ty = document.getElementById("awType");
    if (!ty || document.getElementById("awTypeHint")) return;
    var label = ty.closest("label");
    if (!label) return;
    var hint = document.createElement("p");
    hint.id = "awTypeHint";
    hint.className = "small muted";
    hint.style.marginTop = "4px";
    label.after(hint);
    var update = function () { hint.textContent = guide()[ty.value] || ""; };
    ty.addEventListener("change", update);
    var nm = document.getElementById("awName");
    if (nm) nm.addEventListener("change", update);
    update();
  }
  function addTable() {
    var add = document.getElementById("naAdd");
    if (!add) return;
    var summaries = document.querySelectorAll("summary");
    for (var i = 0; i < summaries.length; i++) {
      if (summaries[i].textContent.indexOf("Which certificate type") !== -1) return;
    }
    var cfg = window.APP_CONFIG;
    var rows = (cfg.certificateTypes || []).map(function (t) {
      return '<tr><td style="white-space:nowrap"><b>' + t + "</b></td><td>" + (guide()[t] || "") + "</td></tr>";
    }).join("");
    var box = document.createElement("details");
    box.className = "small";
    box.style.marginTop = "10px";
    box.innerHTML = "<summary><b>Which certificate type should I pick?</b></summary>" +
      '<div class="table-wrap" style="margin-top:6px"><table><tbody>' + rows + "</tbody></table></div>";
    var container = add.closest("div");
    if (container && container.parentElement) container.parentElement.after(box);
  }
  function scan() { addHint(); addTable(); }
  function init() {
    scan();
    new MutationObserver(scan).observe(document.body, { childList: true, subtree: true });
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();

// ── Award form wording + detail-line filter (16 Dec 2026) ─────────────────────
// Runtime patch so the 200 KB app.js does not have to be replaced just to change
// two labels. Stands down automatically when app.js has id="awDetailWrap".
(function () {
  var TEXT = "Already prepared — tick this if you have already printed the certificate for this award yourself (your own design). It is not printed here, but the award still goes on the report card.";
  function allowed() {
    var cat = document.getElementById("awCat");
    var words = window.APP_CONFIG.detailLineCategories || [];
    var value = cat ? cat.value.toLowerCase() : "";
    return words.some(function (w) { return value.indexOf(String(w).toLowerCase()) !== -1; });
  }
  function update() {
    var np = document.getElementById("awNoPrint");
    if (np) {
      var label = np.closest("label");
      if (label && label.textContent.indexOf(TEXT) === -1) {
        while (label.lastChild && label.lastChild !== np) label.removeChild(label.lastChild);
        label.appendChild(document.createTextNode(" " + TEXT));
      }
    }
    var detail = document.getElementById("awDetail");
    if (!detail) return;
    var wrap = detail.closest("label");
    if (wrap) wrap.hidden = !allowed();
    if (!allowed()) detail.value = "";
  }
  function scan() {
    update();
    var save = document.getElementById("awSave");
    if (save && !save.dataset.detailGuard) {
      save.dataset.detailGuard = "1";
      save.addEventListener("click", function () {
        var detail = document.getElementById("awDetail");
        if (detail && !allowed()) detail.value = "";
      }, true);
    }
  }
  function init() {
    scan();
    new MutationObserver(scan).observe(document.body, { childList: true, subtree: true });
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();

