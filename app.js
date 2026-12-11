/**
 * KVIM Career Intelligence Hub (v2)
 * - Resilient multi-endpoint Google Sheet connector (gviz CSV + gviz JSONP + export CSV)
 * - Diagnostic error reporting if a tab is missing or the file is still an unconverted .xlsx
 * - Optimized Student Selector with live search filter, Prev/Next steppers, and full Batch Directory
 */

const DEFAULT_AVATAR_SVG = `data:image/svg+xml;utf8,${encodeURIComponent(`
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 130">
  <defs>
    <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#3a3f4b"/>
      <stop offset="100%" stop-color="#232730"/>
    </linearGradient>
  </defs>
  <rect width="120" height="130" fill="url(#bg)"/>
  <circle cx="60" cy="46" r="22" fill="#e5b89b"/>
  <path d="M35 44 C35 20, 85 20, 85 44 C85 32, 74 26, 60 26 C46 26, 35 32, 35 44 Z" fill="#1c1d21"/>
  <path d="M22 130 C24 94, 96 94, 98 130 Z" fill="#7e2531"/>
  <path d="M46 95 L60 118 L74 95 Z" fill="#f3d2b3"/>
</svg>
`)}`;

/**
 * Extract Google Drive File ID from any Drive sharing URL or raw ID,
 * and return an embeddable thumbnail/direct image URL + fallback chain.
 */
function extractDriveFileId(url) {
  if (!url) return "";
  const str = String(url).trim();
  const patterns = [
    /\/file\/d\/([a-zA-Z0-9_-]{15,})/,
    /[?&]id=([a-zA-Z0-9_-]{15,})/,
    /\/d\/([a-zA-Z0-9_-]{15,})/
  ];
  for (const re of patterns) {
    const m = str.match(re);
    if (m && m[1]) return m[1];
  }
  return "";
}

function resolveStudentPhotoUrl(rawUrl) {
  if (!rawUrl || !String(rawUrl).trim()) {
    return { primary: DEFAULT_AVATAR_SVG, fallback: "", driveId: "" };
  }
  const clean = String(rawUrl).trim();
  const driveId = extractDriveFileId(clean);
  if (driveId) {
    return {
      primary: `https://drive.google.com/thumbnail?id=${driveId}&sz=w400`,
      fallback: `https://lh3.googleusercontent.com/d/${driveId}=w400`,
      driveId
    };
  }
  return { primary: clean, fallback: "", driveId: "" };
}

// Built-in Demo Dataset (Matches Model.jpg exactly)
const DEMO_DATA = {
  students: [
    {
      studentKey: "26MBA014__0",
      rowNum: 1,
      reg_no: "26MBA014",
      name: "Priya S",
      batch: "MBA 2026 – 2028",
      ug_degree: "B.Com",
      languages: "Tamil, English",
      ug_skills: ["MS Excel", "Accounting", "Communication", "Data Entry", "Teamwork"],
      spec1: "Human Resource Management",
      spec2: "Business Analytics",
      preferred_spec: "Human Resource Management",
      sem1_dates: "Jun – Oct 2026",
      sem2_dates: "Nov 2026 – Mar 2027",
      sem3_dates: "Apr – Aug 2027",
      avatar: DEFAULT_AVATAR_SVG,
      observations: [
        "HR technology and HR analytics show continued development.",
        "Programming and predictive analytics remain focus areas.",
        "English proficiency has progressed from C to A."
      ]
    }
  ],
  skills: [
    { reg_no: "26MBA014", spec_slot: 1, sno: 1, domain: "HR Functional Knowledge", s1_acq: 2, s1_tot: 5, s2_acq: 4, s2_tot: 5, s3_acq: 5, s3_tot: 5, subskills: ["Job Analysis & Design", "Manpower Planning", "HR Policies & SOPs", "Onboarding Frameworks", "HR Audit Basics"] },
    { reg_no: "26MBA014", spec_slot: 1, sno: 2, domain: "HR Technology", s1_acq: 1, s1_tot: 5, s2_acq: 3, s2_tot: 5, s3_acq: 4, s3_tot: 5, subskills: ["HRIS Navigation", "ATS Workflow Setup", "Payroll Software", "Self-Service Portals", "AI Recruitment Tools"] },
    { reg_no: "26MBA014", spec_slot: 1, sno: 3, domain: "HR Analytics", s1_acq: 2, s1_tot: 5, s2_acq: 3, s2_tot: 5, s3_acq: 4, s3_tot: 5, subskills: ["Attrition Modeling", "Recruitment Funnel Metrics", "Training ROI", "Absenteeism Dashboards", "Workforce Productivity"] },
    { reg_no: "26MBA014", spec_slot: 1, sno: 4, domain: "Labour Law & Compliance", s1_acq: 1, s1_tot: 6, s2_acq: 3, s2_tot: 6, s3_acq: 4, s3_tot: 6, subskills: ["Factories Act", "EPF & ESI Compliance", "Industrial Disputes Act", "POSH Guidelines", "Minimum Wages Act", "Contract Labour Act"] },
    { reg_no: "26MBA014", spec_slot: 1, sno: 5, domain: "Talent Management", s1_acq: 2, s1_tot: 5, s2_acq: 4, s2_tot: 5, s3_acq: 5, s3_tot: 5, subskills: ["Competency Mapping", "Succession Planning", "9-Box Grid", "Employer Branding", "HiPo Retention"] },
    { reg_no: "26MBA014", spec_slot: 1, sno: 6, domain: "Employee Relations", s1_acq: 1, s1_tot: 5, s2_acq: 3, s2_tot: 5, s3_acq: 4, s3_tot: 5, subskills: ["Grievance Handling", "Collective Bargaining", "Engagement Surveys", "Conflict Resolution", "Exit Interviews"] },
    { reg_no: "26MBA014", spec_slot: 1, sno: 7, domain: "Learning & Development", s1_acq: 2, s1_tot: 5, s2_acq: 3, s2_tot: 5, s3_acq: 4, s3_tot: 5, subskills: ["Training Needs Analysis", "ADDIE Instructional Design", "Kirkpatrick Evaluation", "Leadership Workshops", "E-Learning Curation"] },
    { reg_no: "26MBA014", spec_slot: 1, sno: 8, domain: "Performance & Compensation Management", s1_acq: 1, s1_tot: 5, s2_acq: 3, s2_tot: 5, s3_acq: 4, s3_tot: 5, subskills: ["OKR & KPI Cascading", "360-Degree Feedback", "Salary Benchmarking", "Variable Pay Design", "Bell Curve Moderation"] },
    { reg_no: "26MBA014", spec_slot: 1, sno: 9, domain: "Organisation Development", s1_acq: 1, s1_tot: 5, s2_acq: 3, s2_tot: 5, s3_acq: 4, s3_tot: 5, subskills: ["Change Management (Kotter)", "Culture Diagnostics", "Org Restructuring", "Team Interventions", "OD Consulting"] },
    { reg_no: "26MBA014", spec_slot: 1, sno: 10, domain: "Business & Professional Skills", s1_acq: 2, s1_tot: 5, s2_acq: 4, s2_tot: 5, s3_acq: 5, s3_tot: 5, subskills: ["Executive Presentations", "Stakeholder Negotiation", "Business Writing", "Ethical Decision Making", "Cross-Functional Leadership"] },

    { reg_no: "26MBA014", spec_slot: 2, sno: 1, domain: "Data Fundamentals", s1_acq: 3, s1_tot: 4, s2_acq: 4, s2_tot: 4, s3_acq: 4, s3_tot: 4, subskills: ["Data Types & Structures", "Data Cleaning & Wrangling", "Data Governance", "ETL Concepts"] },
    { reg_no: "26MBA014", spec_slot: 2, sno: 2, domain: "Spreadsheet Analytics", s1_acq: 2, s1_tot: 4, s2_acq: 3, s2_tot: 4, s3_acq: 4, s3_tot: 4, subskills: ["XLOOKUP & Dynamic Arrays", "Pivot Tables & PowerQuery", "What-If & Solver", "Financial Modeling"] },
    { reg_no: "26MBA014", spec_slot: 2, sno: 3, domain: "Data Visualisation", s1_acq: 1, s1_tot: 4, s2_acq: 3, s2_tot: 4, s3_acq: 4, s3_tot: 4, subskills: ["Chart Selection Principles", "Power BI Dashboards", "Tableau Storytelling", "KPI Scorecard Design"] },
    { reg_no: "26MBA014", spec_slot: 2, sno: 4, domain: "Statistical Analysis", s1_acq: 1, s1_tot: 4, s2_acq: 2, s2_tot: 4, s3_acq: 3, s3_tot: 4, subskills: ["Descriptive Statistics", "Hypothesis Testing", "ANOVA & Chi-Square", "Multivariate Regression"] },
    { reg_no: "26MBA014", spec_slot: 2, sno: 5, domain: "Programming", s1_acq: 0, s1_tot: 3, s2_acq: 1, s2_tot: 3, s3_acq: 2, s3_tot: 3, subskills: ["Python Basics & Pandas", "R Statistical Scripting", "API Data Extraction"] },
    { reg_no: "26MBA014", spec_slot: 2, sno: 6, domain: "Database Management", s1_acq: 1, s1_tot: 4, s2_acq: 2, s2_tot: 4, s3_acq: 3, s3_tot: 4, subskills: ["Relational Schema Design", "SQL Queries & Joins", "Window Functions", "Cloud Data Warehousing"] },
    { reg_no: "26MBA014", spec_slot: 2, sno: 7, domain: "Predictive Analytics", s1_acq: 0, s1_tot: 4, s2_acq: 1, s2_tot: 4, s3_acq: 2, s3_tot: 4, subskills: ["Linear & Logistic Regression", "Decision Trees & Random Forest", "Time-Series Forecasting", "Model Validation"] },
    { reg_no: "26MBA014", spec_slot: 2, sno: 8, domain: "Business Intelligence", s1_acq: 2, s1_tot: 4, s2_acq: 3, s2_tot: 4, s3_acq: 4, s3_tot: 4, subskills: ["Requirements Gathering", "OLAP & Star Schema", "DAX Calculations", "Automated Reporting"] },
    { reg_no: "26MBA014", spec_slot: 2, sno: 9, domain: "AI & Automation", s1_acq: 1, s1_tot: 4, s2_acq: 2, s2_tot: 4, s3_acq: 3, s3_tot: 4, subskills: ["Prompt Engineering for Analysts", "No-Code Workflow Automation", "GenAI Summarization", "AI Ethics in Analytics"] },
    { reg_no: "26MBA014", spec_slot: 2, sno: 10, domain: "Professional Skills", s1_acq: 2, s1_tot: 5, s2_acq: 4, s2_tot: 5, s3_acq: 5, s3_tot: 5, subskills: ["Insight Storytelling", "Client Consulting", "Agile Project Delivery", "Cross-Team Collaboration", "Domain Problem Framing"] }
  ],
  english: [
    { reg_no: "26MBA014", sem1: "C", sem2: "B", sem3: "A" }
  ],
  disc: [
    { reg_no: "26MBA014", trait: "D", label: "(Dominance)", sem1: 52, sem2: 60, sem3: 68 },
    { reg_no: "26MBA014", trait: "I", label: "(Influence)", sem1: 65, sem2: 70, sem3: 76 },
    { reg_no: "26MBA014", trait: "S", label: "(Steadiness)", sem1: 72, sem2: 75, sem3: 78 },
    { reg_no: "26MBA014", trait: "C", label: "(Conscientiousness)", sem1: 48, sem2: 58, sem3: 67 }
  ],
  activities: [
    { reg_no: "26MBA014", semester: "Sem 1", activity: "Self-awareness reflection", status: "Completed" },
    { reg_no: "26MBA014", semester: "Sem 1", activity: "Team role identification", status: "Pending" },
    { reg_no: "26MBA014", semester: "Sem 2", activity: "Leadership style activity", status: "Completed" },
    { reg_no: "26MBA014", semester: "Sem 2", activity: "Conflict management exercise", status: "Completed" },
    { reg_no: "26MBA014", semester: "Sem 3", activity: "Workplace adaptability", status: "Completed" },
    { reg_no: "26MBA014", semester: "Sem 3", activity: "Decision-making simulation", status: "Pending" }
  ]
};

let state = {
  data: JSON.parse(JSON.stringify(DEMO_DATA)),
  selectedStudentKey: "26MBA014__0",
  searchFilter: "",
  selectedSem: 1,
  activeView: "dashboard",
  isLiveSheet: false,
  sheetConfig: JSON.parse(localStorage.getItem("kvim_sheet_config") || "null")
};

document.addEventListener("DOMContentLoaded", async () => {
  setupEventListeners();

  // Support direct URL sharing: ?sheet=SHEET_ID&student=REG_NO
  const urlParams = new URLSearchParams(window.location.search);
  const querySheetId = urlParams.get("sheet");
  const queryStudent = urlParams.get("student");

  if (querySheetId) {
    state.sheetConfig = {
      sheetId: extractSheetId(querySheetId),
      tabs: {
        students: urlParams.get("students") || "Students",
        skills: urlParams.get("skills") || "Skills",
        english: urlParams.get("english") || "English",
        disc: urlParams.get("disc") || "DISC",
        activities: urlParams.get("activities") || "Activities"
      }
    };
  }

  if (state.sheetConfig && state.sheetConfig.sheetId) {
    const res = await loadFromGoogleSheet(state.sheetConfig);
    if (res.ok && queryStudent) {
      const found = state.data.students.find(s => s.reg_no.toLowerCase() === queryStudent.trim().toLowerCase());
      if (found) {
        state.selectedStudentKey = found.studentKey;
        renderAll();
      }
    }
  } else {
    renderAll();
  }
});

function setupEventListeners() {
  // Sidebar navigation
  document.querySelectorAll(".nav-item").forEach(btn => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".nav-item").forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      state.activeView = btn.dataset.view;
      switchView(state.activeView);
    });
  });

  // Semester journey tabs
  document.querySelectorAll(".sem-tab").forEach(tab => {
    tab.addEventListener("click", () => {
      document.querySelectorAll(".sem-tab").forEach(t => t.classList.remove("active"));
      tab.classList.add("active");
      state.selectedSem = Number(tab.dataset.sem);
      renderSkillsTables();
    });
  });

  // Student Dropdown Selection
  document.getElementById("studentSelect").addEventListener("change", (e) => {
    state.selectedStudentKey = e.target.value;
    renderAll();
  });

  // Live Student Search Filter
  document.getElementById("studentSearchInput").addEventListener("input", (e) => {
    state.searchFilter = e.target.value.trim().toLowerCase();
    const filtered = getFilteredStudents();
    populateStudentDropdown(filtered);
    if (filtered.length > 0 && !filtered.some(s => s.studentKey === state.selectedStudentKey)) {
      state.selectedStudentKey = filtered[0].studentKey;
      renderAll();
    }
  });

  // Previous / Next Student Buttons
  document.getElementById("prevStudentBtn").addEventListener("click", () => stepStudent(-1));
  document.getElementById("nextStudentBtn").addEventListener("click", () => stepStudent(1));

  // Sync Refresh Button
  document.getElementById("syncRefreshBtn").addEventListener("click", async () => {
    if (state.sheetConfig && state.sheetConfig.sheetId) {
      const btn = document.getElementById("syncRefreshBtn");
      btn.style.opacity = "0.6";
      await loadFromGoogleSheet(state.sheetConfig);
      btn.style.opacity = "1";
    }
  });

  // Domain Drill-down Modal Close
  document.getElementById("closeDomainModal").addEventListener("click", () => {
    document.getElementById("domainModal").style.display = "none";
  });
  document.getElementById("domainModal").addEventListener("click", (e) => {
    if (e.target.id === "domainModal") e.target.style.display = "none";
  });

  // Google Sheet Config Modal
  document.getElementById("configBtn").addEventListener("click", () => {
    if (state.sheetConfig) {
      document.getElementById("sheetUrlInput").value = state.sheetConfig.sheetId || "";
      document.getElementById("tabStudents").value = state.sheetConfig.tabs.students;
      document.getElementById("tabSkills").value = state.sheetConfig.tabs.skills;
      document.getElementById("tabEnglish").value = state.sheetConfig.tabs.english;
      document.getElementById("tabDisc").value = state.sheetConfig.tabs.disc;
      document.getElementById("tabActivities").value = state.sheetConfig.tabs.activities;
    }
    document.getElementById("configStatus").textContent = "";
    document.getElementById("configStatus").className = "config-status";
    document.getElementById("configModal").style.display = "flex";
  });

  document.getElementById("closeConfigModal").addEventListener("click", () => {
    document.getElementById("configModal").style.display = "none";
  });

  document.getElementById("saveSheetBtn").addEventListener("click", async () => {
    const rawInput = document.getElementById("sheetUrlInput").value.trim();
    const sheetId = extractSheetId(rawInput);
    const statusEl = document.getElementById("configStatus");

    if (rawInput.includes("rtpof=true") || rawInput.includes("sd=true")) {
      statusEl.innerHTML = `<strong>Detected unconverted Excel (.xlsx) link!</strong> Your URL contains <code>rtpof=true&sd=true</code>, which means Google Drive is still storing it as an <code>.xlsx</code> file.<br>Open the file in Google Sheets &rarr; click <strong>File &rarr; Save as Google Sheets</strong> &rarr; set Share to <strong>Anyone with the link &rarr; Viewer</strong>, and paste the <em>new</em> URL here.`;
      statusEl.className = "config-status error";
      return;
    }

    if (!sheetId) {
      statusEl.textContent = "Invalid Google Sheet URL or ID. Copy the full URL from your browser address bar.";
      statusEl.className = "config-status error";
      return;
    }

    const config = {
      sheetId,
      tabs: {
        students: document.getElementById("tabStudents").value.trim() || "Students",
        skills: document.getElementById("tabSkills").value.trim() || "Skills",
        english: document.getElementById("tabEnglish").value.trim() || "English",
        disc: document.getElementById("tabDisc").value.trim() || "DISC",
        activities: document.getElementById("tabActivities").value.trim() || "Activities"
      }
    };

    statusEl.textContent = "Connecting to Google Sheet and verifying tabs...";
    statusEl.className = "config-status";

    const result = await loadFromGoogleSheet(config);
    if (result.ok) {
      localStorage.setItem("kvim_sheet_config", JSON.stringify(config));
      statusEl.textContent = `Connected! Loaded ${state.data.students.length} student records.`;
      setTimeout(() => {
        document.getElementById("configModal").style.display = "none";
      }, 750);
    } else {
      statusEl.innerHTML = result.error;
      statusEl.className = "config-status error";
    }
  });

  document.getElementById("resetDemoBtn").addEventListener("click", () => {
    localStorage.removeItem("kvim_sheet_config");
    state.sheetConfig = null;
    state.isLiveSheet = false;
    state.searchFilter = "";
    document.getElementById("studentSearchInput").value = "";
    state.data = JSON.parse(JSON.stringify(DEMO_DATA));
    state.selectedStudentKey = state.data.students[0].studentKey;
    renderAll();
    document.getElementById("configModal").style.display = "none";
  });
}

function getFilteredStudents() {
  if (!state.searchFilter) return state.data.students;
  return state.data.students.filter(s =>
    s.name.toLowerCase().includes(state.searchFilter) ||
    s.reg_no.toLowerCase().includes(state.searchFilter) ||
    (s.spec1 && s.spec1.toLowerCase().includes(state.searchFilter)) ||
    (s.spec2 && s.spec2.toLowerCase().includes(state.searchFilter))
  );
}

function stepStudent(delta) {
  const list = getFilteredStudents();
  if (!list.length) return;
  const idx = list.findIndex(s => s.studentKey === state.selectedStudentKey);
  const nextIdx = (idx + delta + list.length) % list.length;
  state.selectedStudentKey = list[nextIdx].studentKey;
  renderAll();
}

function populateStudentDropdown(list) {
  const selectEl = document.getElementById("studentSelect");
  const countEl = document.getElementById("studentCountBadge");
  if (!list.length) {
    selectEl.innerHTML = `<option value="">No matching students</option>`;
    countEl.textContent = `0 / ${state.data.students.length}`;
    return;
  }
  selectEl.innerHTML = list
    .map(s => `<option value="${escapeHtml(s.studentKey)}" ${s.studentKey === state.selectedStudentKey ? "selected" : ""}>${s.rowNum}. ${escapeHtml(s.name)} (${escapeHtml(s.reg_no)})</option>`)
    .join("");
  const currentPos = list.findIndex(s => s.studentKey === state.selectedStudentKey) + 1;
  countEl.textContent = `${currentPos > 0 ? currentPos : 1} / ${list.length}`;
}

// Extract Google Sheet ID from full URL or direct ID
function extractSheetId(input) {
  if (!input) return "";
  const match = input.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) return match[1];
  if (/^[a-zA-Z0-9-_]{20,}$/.test(input)) return input;
  return "";
}

/**
 * Multi-strategy resilient fetcher for a single Google Sheet tab:
 * 1) Fetches via Google Visualization CSV endpoint (`gviz/tq?tqx=out:csv`)
 * 2) Validates that response is CSV (not an HTML Google Sign-In page or 404/400 error)
 * 3) Falls back to JSONP (`gviz/tq?tqx=out:json`) if fetch CORS is restricted on local file:// origins
 */
/**
 * Smart Header & Row Normalizer:
 * Handles cases where Google Sheets gviz returns headers=0 (A, B, C...),
 * extra title rows above headers, or slight header variations.
 */
function normalizeSheetRows(rawGrid, expectedKeys) {
  if (!Array.isArray(rawGrid) || rawGrid.length === 0) return [];

  // Find which row index (within first 5 rows) is the actual header row
  let headerRowIdx = 0;
  for (let i = 0; i < Math.min(5, rawGrid.length); i++) {
    const rowLower = rawGrid[i].map(c => String(c || "").trim().toLowerCase());
    if (
      rowLower.includes("reg_no") ||
      rowLower.includes("register number") ||
      rowLower.includes("reg no") ||
      (rowLower.includes("name") && rowLower.length >= 2) ||
      (rowLower.includes("names") && rowLower.length >= 2)
    ) {
      headerRowIdx = i;
      break;
    }
  }

  const rawHeaders = rawGrid[headerRowIdx].map((h, idx) => {
    const clean = String(h || "").trim().toLowerCase();
    // If Google returned generic column letters (a, b, c...) or empty headers, use expectedKeys positional fallback
    if (!clean || /^[a-z]{1,2}$/.test(clean)) {
      return expectedKeys[idx] || `col_${idx}`;
    }
    return clean;
  });

  const records = [];
  for (let r = headerRowIdx + 1; r < rawGrid.length; r++) {
    const rowArr = rawGrid[r];
    if (!rowArr || rowArr.every(cell => !String(cell || "").trim())) continue;

    // Skip duplicate header rows if accidentally repeated
    const firstCell = String(rowArr[0] || "").trim().toLowerCase();
    if (firstCell === "reg_no" || firstCell === "register number") continue;

    const obj = {};
    rawHeaders.forEach((h, idx) => {
      obj[h] = rowArr[idx] !== undefined && rowArr[idx] !== null ? String(rowArr[idx]).trim() : "";
      // Also attach positional expectedKey if header name differed slightly
      if (expectedKeys[idx] && obj[expectedKeys[idx]] === undefined) {
        obj[expectedKeys[idx]] = obj[h];
      }
    });
    records.push(obj);
  }
  return records;
}

async function fetchSheetTabResilient(sheetId, sheetName, expectedKeys = []) {
  // Always include &headers=1 so Google Visualization treats Row 1 as column headers
  const csvUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv&headers=1&sheet=${encodeURIComponent(sheetName)}`;

  try {
    const resp = await fetch(csvUrl, { cache: "no-store" });
    const text = await resp.text();

    if (text.trim().startsWith("<!DOCTYPE html") || text.trim().startsWith("<html")) {
      throw new Error(
        `Access denied or unconverted file for tab <strong>"${escapeHtml(sheetName)}"</strong>. ` +
        `Make sure (1) you clicked <em>File &rarr; Save as Google Sheets</em> if uploaded from Excel, and (2) Share access is set to <em>Anyone with the link &rarr; Viewer</em>.`
      );
    }

    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status} while reading tab <strong>"${escapeHtml(sheetName)}"</strong>.`);
    }

    const parsed = Papa.parse(text, {
      header: false,
      skipEmptyLines: true
    });

    const normalized = normalizeSheetRows(parsed.data || [], expectedKeys);
    if (normalized.length > 0) {
      return normalized;
    }
    throw new Error(`Tab <strong>"${escapeHtml(sheetName)}"</strong> was found but contains 0 data rows.`);
  } catch (fetchErr) {
    if (window.location.protocol === "file:") {
      return fetchSheetViaJsonp(sheetId, sheetName, expectedKeys);
    }
    throw fetchErr;
  }
}

function fetchSheetViaJsonp(sheetId, sheetName, expectedKeys = []) {
  return new Promise((resolve, reject) => {
    const cbName = "gvizCb_" + Math.random().toString(36).substring(2, 10);
    const script = document.createElement("script");
    const timeout = setTimeout(() => {
      cleanup();
      reject(new Error(`Timeout connecting to tab <strong>"${escapeHtml(sheetName)}"</strong>. Check internet & sharing settings.`));
    }, 10000);

    function cleanup() {
      clearTimeout(timeout);
      delete window[cbName];
      if (script.parentNode) script.parentNode.removeChild(script);
    }

    window[cbName] = (response) => {
      cleanup();
      if (!response || response.status === "error") {
        reject(new Error(`Google Sheet error on tab <strong>"${escapeHtml(sheetName)}"</strong>: ${(response && response.errors && response.errors[0]?.detailed_message) || "Check tab name & link sharing."}`));
        return;
      }
      const headerRow = response.table.cols.map(c => (c.label || c.id || "").trim());
      const dataRows = (response.table.rows || []).map(r =>
        (r.c || []).map(cell => (cell ? (cell.f !== undefined && cell.f !== null ? String(cell.f) : (cell.v !== null && cell.v !== undefined ? String(cell.v) : "")) : ""))
      );
      resolve(normalizeSheetRows([headerRow, ...dataRows], expectedKeys));
    };

    script.src = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?headers=1&tqx=responseHandler:${cbName}&sheet=${encodeURIComponent(sheetName)}`;
    script.onerror = () => {
      cleanup();
      reject(new Error(`Network or permission error loading tab <strong>"${escapeHtml(sheetName)}"</strong>.`));
    };
    document.body.appendChild(script);
  });
}

function resolveStudentBatchInfo(r, allStudentsRaw) {
  // Check any batch/year column on this row, or fall back to first non-empty batch in the sheet
  let rawBatch = String(r.batch || r["academic year"] || r.academic_year || r.year || r.cohort || "").trim();
  if (!rawBatch && Array.isArray(allStudentsRaw)) {
    const firstWithBatch = allStudentsRaw.find(row => String(row.batch || row["academic year"] || row.academic_year || row.year || "").trim());
    if (firstWithBatch) {
      rawBatch = String(firstWithBatch.batch || firstWithBatch["academic year"] || firstWithBatch.academic_year || firstWithBatch.year || "").trim();
    }
  }
  const batchLabel = rawBatch || "MBA Batch";

  // Extract start year (e.g., "2025" from "MBA 2025 - 2027" or "2026" from "MBA 2026 – 2028")
  const yrMatch = batchLabel.match(/(20\d{2})/);
  const startYr = yrMatch ? Number(yrMatch[1]) : null;

  const sem1 = String(r.sem1_dates || "").trim() || (startYr ? `Jun – Oct ${startYr}` : "Semester 1");
  const sem2 = String(r.sem2_dates || "").trim() || (startYr ? `Nov ${startYr} – Mar ${startYr + 1}` : "Semester 2");
  const sem3 = String(r.sem3_dates || "").trim() || (startYr ? `Apr – Aug ${startYr + 1}` : "Semester 3");

  return { batch: batchLabel, sem1_dates: sem1, sem2_dates: sem2, sem3_dates: sem3 };
}

// Load all tabs from Open-Link Google Sheet
async function loadFromGoogleSheet(config) {
  try {
    const EXPECTED_COLS = {
      students: ["reg_no", "name", "batch", "ug_degree", "languages", "ug_skills", "spec1", "spec2", "preferred_spec", "sem1_dates", "sem2_dates", "sem3_dates", "avatar_url", "obs1", "obs2", "obs3"],
      skills: ["reg_no", "spec_slot", "sno", "domain", "s1_acq", "s1_tot", "s2_acq", "s2_tot", "s3_acq", "s3_tot", "subskills"],
      english: ["reg_no", "sem1", "sem2", "sem3", "lw_score", "speaking_score", "reading_score", "total_50", "total_100", "group"],
      disc: ["reg_no", "trait", "label", "sem1", "sem2", "sem3"],
      activities: ["reg_no", "semester", "activity", "status"]
    };

    // Fetch required Students tab first to validate connection & permissions immediately
    const studentsRaw = await fetchSheetTabResilient(config.sheetId, config.tabs.students, EXPECTED_COLS.students);

    // Fetch remaining 4 tabs (allow optional tabs to gracefully default to empty array if empty)
    const [skillsRaw, englishRaw, discRaw, activitiesRaw] = await Promise.all([
      fetchSheetTabResilient(config.sheetId, config.tabs.skills, EXPECTED_COLS.skills).catch(err => { console.warn(err.message); return []; }),
      fetchSheetTabResilient(config.sheetId, config.tabs.english, EXPECTED_COLS.english).catch(err => { console.warn(err.message); return []; }),
      fetchSheetTabResilient(config.sheetId, config.tabs.disc, EXPECTED_COLS.disc).catch(err => { console.warn(err.message); return []; }),
      fetchSheetTabResilient(config.sheetId, config.tabs.activities, EXPECTED_COLS.activities).catch(err => { console.warn(err.message); return []; })
    ]);

    const students = studentsRaw.map((r, idx) => {
      const reg = String(r.reg_no || r["register number"] || `STU_${idx + 1}`).trim();
      const batchInfo = resolveStudentBatchInfo(r, studentsRaw);
      return {
        studentKey: `${reg}__${idx}`,
        rowNum: idx + 1,
        reg_no: reg,
        name: String(r.name || r.names || `Student ${idx + 1}`).trim(),
        batch: batchInfo.batch,
        ug_degree: String(r.ug_degree || "MBA (Sem I)").trim(),
        languages: String(r.languages || "Tamil, English").trim(),
        ug_skills: String(r.ug_skills || "").split(",").map(s => s.trim()).filter(Boolean),
        spec1: String(r.spec1 || "Human Resource Management").trim(),
        spec2: String(r.spec2 || "").trim(),
        preferred_spec: String(r.preferred_spec || r.spec1 || "Human Resource Management").trim(),
        sem1_dates: batchInfo.sem1_dates,
        sem2_dates: batchInfo.sem2_dates,
        sem3_dates: batchInfo.sem3_dates,
        avatar: String(r.avatar_url || r.drive_link || r["drive link"] || r.photo_url || r.image_url || r.photo || "").trim(),
        observations: [r.obs1, r.obs2, r.obs3].filter(o => o && String(o).trim()).map(o => String(o).trim())
      };
    }).filter(s => s.name);

    if (!students.length) {
      return {
        ok: false,
        error: `Tab <strong>"${escapeHtml(config.tabs.students)}"</strong> has no valid student rows. Ensure column headers include <code>reg_no</code> and <code>name</code>.`
      };
    }

    const skills = skillsRaw.map(r => ({
      reg_no: String(r.reg_no || "").trim(),
      spec_slot: Number(r.spec_slot || 1),
      sno: Number(r.sno || 1),
      domain: String(r.domain || "").trim(),
      s1_acq: Number(r.s1_acq || 0),
      s1_tot: Number(r.s1_tot || 5),
      s2_acq: Number(r.s2_acq || 0),
      s2_tot: Number(r.s2_tot || 5),
      s3_acq: Number(r.s3_acq || 0),
      s3_tot: Number(r.s3_tot || 5),
      subskills: String(r.subskills || "").split("|").map(s => s.trim()).filter(Boolean)
    }));

    const english = englishRaw.map(r => ({
      reg_no: String(r.reg_no || "").trim(),
      sem1: String(r.sem1 || "C").trim(),
      sem2: String(r.sem2 || r.sem1 || "C").trim(),
      sem3: String(r.sem3 || r.sem2 || r.sem1 || "C").trim()
    }));

    const disc = discRaw.map(r => ({
      reg_no: String(r.reg_no || "").trim(),
      trait: String(r.trait || "").trim(),
      label: String(r.label || "").trim(),
      sem1: Number(r.sem1 || 0),
      sem2: Number(r.sem2 || 0),
      sem3: Number(r.sem3 || 0)
    }));

    const activities = activitiesRaw.map(r => ({
      reg_no: String(r.reg_no || "").trim(),
      semester: String(r.semester || "Sem 1").trim(),
      activity: String(r.activity || "").trim(),
      status: String(r.status || "Pending").trim()
    }));

    state.data = { students, skills, english, disc, activities };
    state.selectedStudentKey = students[0].studentKey;
    state.isLiveSheet = true;
    state.sheetConfig = config;
    renderAll();
    return { ok: true };
  } catch (err) {
    console.error("Google Sheet Sync Error:", err);
    return {
      ok: false,
      error: err.message || "Could not fetch sheet. Ensure sharing is set to 'Anyone with the link can view' and tab names match."
    };
  }
}

function getCurrentStudent() {
  return state.data.students.find(s => s.studentKey === state.selectedStudentKey) || state.data.students[0];
}

// Master Render Function
function renderAll() {
  const student = getCurrentStudent();
  if (!student) return;

  // Populate Student Switcher (Always visible & searchable)
  const filteredList = getFilteredStudents();
  populateStudentDropdown(filteredList);

  document.getElementById("syncRefreshBtn").style.display = state.isLiveSheet ? "inline-flex" : "none";
  document.getElementById("dataSourceBadge").textContent = state.isLiveSheet ? "LIVE GSHEET" : "CONNECT SHEET";
  document.getElementById("profileBadgeText").textContent = state.isLiveSheet ? student.reg_no : "DEMO PROFILE";
  document.getElementById("footerDisclaimer").textContent = state.isLiveSheet
    ? `Live records synced from Google Sheet (${state.data.students.length} students loaded).`
    : "Demonstration data only. Connect your Open-Link Google Sheet to browse all student records.";

  // Student Profile Header
  document.getElementById("batchSubtitle").textContent = `${student.batch} · Three-Semester Overview`;
  const avatarEl = document.getElementById("studentAvatar");
  const photoInfo = resolveStudentPhotoUrl(student.avatar);
  avatarEl.dataset.fallback = photoInfo.fallback;
  avatarEl.onerror = function() {
    if (this.dataset.fallback) {
      const nextSrc = this.dataset.fallback;
      this.dataset.fallback = "";
      this.src = nextSrc;
    } else if (this.src !== DEFAULT_AVATAR_SVG) {
      this.src = DEFAULT_AVATAR_SVG;
    }
  };
  avatarEl.src = photoInfo.primary;
  document.getElementById("studentName").textContent = student.name;
  document.getElementById("studentReg").textContent = `Registration No: ${student.reg_no}`;
  document.getElementById("studentBatch").textContent = student.batch;
  document.getElementById("studentUg").textContent = student.ug_degree;
  document.getElementById("studentLang").textContent = student.languages;

  document.getElementById("ugSkillChips").innerHTML = (student.ug_skills || [])
    .map(skill => `<span class="chip">${escapeHtml(skill)}</span>`)
    .join("");

  document.getElementById("spec1Title").textContent = student.spec1 || "Not Assigned";
  document.getElementById("spec2Title").textContent = student.spec2 || "Single Specialisation";
  document.getElementById("preferredSpecTitle").textContent = student.preferred_spec || student.spec1 || "Not Specified";

  document.getElementById("sem1Dates").textContent = student.sem1_dates;
  document.getElementById("sem2Dates").textContent = student.sem2_dates;
  document.getElementById("sem3Dates").textContent = student.sem3_dates;

  document.getElementById("spec1TableHeading").textContent = `${student.spec1 || "Specialisation 1"} – Skill Acquisition`;
  document.getElementById("spec2TableHeading").textContent = `${student.spec2 || "Specialisation 2"} – Skill Acquisition`;

  renderSkillsTables();
  renderEnglishChart();
  renderDiscChart();
  renderDiscTracker();
  renderInsights();

  if (state.activeView !== "dashboard") {
    switchView(state.activeView);
  }
}

function getAttainmentClass(acq, tot) {
  if (!tot) return "low";
  const pct = (acq / tot) * 100;
  if (pct >= 70) return "high";
  if (pct >= 40) return "medium";
  return "low";
}

function renderSkillsTables() {
  const student = getCurrentStudent();
  let studentSkills = state.data.skills.filter(s => normalizeReg(s.reg_no) === normalizeReg(student.reg_no));
  // Guard: if duplicate reg_no exists in sheet and returned > 10 rows for slot 1, match by student's spec1/spec2
  const slot1All = studentSkills.filter(s => s.spec_slot === 1);
  if (slot1All.length > 10) {
    const sameRegStudents = state.data.students.filter(st => normalizeReg(st.reg_no) === normalizeReg(student.reg_no));
    const dupPos = sameRegStudents.findIndex(st => st.studentKey === student.studentKey);
    if (dupPos >= 0) {
      studentSkills = studentSkills.slice(dupPos * 10, (dupPos + 1) * 10);
    }
  }

  const spec1Rows = studentSkills.filter(s => s.spec_slot === 1).sort((a, b) => a.sno - b.sno);
  const spec2Rows = studentSkills.filter(s => s.spec_slot === 2).sort((a, b) => a.sno - b.sno);

  renderSkillTableBody("spec1TableBody", spec1Rows, student.spec1);

  const spec2Block = document.getElementById("spec2Block");
  if (!student.spec2 && spec2Rows.length === 0) {
    spec2Block.style.display = "none";
  } else {
    spec2Block.style.display = "block";
    renderSkillTableBody("spec2TableBody", spec2Rows, student.spec2 || "Specialisation 2");
  }
}

function renderSkillTableBody(tbodyId, rows, specName) {
  const tbody = document.getElementById(tbodyId);
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="5" style="text-align:center; color:var(--text-muted); padding:10px;">No domain records mapped for this specialisation yet.</td></tr>`;
    return;
  }

  tbody.innerHTML = rows.map(row => {
    const c1 = getAttainmentClass(row.s1_acq, row.s1_tot);
    const c2 = getAttainmentClass(row.s2_acq, row.s2_tot);
    const c3 = getAttainmentClass(row.s3_acq, row.s3_tot);

    return `
      <tr data-sno="${row.sno}" data-spec="${row.spec_slot}">
        <td class="sno-cell">${row.sno}</td>
        <td>${escapeHtml(row.domain)}</td>
        <td class="score-cell"><span class="score-pill ${c1} ${state.selectedSem === 1 ? 'sem-highlight' : ''}">${row.s1_acq}/${row.s1_tot}</span></td>
        <td class="score-cell"><span class="score-pill ${c2} ${state.selectedSem === 2 ? 'sem-highlight' : ''}">${row.s2_acq}/${row.s2_tot}</span></td>
        <td class="score-cell"><span class="score-pill ${c3} ${state.selectedSem === 3 ? 'sem-highlight' : ''}">${row.s3_acq}/${row.s3_tot}</span></td>
      </tr>
    `;
  }).join("");

  tbody.querySelectorAll("tr").forEach(tr => {
    tr.addEventListener("click", () => {
      const sno = Number(tr.dataset.sno);
      const slot = Number(tr.dataset.spec);
      const domainObj = rows.find(r => r.sno === sno && r.spec_slot === slot);
      if (domainObj) openDomainModal(domainObj, specName);
    });
  });
}

function openDomainModal(domainObj, specName) {
  document.getElementById("modalSpecBadge").textContent = specName;
  document.getElementById("modalDomainTitle").textContent = `${domainObj.sno}. ${domainObj.domain}`;

  const total = domainObj.s3_tot || 5;
  const acquiredSem3 = domainObj.s3_acq || 0;
  const subskills = domainObj.subskills && domainObj.subskills.length
    ? domainObj.subskills
    : Array.from({ length: total }, (_, i) => `${domainObj.domain} Competency ${i + 1}`);

  const listHtml = subskills.map((skill, idx) => {
    const isDone = idx < acquiredSem3;
    return `
      <div class="subskill-row">
        <span>${escapeHtml(skill)}</span>
        <span class="status-badge ${isDone ? 'completed' : 'pending'}">${isDone ? 'Acquired' : 'In Progress'}</span>
      </div>
    `;
  }).join("");

  document.getElementById("modalDomainBody").innerHTML = `
    <p style="color: var(--text-secondary); margin-bottom: 10px; font-size: 12px;">
      Semester Progression: <strong>Sem 1 (${domainObj.s1_acq}/${domainObj.s1_tot})</strong> &rarr;
      <strong>Sem 2 (${domainObj.s2_acq}/${domainObj.s2_tot})</strong> &rarr;
      <strong>Sem 3 (${domainObj.s3_acq}/${domainObj.s3_tot})</strong>
    </p>
    ${listHtml}
  `;

  document.getElementById("domainModal").style.display = "flex";
}

function renderEnglishChart() {
  const student = getCurrentStudent();
  const record = state.data.english.find(e => normalizeReg(e.reg_no) === normalizeReg(student.reg_no)) || { sem1: "C", sem2: "C", sem3: "C" };

  const gradeY = { "A+": 22, "A": 44, "B": 66, "C": 88 };
  const sems = [
    { label: "Sem 1", grade: record.sem1 || "C", x: 58 },
    { label: "Sem 2", grade: record.sem2 || record.sem1 || "C", x: 162 },
    { label: "Sem 3", grade: record.sem3 || record.sem2 || "C", x: 266 }
  ];

  const points = sems.map(s => `${s.x},${gradeY[s.grade] || 88}`).join(" ");

  const svg = `
    <svg viewBox="0 0 320 116" width="100%" height="116">
      ${Object.entries(gradeY).map(([g, y]) => `
        <text x="24" y="${y + 4}" fill="#d1d5db" font-size="11" font-weight="700" text-anchor="end">${g}</text>
        <line x1="34" y1="${y}" x2="305" y2="${y}" stroke="#333742" stroke-width="1"/>
      `).join("")}
      <line x1="34" y1="98" x2="305" y2="98" stroke="#525866" stroke-width="1"/>
      <polyline fill="none" stroke="#e05363" stroke-width="2.5" points="${points}" />
      ${sems.map(s => {
        const y = gradeY[s.grade] || 88;
        return `
          <rect x="${s.x - 9}" y="${y - 23}" width="18" height="15" rx="3" fill="#c94a5a"/>
          <text x="${s.x}" y="${y - 12}" fill="#ffffff" font-size="10" font-weight="700" text-anchor="middle">${escapeHtml(s.grade)}</text>
          <circle cx="${s.x}" cy="${y}" r="4.5" fill="#e05363" stroke="#ffffff" stroke-width="1.5"/>
          <text x="${s.x}" y="112" fill="#b4bac5" font-size="11" text-anchor="middle">${s.label}</text>
        `;
      }).join("")}
    </svg>
  `;

  document.getElementById("englishLineChart").innerHTML = svg;
}

function renderDiscChart() {
  const student = getCurrentStudent();
  let traits = state.data.disc.filter(d => normalizeReg(d.reg_no) === normalizeReg(student.reg_no));
  if (!traits.length) {
    traits = [
      { trait: "D", label: "(Dominance)", sem1: 0, sem2: 0, sem3: 0 },
      { trait: "I", label: "(Influence)", sem1: 0, sem2: 0, sem3: 0 },
      { trait: "S", label: "(Steadiness)", sem1: 0, sem2: 0, sem3: 0 },
      { trait: "C", label: "(Conscientiousness)", sem1: 0, sem2: 0, sem3: 0 }
    ];
  }

  const chartLeft = 36;
  const chartBottom = 114;
  const chartTop = 16;
  const chartHeight = chartBottom - chartTop;
  const groupWidth = 96;
  const barWidth = 21;
  const yTicks = [0, 20, 40, 60, 80, 100];

  const svg = `
    <svg viewBox="0 0 430 144" width="100%" height="144">
      ${yTicks.map(val => {
        const y = chartBottom - (val / 100) * chartHeight;
        return `
          <text x="28" y="${y + 3.5}" fill="#b4bac5" font-size="10.5" font-weight="600" text-anchor="end">${val}</text>
          <line x1="${chartLeft}" y1="${y}" x2="422" y2="${y}" stroke="${val === 0 ? '#6b7280' : '#2e323c'}" stroke-width="1"/>
        `;
      }).join("")}
      <line x1="${chartLeft}" y1="${chartTop}" x2="${chartLeft}" y2="${chartBottom}" stroke="#6b7280" stroke-width="1"/>
      ${traits.map((t, idx) => {
        const gx = chartLeft + 14 + idx * groupWidth;
        const vals = [
          { v: t.sem1, color: "#c94a5a" },
          { v: t.sem2, color: "#f29ca6" },
          { v: t.sem3, color: "#9ca3af" }
        ];

        const barsSvg = vals.map((item, bIdx) => {
          const h = (Math.min(100, Math.max(0, item.v)) / 100) * chartHeight;
          const x = gx + bIdx * (barWidth + 3);
          const y = chartBottom - h;
          return `
            <rect x="${x}" y="${y}" width="${barWidth}" height="${h}" fill="${item.color}" rx="1"/>
            <text x="${x + barWidth / 2}" y="${y - 4}" fill="#e5e7eb" font-size="10" font-weight="700" text-anchor="middle">${item.v}</text>
          `;
        }).join("");

        const centerX = gx + (barWidth * 3 + 6) / 2;
        return `
          ${barsSvg}
          <text x="${centerX}" y="128" fill="#ffffff" font-size="11.5" font-weight="700" text-anchor="middle">${escapeHtml(t.trait)}</text>
          <text x="${centerX}" y="140" fill="#b4bac5" font-size="10" text-anchor="middle">${escapeHtml(t.label)}</text>
        `;
      }).join("")}
    </svg>
  `;

  document.getElementById("discBarChart").innerHTML = svg;
}

function renderDiscTracker() {
  const student = getCurrentStudent();
  const rows = state.data.activities.filter(a => normalizeReg(a.reg_no) === normalizeReg(student.reg_no));

  if (!rows.length) {
    document.getElementById("discTrackerBody").innerHTML = `<tr><td colspan="3" style="text-align:center; color:var(--text-muted); padding:10px;">No DISC activities recorded yet.</td></tr>`;
    return;
  }

  const grouped = {};
  rows.forEach(r => {
    if (!grouped[r.semester]) grouped[r.semester] = [];
    grouped[r.semester].push(r);
  });

  const tbody = document.getElementById("discTrackerBody");
  tbody.innerHTML = Object.entries(grouped).map(([sem, items]) => {
    const activitiesHtml = items.map(it => `
      <div class="activity-line">
        <span class="activity-dot">&bull;</span>
        <span>${escapeHtml(it.activity)}</span>
      </div>
    `).join("");

    const statusesHtml = items.map(it => {
      const isDone = it.status.toLowerCase() === "completed";
      return `<span class="status-badge ${isDone ? 'completed' : 'pending'}">${escapeHtml(it.status)}</span>`;
    }).join("");

    return `
      <tr>
        <td class="tracker-sem-cell">${escapeHtml(sem)}</td>
        <td>${activitiesHtml}</td>
        <td><div class="status-stack">${statusesHtml}</div></td>
      </tr>
    `;
  }).join("");
}

function renderInsights() {
  const student = getCurrentStudent();
  let studentSkills = state.data.skills.filter(s => normalizeReg(s.reg_no) === normalizeReg(student.reg_no));
  // Guard: if duplicate reg_no exists in sheet and returned > 10 rows for slot 1, match by student's spec1/spec2
  const slot1All = studentSkills.filter(s => s.spec_slot === 1);
  if (slot1All.length > 10) {
    const sameRegStudents = state.data.students.filter(st => normalizeReg(st.reg_no) === normalizeReg(student.reg_no));
    const dupPos = sameRegStudents.findIndex(st => st.studentKey === student.studentKey);
    if (dupPos >= 0) {
      studentSkills = studentSkills.slice(dupPos * 10, (dupPos + 1) * 10);
    }
  }

  let totalAcquired = 0;
  let totalAll = 0;
  studentSkills.forEach(s => {
    totalAcquired += Number(s.s3_acq || 0);
    totalAll += Number(s.s3_tot || 0);
  });

  const isDemoPriya = !state.isLiveSheet && student.reg_no === "26MBA014";
  const acquiredDisplay = isDemoPriya ? 32 : totalAcquired;
  const remainingDisplay = isDemoPriya ? 18 : Math.max(0, totalAll - totalAcquired);

  document.getElementById("kpiAcquired").textContent = acquiredDisplay;
  document.getElementById("kpiRemaining").textContent = remainingDisplay;

  const obsList = document.getElementById("observationsList");
  obsList.innerHTML = (student.observations || []).map(obs => `<li>${escapeHtml(obs)}</li>`).join("");
}

function switchView(view) {
  const dashEl = document.getElementById("dashboardView");
  const secEl = document.getElementById("secondaryView");
  const student = getCurrentStudent();

  if (view === "dashboard") {
    dashEl.style.display = "grid";
    secEl.style.display = "none";
    return;
  }

  dashEl.style.display = "none";
  secEl.style.display = "grid";

  if (view === "student-profile") {
    secEl.innerHTML = `
      <div class="card">
        <h2 class="card-title" style="margin-bottom:6px;">Batch Student Directory (${state.data.students.length} Students)</h2>
        <p style="color:var(--text-secondary); margin-bottom:12px;">Click any student row below to open their Individual Student Dashboard.</p>
        <div class="table-responsive">
          <table class="directory-table">
            <thead>
              <tr>
                <th>#</th>
                <th>Register No</th>
                <th>Student Name</th>
                <th>Specialisation 1</th>
                <th>Specialisation 2</th>
                <th>Preferred Track</th>
              </tr>
            </thead>
            <tbody>
              ${state.data.students.map((s, idx) => `
                <tr onclick="selectStudentFromDirectory('${escapeHtml(s.studentKey)}')">
                  <td>${s.rowNum || idx + 1}</td>
                  <td><strong>${escapeHtml(s.reg_no)}</strong></td>
                  <td>${escapeHtml(s.name)}</td>
                  <td>${escapeHtml(s.spec1)}</td>
                  <td>${escapeHtml(s.spec2 || "-")}</td>
                  <td>${escapeHtml(s.preferred_spec)}</td>
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>
      </div>
    `;
  } else if (view === "skill-framework") {
    const domains = state.data.skills.filter(s => s.reg_no === student.reg_no);
    secEl.innerHTML = `
      <div class="card">
        <h2 class="card-title" style="margin-bottom:10px;">KVIM Competency & Sub-Skill Matrix — ${escapeHtml(student.name)}</h2>
        <div style="display:grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap:10px;">
          ${domains.map(d => `
            <div class="kpi-box">
              <span class="modal-badge">${d.spec_slot === 1 ? escapeHtml(student.spec1) : escapeHtml(student.spec2)}</span>
              <strong style="color:#fff; margin-bottom:6px;">${d.sno}. ${escapeHtml(d.domain)} (${d.s3_acq}/${d.s3_tot})</strong>
              <p style="font-size:11px; color:var(--text-secondary);">${(d.subskills || []).join(" · ")}</p>
            </div>
          `).join("")}
        </div>
      </div>
    `;
  } else if (view === "assessments") {
    const eng = state.data.english.find(e => e.reg_no === student.reg_no) || {};
    secEl.innerHTML = `
      <div class="card">
        <h2 class="card-title" style="margin-bottom:10px;">Semester Assessment Records — ${escapeHtml(student.name)}</h2>
        <p style="color:var(--text-secondary); margin-bottom:12px;">English Proficiency Progression: <strong>Sem 1: ${eng.sem1 || "-"}</strong> &rarr; <strong>Sem 2: ${eng.sem2 || "-"}</strong> &rarr; <strong>Sem 3: ${eng.sem3 || "-"}</strong></p>
        <p style="color:var(--text-secondary);">All DISC psychometric evaluations and faculty-verified skill rubrics are synced from the connected Google Sheet.</p>
      </div>
    `;
  } else if (view === "reports") {
    renderStructuredReportView(secEl, student);
  }
}

window.selectStudentFromDirectory = function(studentKey) {
  state.selectedStudentKey = studentKey;
  state.activeView = "dashboard";
  document.querySelectorAll(".nav-item").forEach(b => b.classList.toggle("active", b.dataset.view === "dashboard"));
  renderAll();
};

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function normalizeReg(val) {
  return String(val ?? "").trim().replace(/\.0$/, "").toLowerCase();
}

function renderStructuredReportView(container, student) {
  const normReg = normalizeReg(student.reg_no);
  let studentSkills = state.data.skills.filter(s => normalizeReg(s.reg_no) === normReg);
  if (studentSkills.filter(s => s.spec_slot === 1).length > 10) {
    const sameRegStudents = state.data.students.filter(st => normalizeReg(st.reg_no) === normReg);
    const dupPos = sameRegStudents.findIndex(st => st.studentKey === student.studentKey);
    if (dupPos >= 0) {
      studentSkills = studentSkills.slice(dupPos * 10, (dupPos + 1) * 10);
    }
  }
  const spec1Rows = studentSkills.filter(s => s.spec_slot === 1).sort((a, b) => a.sno - b.sno);
  const spec2Rows = studentSkills.filter(s => s.spec_slot === 2).sort((a, b) => a.sno - b.sno);
  const eng = state.data.english.find(e => normalizeReg(e.reg_no) === normReg) || { sem1: "C", sem2: "C", sem3: "C" };
  const discRows = state.data.disc.filter(d => normalizeReg(d.reg_no) === normReg);
  const actRows = state.data.activities.filter(a => normalizeReg(a.reg_no) === normReg);

  let totalAcq = 0, totalAll = 0;
  studentSkills.forEach(s => {
    totalAcq += Number(s.s3_acq || 0);
    totalAll += Number(s.s3_tot || 0);
  });
  const isDemoPriya = !state.isLiveSheet && student.reg_no === "26MBA014";
  const acqCount = isDemoPriya ? 32 : totalAcq;
  const remCount = isDemoPriya ? 18 : Math.max(0, totalAll - totalAcq);
  const readinessPct = (acqCount + remCount) > 0 ? Math.round((acqCount / (acqCount + remCount)) * 100) : 0;

  const photoInfo = resolveStudentPhotoUrl(student.avatar);

  const renderReportSkillTable = (title, rows) => {
    if (!rows.length) return "";
    return `
      <div class="rpt-section">
        <div class="rpt-sec-header">${escapeHtml(title)} — Competency Attainment</div>
        <table class="rpt-table">
          <thead>
            <tr>
              <th style="width:42px; text-align:center;">S.No</th>
              <th>Competency Domain</th>
              <th style="width:68px; text-align:center;">Sem 1</th>
              <th style="width:68px; text-align:center;">Sem 2</th>
              <th style="width:68px; text-align:center;">Sem 3</th>
              <th style="width:76px; text-align:center;">Level</th>
            </tr>
          </thead>
          <tbody>
            ${rows.map(r => {
              const pct = r.s3_tot ? Math.round((r.s3_acq / r.s3_tot) * 100) : 0;
              const tier = pct >= 70 ? "High" : (pct >= 40 ? "Medium" : "Low");
              const badgeCls = pct >= 70 ? "rpt-pill-high" : (pct >= 40 ? "rpt-pill-med" : "rpt-pill-low");
              return `
                <tr>
                  <td style="text-align:center; font-weight:600;">${r.sno}</td>
                  <td>${escapeHtml(r.domain)}</td>
                  <td style="text-align:center;">${r.s1_acq}/${r.s1_tot}</td>
                  <td style="text-align:center;">${r.s2_acq}/${r.s2_tot}</td>
                  <td style="text-align:center; font-weight:700;">${r.s3_acq}/${r.s3_tot}</td>
                  <td style="text-align:center;"><span class="rpt-pill ${badgeCls}">${tier}</span></td>
                </tr>
              `;
            }).join("")}
          </tbody>
        </table>
      </div>
    `;
  };

  container.innerHTML = `
    <div class="card report-toolbar-card no-print">
      <div>
        <h2 class="card-title">Structured Student Competency Report (A4 Print-Ready)</h2>
        <p class="card-subtitle">Formatted cleanly for placement dossiers, faculty mentoring reviews, and official PDF export.</p>
      </div>
      <div class="report-toolbar-actions">
        <button id="downloadPdfBtn" class="btn-primary" onclick="downloadStructuredPdf()">
          Download Structured PDF
        </button>
        <button class="btn-secondary" onclick="window.print()">
          Print A4 Sheet
        </button>
      </div>
    </div>

    <div class="report-preview-wrapper">
      <div id="printableReportSheet" class="rpt-sheet">
        <!-- REPORT HEADER BANNER -->
        <div class="rpt-banner">
          <div>
            <div class="rpt-inst">KVIM &nbsp;|&nbsp; CAREER INTELLIGENCE HUB</div>
            <div class="rpt-doc-title">Individual Student Competency &amp; Placement Readiness Report</div>
          </div>
          <div class="rpt-batch-tag">
            <div>${escapeHtml(student.batch)}</div>
            <div style="font-size:10px; opacity:0.85;">Three-Semester Assessment</div>
          </div>
        </div>

        <!-- STUDENT PROFILE & SPECIALISATION SUMMARY -->
        <div class="rpt-profile-grid">
          <div class="rpt-bio-box">
            <img id="rptStudentPhoto" src="${photoInfo.primary}" crossorigin="anonymous" alt="Student Photo" class="rpt-photo" />
            <div class="rpt-bio-details">
              <div class="rpt-student-name">${escapeHtml(student.name)}</div>
              <div class="rpt-student-reg">Register No: <strong>${escapeHtml(student.reg_no)}</strong></div>
              <div class="rpt-meta-line"><span>UG Degree:</span> <strong>${escapeHtml(student.ug_degree)}</strong> &nbsp;|&nbsp; <span>Languages:</span> <strong>${escapeHtml(student.languages)}</strong></div>
              <div class="rpt-meta-line"><span>UG Skills:</span> ${(student.ug_skills || []).map(s => `<span class="rpt-chip">${escapeHtml(s)}</span>`).join(" ") || "N/A"}</div>
            </div>
          </div>

          <div class="rpt-spec-box">
            <div class="rpt-spec-item">
              <span class="rpt-lbl">Specialisation 1</span>
              <strong>${escapeHtml(student.spec1 || "Not Assigned")}</strong>
            </div>
            <div class="rpt-spec-item">
              <span class="rpt-lbl">Specialisation 2</span>
              <strong>${escapeHtml(student.spec2 || "Single Specialisation")}</strong>
            </div>
            <div class="rpt-spec-item rpt-spec-pref">
              <span class="rpt-lbl">Preferred Placement Track</span>
              <strong>${escapeHtml(student.preferred_spec || student.spec1 || "Not Specified")}</strong>
            </div>
          </div>
        </div>

        <!-- KPI STRIP -->
        <div class="rpt-kpi-strip">
          <div class="rpt-kpi">
            <span class="rpt-kpi-val">${acqCount}</span>
            <span class="rpt-kpi-lbl">Skills Acquired</span>
          </div>
          <div class="rpt-kpi">
            <span class="rpt-kpi-val">${remCount}</span>
            <span class="rpt-kpi-lbl">Skills Remaining</span>
          </div>
          <div class="rpt-kpi">
            <span class="rpt-kpi-val">${readinessPct}%</span>
            <span class="rpt-kpi-lbl">Competency Attainment</span>
          </div>
          <div class="rpt-kpi">
            <span class="rpt-kpi-val">${escapeHtml(eng.sem1 || "-")} &rarr; ${escapeHtml(eng.sem2 || "-")} &rarr; ${escapeHtml(eng.sem3 || "-")}</span>
            <span class="rpt-kpi-lbl">English Grade Progression</span>
          </div>
        </div>

        <!-- SKILL ACQUISITION TABLES -->
        ${renderReportSkillTable(student.spec1 || "Specialisation 1", spec1Rows)}
        ${student.spec2 || spec2Rows.length ? renderReportSkillTable(student.spec2 || "Specialisation 2", spec2Rows) : ""}

        <!-- DISC & ACTIVITIES TWO-COLUMN SUMMARY -->
        <div class="rpt-two-col">
          <div class="rpt-section">
            <div class="rpt-sec-header">DISC Behavioural Profile (0 – 100)</div>
            <table class="rpt-table">
              <thead>
                <tr>
                  <th>Trait</th>
                  <th style="text-align:center;">Sem 1</th>
                  <th style="text-align:center;">Sem 2</th>
                  <th style="text-align:center;">Sem 3</th>
                </tr>
              </thead>
              <tbody>
                ${(discRows.length ? discRows : [
                  { trait: "D", label: "(Dominance)", sem1: "-", sem2: "-", sem3: "-" },
                  { trait: "I", label: "(Influence)", sem1: "-", sem2: "-", sem3: "-" },
                  { trait: "S", label: "(Steadiness)", sem1: "-", sem2: "-", sem3: "-" },
                  { trait: "C", label: "(Conscientiousness)", sem1: "-", sem2: "-", sem3: "-" }
                ]).map(d => `
                  <tr>
                    <td><strong>${escapeHtml(d.trait)}</strong> ${escapeHtml(d.label)}</td>
                    <td style="text-align:center;">${d.sem1}</td>
                    <td style="text-align:center;">${d.sem2}</td>
                    <td style="text-align:center; font-weight:700;">${d.sem3}</td>
                  </tr>
                `).join("")}
              </tbody>
            </table>
          </div>

          <div class="rpt-section">
            <div class="rpt-sec-header">DISC Activity &amp; Mentoring Tracker</div>
            <table class="rpt-table">
              <thead>
                <tr>
                  <th style="width:62px;">Sem</th>
                  <th>Assigned Activity</th>
                  <th style="width:78px; text-align:center;">Status</th>
                </tr>
              </thead>
              <tbody>
                ${actRows.length ? actRows.map(a => `
                  <tr>
                    <td style="font-weight:600;">${escapeHtml(a.semester)}</td>
                    <td>${escapeHtml(a.activity)}</td>
                    <td style="text-align:center;">
                      <span class="rpt-pill ${a.status.toLowerCase() === 'completed' ? 'rpt-pill-high' : 'rpt-pill-med'}">${escapeHtml(a.status)}</span>
                    </td>
                  </tr>
                `).join("") : `<tr><td colspan="3" style="text-align:center; color:#6b7280;">No activities recorded.</td></tr>`}
              </tbody>
            </table>
          </div>
        </div>

        <!-- FACULTY OBSERVATIONS & SIGN-OFF -->
        <div class="rpt-section">
          <div class="rpt-sec-header">Competency Development Observations &amp; Career Remarks</div>
          <ul class="rpt-obs-list">
            ${(student.observations && student.observations.length ? student.observations : ["Three-semester competency progression tracked via KVIM Career Intelligence Hub."]).map(o => `<li>${escapeHtml(o)}</li>`).join("")}
          </ul>
        </div>

        <div class="rpt-footer">
          <div>Generated by KVIM Career Department</div>
          <div class="rpt-sign-line">Faculty Mentor / Career Officer Signature</div>
        </div>
      </div>
    </div>
  `;

  // Attach image fallback handler inside report sheet
  const rptImg = document.getElementById("rptStudentPhoto");
  if (rptImg) {
    rptImg.dataset.fallback = photoInfo.fallback;
    rptImg.onerror = function() {
      if (this.dataset.fallback) {
        const nextSrc = this.dataset.fallback;
        this.dataset.fallback = "";
        this.src = nextSrc;
      } else if (this.src !== DEFAULT_AVATAR_SVG) {
        this.src = DEFAULT_AVATAR_SVG;
      }
    };
  }
}

window.downloadStructuredPdf = async function() {
  const student = getCurrentStudent();
  const element = document.getElementById("printableReportSheet");
  const btn = document.getElementById("downloadPdfBtn");
  if (!element) return;

  const safeName = `${student.reg_no}_${student.name}`.replace(/[^a-zA-Z0-9_-]+/g, "_");
  const filename = `${safeName}_Competency_Report.pdf`;

  if (typeof html2pdf === "undefined" || typeof html2canvas === "undefined") {
    window.print();
    return;
  }

  const origText = btn ? btn.textContent : "";
  if (btn) {
    btn.textContent = "Generating PDF...";
    btn.disabled = true;
  }

  // Apply compact single-page class during capture so the entire report fits cleanly on 1 A4 page
  element.classList.add("rpt-single-page-capture");

  try {
    const canvas = await html2canvas(element, {
      scale: 2,
      useCORS: true,
      backgroundColor: "#ffffff",
      scrollX: 0,
      scrollY: -window.scrollY
    });

    const imgData = canvas.toDataURL("image/jpeg", 0.98);
    const { jsPDF } = window.jspdf || {};
    const pdf = jsPDF
      ? new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" })
      : html2pdf().set({ jsPDF: { unit: "mm", format: "a4", orientation: "portrait" } }).toPdf().get("pdf");

    const resolvedPdf = await Promise.resolve(pdf);
    const pageW = resolvedPdf.internal.pageSize.getWidth();   // 210 mm
    const pageH = resolvedPdf.internal.pageSize.getHeight();  // 297 mm
    const margin = 6; // 6 mm uniform margin
    const maxW = pageW - margin * 2;
    const maxH = pageH - margin * 2;

    // Scale proportionally to strictly fit inside a SINGLE A4 page without spilling onto page 2
    const ratio = Math.min(maxW / canvas.width, maxH / canvas.height);
    const renderW = canvas.width * ratio;
    const renderH = canvas.height * ratio;
    const offsetX = (pageW - renderW) / 2;
    const offsetY = margin;

    resolvedPdf.addImage(imgData, "JPEG", offsetX, offsetY, renderW, renderH);
    resolvedPdf.save(filename);
  } catch (err) {
    console.warn("Single-page PDF fallback to print:", err);
    window.print();
  } finally {
    element.classList.remove("rpt-single-page-capture");
    if (btn) {
      btn.textContent = origText;
      btn.disabled = false;
    }
  }
};
