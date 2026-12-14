(() => {
  // Application state
  const state = {
    labFiles: [],       // { id, fileName, label, rowsByRoll: Map<roll, {roll, name, email, totalMarks}> }
    assessFiles: [],    // { id, fileName, label, maxScore, sections: Set<string>, rowsByRoll: Map<roll, {roll, name, email, section, score}> }
    aatFiles: [],       // { id, fileName, label, maxScore, sections: Set<string>, rowsByRoll: Map<roll, {roll, name, email, section, score}> }
    activeTab: "combined",
    labMaxMarks: 20,
    filterMode: "match-labs",
    selectedSection: "A",
    rollPrefix: "",
    roundingMode: "round",
    includeWeeklyCols: false,
    searchQuery: "",
    sortBy: "roll-asc",
  };

  // DOM references
  const el = {
    cdnWarning: document.getElementById("cdnWarning"),
    labWeekPill: document.getElementById("labWeekPill"),
    assessWeekPill: document.getElementById("assessWeekPill"),
    aatWeekPill: document.getElementById("aatWeekPill"),
    clearAllBtn: document.getElementById("clearAllBtn"),
    labMaxInput: document.getElementById("labMaxInput"),
    labDropzone: document.getElementById("labDropzone"),
    labFileInput: document.getElementById("labFileInput"),
    labFileList: document.getElementById("labFileList"),
    assessDropzone: document.getElementById("assessDropzone"),
    assessFileInput: document.getElementById("assessFileInput"),
    assessFileList: document.getElementById("assessFileList"),
    aatDropzone: document.getElementById("aatDropzone"),
    aatFileInput: document.getElementById("aatFileInput"),
    aatFileList: document.getElementById("aatFileList"),
    filterMode: document.getElementById("filterMode"),
    sectionPickerGroup: document.getElementById("sectionPickerGroup"),
    sectionSelect: document.getElementById("sectionSelect"),
    rollPrefixGroup: document.getElementById("rollPrefixGroup"),
    rollPrefixInput: document.getElementById("rollPrefixInput"),
    roundingMode: document.getElementById("roundingMode"),
    includeWeeklyCols: document.getElementById("includeWeeklyCols"),
    statsBar: document.getElementById("statsBar"),
    statCount: document.getElementById("statCount"),
    statLabAvg: document.getElementById("statLabAvg"),
    statAssessAvg: document.getElementById("statAssessAvg"),
    statAatAvg: document.getElementById("statAatAvg"),
    statTotalAvg: document.getElementById("statTotalAvg"),
    tabs: document.querySelectorAll(".tab"),
    searchInput: document.getElementById("searchInput"),
    sortSelect: document.getElementById("sortSelect"),
    downloadCurrentBtn: document.getElementById("downloadCurrentBtn"),
    downloadAllBtn: document.getElementById("downloadAllBtn"),
    emptyState: document.getElementById("emptyState"),
    tableWrapper: document.getElementById("tableWrapper"),
    reportThead: document.getElementById("reportThead"),
    reportTbody: document.getElementById("reportTbody"),
  };

  if (typeof XLSX === "undefined") {
    el.cdnWarning.classList.remove("hidden");
  }
  if (typeof pdfjsLib !== "undefined") {
    pdfjsLib.GlobalWorkerOptions.workerSrc =
      "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
  }

  // ---------- Helpers ----------

  function normalizeHeader(h) {
    return String(h || "")
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, " ")
      .trim();
  }

  function normalizeRoll(val) {
    return String(val || "").trim().toUpperCase();
  }

  function cleanName(val) {
    return String(val || "").trim().replace(/\s+/g, " ");
  }

  function toNumber(val) {
    if (typeof val === "number" && Number.isFinite(val)) return val;
    const n = parseFloat(String(val || "").replace(/,/g, "").trim());
    return Number.isFinite(n) ? n : 0;
  }

  function findColumnKey(headers, candidates) {
    const normalizedMap = new Map();
    for (const h of headers) {
      normalizedMap.set(normalizeHeader(h), h);
    }
    for (const cand of candidates) {
      if (normalizedMap.has(cand)) return normalizedMap.get(cand);
    }
    for (const cand of candidates) {
      for (const [norm, original] of normalizedMap.entries()) {
        if (norm.includes(cand)) return original;
      }
    }
    return null;
  }

  function applyRounding(value, mode) {
    if (value === null || value === undefined || Number.isNaN(value)) return 0;
    if (mode === "ceil") return Math.ceil(value - 1e-9);
    if (mode === "round") return Math.round(value);
    return Math.round(value * 100) / 100;
  }

  function formatDisplay(value, mode) {
    if (value === null || value === undefined) return "-";
    return mode === "decimal" ? value.toFixed(2) : String(value);
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function makeWeekLabel(fileName, index, prefix) {
    const base = fileName.replace(/\.[^.]+$/, "").replace(/[_-]+/g, " ").trim();
    if (base.length <= 18) return base;
    return `${prefix} ${index + 1}`;
  }

  // ---------- Parsing ----------

  async function readWorkbookRows(file) {
    if (typeof XLSX === "undefined") {
      throw new Error("SheetJS library is not loaded.");
    }
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const firstSheetName = workbook.SheetNames[0];
    if (!firstSheetName) return [];
    const sheet = workbook.Sheets[firstSheetName];
    return XLSX.utils.sheet_to_json(sheet, { defval: "" });
  }

  async function loadPdfDocument(buffer) {
    if (typeof pdfjsLib === "undefined") {
      throw new Error("PDF.js library is not loaded. Check your internet connection and refresh.");
    }
    const disableWorker = window.location.protocol === "file:";
    try {
      return await pdfjsLib.getDocument({ data: buffer, disableWorker }).promise;
    } catch (err) {
      if (!disableWorker) {
        return await pdfjsLib.getDocument({ data: buffer, disableWorker: true }).promise;
      }
      throw err;
    }
  }

  async function parseLabPdfFile(file) {
    const buffer = await file.arrayBuffer();
    const pdf = await loadPdfDocument(buffer);
    const rowsByRoll = new Map();
    const rollRegex = /^(?=[A-Z0-9]*\d)(?=[A-Z0-9]*[A-Z])[A-Z0-9]{7,15}$/i;
    const ignoreTextRegex = /^(roll\s*no\.?|student\s*name|total\s*marks|day\s*to\s*day|internal\s*exam|showing\s+\d+|copyright|save\s*marks|previous|next)$/i;

    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
      const page = await pdf.getPage(pageNum);
      const content = await page.getTextContent();
      const items = content.items
        .map((it) => ({
          str: String(it.str || "").trim(),
          x: it.transform[4],
          y: it.transform[5],
        }))
        .filter((it) => it.str.length > 0);

      let totalMarksX = null;
      let rollHeaderX = null;

      for (const it of items) {
        if (/^total\s*marks$/i.test(it.str)) {
          totalMarksX = it.x;
        } else if (/^total$/i.test(it.str)) {
          const marksSibling = items.find(
            (o) => o !== it && /^marks$/i.test(o.str) && Math.abs(o.y - it.y) <= 5 && o.x > it.x && o.x - it.x < 60
          );
          if (marksSibling) totalMarksX = it.x;
        }
        if (/^roll\s*(no\.?|number)$/i.test(it.str)) {
          rollHeaderX = it.x;
        }
      }

      let rollItems = items.filter((it) => rollRegex.test(it.str));
      if (rollHeaderX !== null) {
        const aligned = rollItems.filter((it) => Math.abs(it.x - rollHeaderX) <= 65);
        if (aligned.length > 0) rollItems = aligned;
      }
      rollItems.sort((a, b) => b.y - a.y);

      for (let i = 0; i < rollItems.length; i++) {
        const rollIt = rollItems[i];
        const prevY = i > 0 ? rollItems[i - 1].y : Infinity;
        const nextY = i < rollItems.length - 1 ? rollItems[i + 1].y : -Infinity;
        const yTop = Math.min(rollIt.y + 14, (rollIt.y + prevY) / 2);
        const yBot = Math.max(rollIt.y - 14, (rollIt.y + nextY) / 2);

        const rowItems = items
          .filter((it) => it.y <= yTop && it.y >= yBot && !ignoreTextRegex.test(it.str))
          .sort((a, b) => a.x - b.x);

        const sameLineNums = rowItems.filter(
          (it) =>
            Math.abs(it.y - rollIt.y) <= 7 &&
            it.x > rollIt.x + 15 &&
            /^-?\d+(?:\.\d+)?$/.test(it.str)
        );
        const numItems =
          sameLineNums.length > 0
            ? sameLineNums
            : rowItems.filter((it) => it.x > rollIt.x + 15 && /^-?\d+(?:\.\d+)?$/.test(it.str));

        let chosenMarkItem = null;
        if (numItems.length > 0) {
          if (totalMarksX !== null) {
            let bestDist = Infinity;
            for (const cand of numItems) {
              const d = Math.abs(cand.x - totalMarksX);
              if (d < bestDist) {
                bestDist = d;
                chosenMarkItem = cand;
              }
            }
            if (bestDist > 90) chosenMarkItem = numItems[numItems.length - 1];
          } else {
            chosenMarkItem = numItems[numItems.length - 1];
          }
        }

        const totalMarks = chosenMarkItem ? Math.max(0, toNumber(chosenMarkItem.str)) : 0;
        const firstMarkX = numItems.length > 0 ? numItems[0].x : Infinity;
        const nameParts = rowItems.filter(
          (it) => it.x > rollIt.x + 15 && it.x < firstMarkX - 5 && /[A-Za-z]/.test(it.str)
        );
        const name = cleanName(nameParts.map((p) => p.str).join(" "));
        const roll = normalizeRoll(rollIt.str);

        const existing = rowsByRoll.get(roll);
        if (!existing || totalMarks > existing.totalMarks) {
          rowsByRoll.set(roll, { roll, name, email: "", totalMarks });
        }
      }
    }

    if (rowsByRoll.size === 0) {
      throw new Error(`Could not detect any Roll Number rows in "${file.name}".`);
    }

    return {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      fileName: file.name,
      label: makeWeekLabel(file.name, state.labFiles.length, "Lab"),
      rowsByRoll,
    };
  }

  async function parseLabFile(file) {
    if (/\.pdf$/i.test(file.name)) {
      return parseLabPdfFile(file);
    }

    const rawRows = await readWorkbookRows(file);
    if (!rawRows.length) {
      throw new Error(`"${file.name}" has no data rows.`);
    }

    const headers = Object.keys(rawRows[0]);
    const rollKey = findColumnKey(headers, ["roll no", "roll number", "roll nd", "username roll no", "username"]);
    const nameKey = findColumnKey(headers, ["student name", "name"]);
    const emailKey = findColumnKey(headers, ["email", "mail"]);
    const marksKey = findColumnKey(headers, ["total marks", "total mark", "marks", "total"]);

    if (!rollKey || !marksKey) {
      throw new Error(`"${file.name}" is missing required columns (Roll No. and Total Marks).`);
    }

    const rowsByRoll = new Map();
    for (const row of rawRows) {
      const roll = normalizeRoll(row[rollKey]);
      if (!roll) continue;
      const name = cleanName(nameKey ? row[nameKey] : "");
      const email = String(emailKey ? row[emailKey] : "").trim();
      const totalMarks = toNumber(row[marksKey]);

      const existing = rowsByRoll.get(roll);
      if (!existing || totalMarks > existing.totalMarks) {
        rowsByRoll.set(roll, { roll, name, email, totalMarks });
      }
    }

    return {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      fileName: file.name,
      label: makeWeekLabel(file.name, state.labFiles.length, "Lab"),
      rowsByRoll,
    };
  }

  async function parseScoreSheet(file, opts) {
    const rawRows = await readWorkbookRows(file);
    if (!rawRows.length) {
      throw new Error(`"${file.name}" has no data rows.`);
    }

    const headers = Object.keys(rawRows[0]);
    const rollKey = findColumnKey(headers, opts.rollCandidates);
    const nameKey = findColumnKey(headers, ["student name", "name"]);
    const emailKey = findColumnKey(headers, ["email", "mail"]);
    const metaKey = findColumnKey(headers, opts.metaCandidates);
    const scoreKey = findColumnKey(headers, opts.scoreCandidates);

    if (!rollKey || !scoreKey) {
      throw new Error(`"${file.name}" is missing required columns (Roll Number and Score).`);
    }

    const rowsByRoll = new Map();
    const sections = new Set();
    let maxScore = 0;

    for (const row of rawRows) {
      const roll = normalizeRoll(row[rollKey]);
      if (!roll) continue;
      const name = cleanName(nameKey ? row[nameKey] : "");
      const email = String(emailKey ? row[emailKey] : "").trim();
      const section = String(metaKey ? row[metaKey] : "").trim().toUpperCase();
      const score = toNumber(row[scoreKey]);

      if (section) sections.add(section);
      if (score > maxScore) maxScore = score;

      const existing = rowsByRoll.get(roll);
      if (!existing || score > existing.score) {
        rowsByRoll.set(roll, { roll, name, email, section, score });
      }
    }

    return {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      fileName: file.name,
      label: makeWeekLabel(file.name, opts.index, opts.defaultPrefix),
      maxScore: maxScore > 0 ? maxScore : 100,
      sections,
      rowsByRoll,
    };
  }

  function parseAssessFile(file) {
    return parseScoreSheet(file, {
      rollCandidates: ["username roll no", "username", "roll no", "roll number"],
      scoreCandidates: ["score", "marks"],
      metaCandidates: ["section", "sec"],
      index: state.assessFiles.length,
      defaultPrefix: "Week",
    });
  }

  function parseAatFile(file) {
    return parseScoreSheet(file, {
      rollCandidates: ["roll number", "roll no", "username roll no", "username"],
      scoreCandidates: ["score", "total marks", "marks", "total"],
      metaCandidates: ["branch", "section", "sec"],
      index: state.aatFiles.length,
      defaultPrefix: "AAT",
    });
  }

  // ---------- Computation ----------

  function getAvailableSections() {
    const all = new Set();
    for (const f of state.assessFiles) {
      for (const s of f.sections) all.add(s);
    }
    return Array.from(all).sort();
  }

  function buildStudentDirectory() {
    const students = new Map(); // roll -> { roll, name }

    const useLabMatching = state.labFiles.length > 0 && state.filterMode === "match-labs";

    if (useLabMatching) {
      for (const f of state.labFiles) {
        for (const [roll, row] of f.rowsByRoll.entries()) {
          if (!students.has(roll)) {
            students.set(roll, { roll, name: row.name || roll });
          } else if (!students.get(roll).name && row.name) {
            students.get(roll).name = row.name;
          }
        }
      }
      return students;
    }

    // If no labs uploaded yet or user explicitly chose "section" filter:
    const prefix = state.rollPrefix.trim().toUpperCase();
    if (state.assessFiles.length > 0) {
      const targetSec = state.selectedSection.trim().toUpperCase();
      for (const f of state.assessFiles) {
        for (const [roll, row] of f.rowsByRoll.entries()) {
          if (targetSec && row.section !== targetSec) continue;
          if (prefix && !roll.startsWith(prefix)) continue;
          if (!students.has(roll)) {
            students.set(roll, { roll, name: row.name || roll });
          }
        }
      }
    } else if (state.aatFiles.length > 0) {
      for (const f of state.aatFiles) {
        for (const [roll, row] of f.rowsByRoll.entries()) {
          if (prefix && !roll.startsWith(prefix)) continue;
          if (!students.has(roll)) {
            students.set(roll, { roll, name: row.name || roll });
          }
        }
      }
    } else if (state.labFiles.length > 0) {
      for (const f of state.labFiles) {
        for (const [roll, row] of f.rowsByRoll.entries()) {
          if (!students.has(roll)) {
            students.set(roll, { roll, name: row.name || roll });
          }
        }
      }
    }

    return students;
  }

  function computeReportRows() {
    const directory = buildStudentDirectory();
    const labCount = state.labFiles.length;
    const assessCount = state.assessFiles.length;
    const aatCount = state.aatFiles.length;
    const mode = state.roundingMode;
    const labMax = state.labMaxMarks > 0 ? state.labMaxMarks : 20;

    const rows = [];
    for (const { roll, name } of directory.values()) {
      const labWeeks = state.labFiles.map((f) => {
        const entry = f.rowsByRoll.get(roll);
        if (!entry) return 0;
        return (entry.totalMarks / labMax) * 20;
      });

      const assessWeeks = state.assessFiles.map((f) => {
        const entry = f.rowsByRoll.get(roll);
        if (!entry) return 0;
        const max = f.maxScore > 0 ? f.maxScore : 1;
        return (entry.score / max) * 10;
      });

      const aatWeeks = state.aatFiles.map((f) => {
        const entry = f.rowsByRoll.get(roll);
        if (!entry) return 0;
        const max = f.maxScore > 0 ? f.maxScore : 1;
        return (entry.score / max) * 10;
      });

      const labRawAvg = labCount > 0 ? labWeeks.reduce((a, b) => a + b, 0) / labCount : null;
      const assessRawAvg = assessCount > 0 ? assessWeeks.reduce((a, b) => a + b, 0) / assessCount : null;
      const aatRawAvg = aatCount > 0 ? aatWeeks.reduce((a, b) => a + b, 0) / aatCount : null;

      const labMarks = labRawAvg !== null ? applyRounding(labRawAvg, mode) : 0;
      const assessMarks = assessRawAvg !== null ? applyRounding(assessRawAvg, mode) : 0;
      const aatMarks = aatRawAvg !== null ? applyRounding(aatRawAvg, mode) : 0;
      const totalMarks =
        mode === "decimal"
          ? Math.round((labMarks + assessMarks + aatMarks) * 100) / 100
          : labMarks + assessMarks + aatMarks;

      rows.push({
        name,
        roll,
        labWeeks: labWeeks.map((v) => applyRounding(v, mode)),
        assessWeeks: assessWeeks.map((v) => applyRounding(v, mode)),
        aatWeeks: aatWeeks.map((v) => applyRounding(v, mode)),
        labMarks,
        assessMarks,
        aatMarks,
        totalMarks,
        hasLab: labCount > 0,
        hasAssess: assessCount > 0,
        hasAat: aatCount > 0,
      });
    }

    return rows;
  }

  function getFilteredSortedRows(allRows, includeSearch = true) {
    const q = includeSearch ? state.searchQuery.trim().toLowerCase() : "";
    let list = q
      ? allRows.filter(
          (r) => r.name.toLowerCase().includes(q) || r.roll.toLowerCase().includes(q)
        )
      : [...allRows];

    list.sort((a, b) => {
      if (state.sortBy === "name-asc") return a.name.localeCompare(b.name);
      if (state.sortBy === "total-desc") {
        const valA =
          state.activeTab === "lab"
            ? a.labMarks
            : state.activeTab === "assessment"
            ? a.assessMarks
            : state.activeTab === "aat"
            ? a.aatMarks
            : a.totalMarks;
        const valB =
          state.activeTab === "lab"
            ? b.labMarks
            : state.activeTab === "assessment"
            ? b.assessMarks
            : state.activeTab === "aat"
            ? b.aatMarks
            : b.totalMarks;
        return valB - valA || a.roll.localeCompare(b.roll);
      }
      return a.roll.localeCompare(b.roll);
    });

    return list;
  }

  // ---------- Rendering ----------

  function renderScoreFileList(files, listEl, kind, prefixLabel, metaPrefix) {
    listEl.innerHTML = "";
    files.forEach((f, idx) => {
      const li = document.createElement("li");
      li.className = "file-item";
      li.innerHTML = `
        <div class="file-meta">
          <span class="file-name" title="${escapeHtml(f.fileName)}">${prefixLabel} ${idx + 1}: ${escapeHtml(f.fileName)}</span>
          <span class="file-info">${f.rowsByRoll.size} total rows &bull; ${metaPrefix}: ${Array.from(f.sections).sort().join(", ") || "-"}</span>
        </div>
        <div class="file-controls">
          <label>
            Max Score:
            <input type="number" min="1" step="1" value="${f.maxScore}" data-score-kind="${kind}" data-score-max="${f.id}" />
          </label>
          <button class="remove-btn" type="button" title="Remove file" data-type="${kind}" data-id="${f.id}">&times;</button>
        </div>
      `;
      listEl.appendChild(li);
    });
  }

  function renderFileLists() {
    const labCount = state.labFiles.length;
    const assessCount = state.assessFiles.length;
    const aatCount = state.aatFiles.length;
    el.labWeekPill.textContent = `Labs: ${labCount} ${labCount === 1 ? "week" : "weeks"}`;
    el.labWeekPill.classList.toggle("active-indigo", labCount > 0);
    el.assessWeekPill.textContent = `Assessments: ${assessCount} ${assessCount === 1 ? "week" : "weeks"}`;
    el.assessWeekPill.classList.toggle("active-emerald", assessCount > 0);
    el.aatWeekPill.textContent = `AAT: ${aatCount} ${aatCount === 1 ? "file" : "files"}`;
    el.aatWeekPill.classList.toggle("active-amber", aatCount > 0);

    el.labFileList.innerHTML = "";
    state.labFiles.forEach((f, idx) => {
      const li = document.createElement("li");
      li.className = "file-item";
      li.innerHTML = `
        <div class="file-meta">
          <span class="file-name" title="${escapeHtml(f.fileName)}">Week ${idx + 1}: ${escapeHtml(f.fileName)}</span>
          <span class="file-info">${f.rowsByRoll.size} students</span>
        </div>
        <div class="file-controls">
          <button class="remove-btn" type="button" title="Remove file" data-type="lab" data-id="${f.id}">&times;</button>
        </div>
      `;
      el.labFileList.appendChild(li);
    });

    renderScoreFileList(state.assessFiles, el.assessFileList, "assess", "Week", "Sections");
    renderScoreFileList(state.aatFiles, el.aatFileList, "aat", "AAT", "Branch/Sec");
  }

  function syncFilterControls() {
    const sections = getAvailableSections();
    if (sections.length > 0) {
      const prev = el.sectionSelect.value;
      el.sectionSelect.innerHTML = sections
        .map((s) => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`)
        .join("");
      if (sections.includes(prev)) {
        el.sectionSelect.value = prev;
      } else if (sections.includes(state.selectedSection)) {
        el.sectionSelect.value = state.selectedSection;
      } else {
        state.selectedSection = sections[0];
        el.sectionSelect.value = sections[0];
      }
    }

    const showSectionInputs = state.filterMode === "section" || state.labFiles.length === 0;
    el.sectionPickerGroup.classList.toggle("hidden", !showSectionInputs || state.assessFiles.length === 0);
    el.rollPrefixGroup.classList.toggle(
      "hidden",
      !showSectionInputs || (state.assessFiles.length === 0 && state.aatFiles.length === 0)
    );
  }

  function getSheetSpec(tab, rows, includeWeeks) {
    const mode = state.roundingMode;

    if (tab === "lab") {
      const cols = [
        { key: "name", label: "Name", isNum: false },
        { key: "roll", label: "Roll Number", isNum: false },
      ];
      if (includeWeeks && state.labFiles.length > 0) {
        state.labFiles.forEach((f, i) => {
          cols.push({ key: `labW_${i}`, label: `Lab W${i + 1} (/20)`, isNum: true });
        });
      }
      cols.push({ key: "labMarks", label: "Lab Marks (/20)", isNum: true });

      const data = rows.map((r) => {
        const obj = { Name: r.name, "Roll Number": r.roll };
        if (includeWeeks) {
          r.labWeeks.forEach((v, i) => {
            obj[`Lab W${i + 1} (/20)`] = v;
          });
        }
        obj["Lab Marks (/20)"] = r.labMarks;
        return { raw: r, exportRow: obj, mode };
      });
      return { cols, data };
    }

    if (tab === "assessment") {
      const cols = [
        { key: "name", label: "Name", isNum: false },
        { key: "roll", label: "Roll Number", isNum: false },
      ];
      if (includeWeeks && state.assessFiles.length > 0) {
        state.assessFiles.forEach((f, i) => {
          cols.push({ key: `assessW_${i}`, label: `Assess W${i + 1} (/10)`, isNum: true });
        });
      }
      cols.push({ key: "assessMarks", label: "Assessment Marks (/10)", isNum: true });

      const data = rows.map((r) => {
        const obj = { Name: r.name, "Roll Number": r.roll };
        if (includeWeeks) {
          r.assessWeeks.forEach((v, i) => {
            obj[`Assess W${i + 1} (/10)`] = v;
          });
        }
        obj["Assessment Marks (/10)"] = r.assessMarks;
        return { raw: r, exportRow: obj, mode };
      });
      return { cols, data };
    }

    if (tab === "aat") {
      const cols = [
        { key: "name", label: "Name", isNum: false },
        { key: "roll", label: "Roll Number", isNum: false },
      ];
      if (includeWeeks && state.aatFiles.length > 0) {
        state.aatFiles.forEach((_, i) => {
          cols.push({ key: `aatW_${i}`, label: `AAT ${i + 1} (/10)`, isNum: true });
        });
      }
      cols.push({ key: "aatMarks", label: "AAT Marks (/10)", isNum: true });

      const data = rows.map((r) => {
        const obj = { Name: r.name, "Roll Number": r.roll };
        if (includeWeeks) {
          r.aatWeeks.forEach((v, i) => {
            obj[`AAT ${i + 1} (/10)`] = v;
          });
        }
        obj["AAT Marks (/10)"] = r.aatMarks;
        return { raw: r, exportRow: obj, mode };
      });
      return { cols, data };
    }

    // Combined report
    const cols = [
      { key: "name", label: "Name", isNum: false },
      { key: "roll", label: "Roll Number", isNum: false },
    ];
    if (includeWeeks) {
      state.labFiles.forEach((_, i) => {
        cols.push({ key: `labW_${i}`, label: `Lab W${i + 1}`, isNum: true });
      });
      state.assessFiles.forEach((_, i) => {
        cols.push({ key: `assessW_${i}`, label: `Assess W${i + 1}`, isNum: true });
      });
      state.aatFiles.forEach((_, i) => {
        cols.push({ key: `aatW_${i}`, label: `AAT ${i + 1}`, isNum: true });
      });
    }
    cols.push(
      { key: "labMarks", label: "Lab Marks", isNum: true },
      { key: "assessMarks", label: "Assessment Marks", isNum: true },
      { key: "aatMarks", label: "AAT Marks", isNum: true },
      { key: "totalMarks", label: "Total Marks", isNum: true }
    );

    const data = rows.map((r) => {
      const obj = { Name: r.name, "Roll Number": r.roll };
      if (includeWeeks) {
        r.labWeeks.forEach((v, i) => {
          obj[`Lab W${i + 1}`] = v;
        });
        r.assessWeeks.forEach((v, i) => {
          obj[`Assess W${i + 1}`] = v;
        });
        r.aatWeeks.forEach((v, i) => {
          obj[`AAT ${i + 1}`] = v;
        });
      }
      obj["Lab Marks"] = r.labMarks;
      obj["Assessment Marks"] = r.assessMarks;
      obj["AAT Marks"] = r.aatMarks;
      obj["Total Marks"] = r.totalMarks;
      return { raw: r, exportRow: obj, mode };
    });

    return { cols, data };
  }

  function renderReport() {
    syncFilterControls();

    const allRows = computeReportRows();
    const visibleRows = getFilteredSortedRows(allRows);
    const hasData = allRows.length > 0;

    el.downloadCurrentBtn.disabled = !hasData;
    el.downloadAllBtn.disabled = !hasData;
    el.statsBar.classList.toggle("hidden", !hasData);
    el.emptyState.classList.toggle("hidden", hasData);
    el.tableWrapper.classList.toggle("hidden", !hasData);

    if (!hasData) {
      el.reportThead.innerHTML = "";
      el.reportTbody.innerHTML = "";
      return;
    }

    // Stats (computed across all matched students, not just search filter)
    const n = allRows.length;
    const avg = (arr) => (arr.reduce((a, b) => a + b, 0) / n).toFixed(2);
    el.statCount.textContent = String(n);
    el.statLabAvg.textContent = state.labFiles.length ? avg(allRows.map((r) => r.labMarks)) : "-";
    el.statAssessAvg.textContent = state.assessFiles.length ? avg(allRows.map((r) => r.assessMarks)) : "-";
    el.statAatAvg.textContent = state.aatFiles.length ? avg(allRows.map((r) => r.aatMarks)) : "-";
    el.statTotalAvg.textContent = avg(allRows.map((r) => r.totalMarks));

    const { cols, data } = getSheetSpec(state.activeTab, visibleRows, state.includeWeeklyCols);

    el.reportThead.innerHTML = `<tr><th>#</th>${cols
      .map((c) => `<th class="${c.isNum ? "num" : ""}">${escapeHtml(c.label)}</th>`)
      .join("")}</tr>`;

    el.reportTbody.innerHTML = data
      .map((item, idx) => {
        const cells = cols
          .map((c) => {
            const val = item.exportRow[c.label];
            const text = c.isNum ? formatDisplay(val, state.roundingMode) : escapeHtml(val);
            return `<td class="${c.isNum ? "num" : ""}">${text}</td>`;
          })
          .join("");
        return `<tr><td>${idx + 1}</td>${cells}</tr>`;
      })
      .join("");
  }

  // ---------- Excel Export ----------

  function buildWorksheetFromSpec(spec) {
    const sheetRows = spec.data.map((d) => d.exportRow);
    const ws = XLSX.utils.json_to_sheet(sheetRows);
    ws["!cols"] = spec.cols.map((c) => ({
      wch: Math.max(c.label.length + 4, c.key === "name" ? 28 : 16),
    }));
    return ws;
  }

  function downloadCurrentReport() {
    const allRows = getFilteredSortedRows(computeReportRows(), false);
    if (!allRows.length) return;

    const wb = XLSX.utils.book_new();
    const spec = getSheetSpec(state.activeTab, allRows, state.includeWeeklyCols);
    const sheetNames = {
      combined: "Combined Report",
      lab: "Lab Report",
      assessment: "Assessment Report",
      aat: "AAT Report",
    };
    XLSX.utils.book_append_sheet(wb, buildWorksheetFromSpec(spec), sheetNames[state.activeTab]);
    const fileNames = {
      combined: "Combined_Report.xlsx",
      lab: "Lab_Report.xlsx",
      assessment: "Assessment_Report.xlsx",
      aat: "AAT_Report.xlsx",
    };
    XLSX.writeFile(wb, fileNames[state.activeTab]);
  }

  function downloadAllReports() {
    const allRows = getFilteredSortedRows(computeReportRows(), false);
    if (!allRows.length) return;

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      buildWorksheetFromSpec(getSheetSpec("combined", allRows, state.includeWeeklyCols)),
      "Combined Report"
    );
    XLSX.utils.book_append_sheet(
      wb,
      buildWorksheetFromSpec(getSheetSpec("lab", allRows, state.includeWeeklyCols)),
      "Lab Report"
    );
    XLSX.utils.book_append_sheet(
      wb,
      buildWorksheetFromSpec(getSheetSpec("assessment", allRows, state.includeWeeklyCols)),
      "Assessment Report"
    );
    XLSX.utils.book_append_sheet(
      wb,
      buildWorksheetFromSpec(getSheetSpec("aat", allRows, state.includeWeeklyCols)),
      "AAT Report"
    );
    XLSX.writeFile(wb, "Complete_Lab_Assessment_AAT_Report.xlsx");
  }

  // ---------- Event Wiring ----------

  async function handleFiles(fileList, kind) {
    const files = Array.from(fileList || []).sort((a, b) =>
      a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: "base" })
    );
    for (const file of files) {
      try {
        if (kind === "lab") {
          state.labFiles.push(await parseLabFile(file));
        } else if (kind === "assess") {
          state.assessFiles.push(await parseAssessFile(file));
        } else {
          state.aatFiles.push(await parseAatFile(file));
        }
      } catch (err) {
        alert(err.message || `Failed to read ${file.name}`);
      }
    }
    const targetArr =
      kind === "lab" ? state.labFiles : kind === "assess" ? state.assessFiles : state.aatFiles;
    targetArr.sort((a, b) =>
      a.fileName.localeCompare(b.fileName, undefined, { numeric: true, sensitivity: "base" })
    );
    renderFileLists();
    renderReport();
  }

  function setupDropzone(dropzone, input, kind) {
    input.addEventListener("change", (e) => {
      handleFiles(e.target.files, kind);
      input.value = "";
    });

    ["dragenter", "dragover"].forEach((evt) => {
      dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        dropzone.classList.add("dragover");
      });
    });

    ["dragleave", "drop"].forEach((evt) => {
      dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        dropzone.classList.remove("dragover");
      });
    });

    dropzone.addEventListener("drop", (e) => {
      handleFiles(e.dataTransfer.files, kind);
    });
  }

  setupDropzone(el.labDropzone, el.labFileInput, "lab");
  setupDropzone(el.assessDropzone, el.assessFileInput, "assess");
  setupDropzone(el.aatDropzone, el.aatFileInput, "aat");

  document.addEventListener("click", (e) => {
    const removeBtn = e.target.closest(".remove-btn");
    if (!removeBtn) return;
    const { type, id } = removeBtn.dataset;
    if (type === "lab") {
      state.labFiles = state.labFiles.filter((f) => f.id !== id);
    } else if (type === "assess") {
      state.assessFiles = state.assessFiles.filter((f) => f.id !== id);
    } else {
      state.aatFiles = state.aatFiles.filter((f) => f.id !== id);
    }
    renderFileLists();
    renderReport();
  });

  document.addEventListener("input", (e) => {
    const maxId = e.target.dataset.scoreMax;
    const kind = e.target.dataset.scoreKind;
    if (!maxId || !kind) return;
    const targetArr = kind === "aat" ? state.aatFiles : state.assessFiles;
    const fileObj = targetArr.find((f) => f.id === maxId);
    if (fileObj) {
      const val = parseFloat(e.target.value);
      if (Number.isFinite(val) && val > 0) {
        fileObj.maxScore = val;
        renderReport();
      }
    }
  });

  el.labMaxInput.addEventListener("input", () => {
    const val = parseFloat(el.labMaxInput.value);
    if (Number.isFinite(val) && val > 0) {
      state.labMaxMarks = val;
      renderReport();
    }
  });

  el.filterMode.addEventListener("change", () => {
    state.filterMode = el.filterMode.value;
    renderReport();
  });

  el.sectionSelect.addEventListener("change", () => {
    state.selectedSection = el.sectionSelect.value;
    renderReport();
  });

  el.rollPrefixInput.addEventListener("input", () => {
    state.rollPrefix = el.rollPrefixInput.value;
    renderReport();
  });

  el.roundingMode.addEventListener("change", () => {
    state.roundingMode = el.roundingMode.value;
    renderReport();
  });

  el.includeWeeklyCols.addEventListener("change", () => {
    state.includeWeeklyCols = el.includeWeeklyCols.checked;
    renderReport();
  });

  el.searchInput.addEventListener("input", () => {
    state.searchQuery = el.searchInput.value;
    renderReport();
  });

  el.sortSelect.addEventListener("change", () => {
    state.sortBy = el.sortSelect.value;
    renderReport();
  });

  el.tabs.forEach((tab) => {
    tab.addEventListener("click", () => {
      el.tabs.forEach((t) => t.classList.remove("active"));
      tab.classList.add("active");
      state.activeTab = tab.dataset.tab;
      renderReport();
    });
  });

  el.downloadCurrentBtn.addEventListener("click", downloadCurrentReport);
  el.downloadAllBtn.addEventListener("click", downloadAllReports);

  el.clearAllBtn.addEventListener("click", () => {
    state.labFiles = [];
    state.assessFiles = [];
    state.aatFiles = [];
    state.searchQuery = "";
    el.searchInput.value = "";
    renderFileLists();
    renderReport();
  });

  renderReport();
})();
