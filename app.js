// ====================================================
// PRINTING PRODUCTION SUITE - v2.0
// Multi-device responsive, multi-format import
// ====================================================

// ===== Shared Utilities =====
// Production is planned in half-day blocks, always rounded up.
const roundUpHalfDay = (days) => Math.ceil(days * 2) / 2;
const fmtInt = (n) => Number(n).toLocaleString("en-US");
const fmtPrice = (n) => "$" + Number(n).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const getVal = (id, fallback) => {
  const el = document.getElementById(id);
  if (!el) return fallback;
  const v = parseFloat(el.value);
  return isNaN(v) || v <= 0 ? fallback : v;
};
const sanitize = (str) => String(str || "").replace(/[<>"'&]/g, "").trim();
const isPositiveInt = (v) => Number.isInteger(v) && v > 0;
function normalizeMaterial(raw) {
  const clean = sanitize(raw);
  if (!clean) return "WF 80g";
  if (clean.toUpperCase() === "WF") return "WF 80g";
  if (/^\d+\s*G$/i.test(clean)) return `WF ${clean.replace(/\s+/g, "").toLowerCase()}`;
  const m = clean.match(/^(WF|MT|GL)\s*(\d+)\s*G$/i);
  if (m) return `${m[1].toUpperCase()} ${m[2]}g`;
  return clean;
}
function getBaseMaterial(mat) {
  const upper = String(mat || "WF").trim().toUpperCase();
  if (upper.startsWith("MT")) return "MT";
  if (upper.startsWith("GL")) return "GL";
  return "WF";
}
const renderGroupBadge = (group) => {
  const clean = sanitize(group);
  return clean ? `<span class="badge group-badge">${clean}</span>` : '<span class="text-muted">—</span>';
};
function groupBooksByFaculty(books) {
  const hasGroups = books.some((b) => sanitize(b.group));
  if (!hasGroups) {
    return [{ name: "", label: "", books }];
  }
  const map = new Map();
  books.forEach((b) => {
    const name = sanitize(b.group);
    if (!map.has(name)) map.set(name, []);
    map.get(name).push(b);
  });
  const sections = [];
  let idx = 1;
  for (const [name, items] of map.entries()) {
    if (!name) continue;
    const label = /^\d+[\.\)]\s+/.test(name) ? name : `${idx}. ${name}`;
    sections.push({ name, label, books: items });
    idx++;
  }
  if (map.has("")) {
    sections.push({ name: "", label: `${idx}. Other / Unassigned`, books: map.get("") });
  }
  return sections;
}
function renderFacultySectionRow(label, colCount, bookCount, totalQty, totalDays = null) {
  const daysPart = totalDays !== null && totalDays !== undefined
    ? ` · <span class="faculty-days-pill">${totalDays} Day${Number(totalDays) === 1 ? "" : "s"}</span>`
    : "";
  return `<tr class="faculty-section-row"><td colspan="${colCount}" class="text-start"><div class="d-flex justify-content-between align-items-center flex-wrap gap-2"><span>${sanitize(label)}</span><span class="faculty-section-meta">${bookCount} book${bookCount > 1 ? "s" : ""} · Qty ${fmtInt(totalQty)}${daysPart}</span></div></td></tr>`;
}
function updateGroupDatalist(listId, groups) {
  const el = document.getElementById(listId);
  if (!el) return;
  const unique = [...new Set(groups.map((g) => sanitize(g)).filter(Boolean))];
  el.innerHTML = unique.map((g) => `<option value="${g}"></option>`).join("");
}

// ====================================================
// FILE IMPORT ENGINE (CSV, TXT, XLSX/XLS)
// ====================================================
const FileImporter = {
  /**
   * Parse a file into rows of data
   * Supports: .csv, .txt (tab/comma separated), .xlsx, .xls
   * Returns: { rows: [[col1, col2, ...], ...], errors: [], warnings: [] }
   */
  async parseFile(file) {
    const ext = file.name.split(".").pop().toLowerCase();
    const result = { rows: [], errors: [], warnings: [] };

    if (!["csv", "txt", "xlsx", "xls"].includes(ext)) {
      result.errors.push(`Unsupported file type: .${ext}. Use .csv, .txt, .xlsx, or .xls`);
      return result;
    }

    // File size check (max 5MB)
    if (file.size > 5 * 1024 * 1024) {
      result.errors.push("File too large (max 5MB)");
      return result;
    }

    try {
      if (ext === "xlsx" || ext === "xls") {
        return await this.parseExcel(file, result);
      } else {
        return await this.parseText(file, ext, result);
      }
    } catch (e) {
      result.errors.push("Failed to read file: " + e.message);
      return result;
    }
  },

  async parseExcel(file, result) {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = function (e) {
        try {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: "array" });
          const sheet = workbook.Sheets[workbook.SheetNames[0]];
          const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });

          // Filter out completely empty rows
          result.rows = rows.filter((r) => r.some((cell) => String(cell).trim() !== ""));
          resolve(result);
        } catch (err) {
          result.errors.push("Excel parse error: " + err.message);
          resolve(result);
        }
      };
      reader.onerror = () => {
        result.errors.push("Could not read file");
        resolve(result);
      };
      reader.readAsArrayBuffer(file);
    });
  },

  async parseText(file, ext, result) {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = function (e) {
        const text = e.target.result;
        const lines = text.trim().split(/\r?\n/);

        lines.forEach((line) => {
          if (!line.trim()) return;
          // Auto-detect delimiter: tab, semicolon, or comma
          let delimiter = ",";
          if (line.includes("\t")) delimiter = "\t";
          else if (line.includes(";")) delimiter = ";";

          const cols = line.split(delimiter).map((c) => c.trim());
          if (cols.some((c) => c !== "")) {
            result.rows.push(cols);
          }
        });

        resolve(result);
      };
      reader.onerror = () => {
        result.errors.push("Could not read file");
        resolve(result);
      };
      reader.readAsText(file);
    });
  },

  /**
   * Detect and skip header row
   * Heuristic: if first row has no numeric columns (except possibly an index), it's a header
   */
  detectHeader(rows) {
    if (rows.length === 0) return { header: null, dataRows: rows };
    const first = rows[0];
    const numericCount = first.filter((c) => !isNaN(Number(c)) && String(c).trim() !== "").length;
    // Data rows always have at least 2 numeric columns (Pages and Qty); treat rows with fewer as headers
    if (numericCount < 2) {
      return { header: first, dataRows: rows.slice(1) };
    }
    return { header: null, dataRows: rows };
  },

  /**
   * Map column indexes from header names when available, falling back to positional order.
   */
  mapColumns(header, type) {
    const defaults = type === "cost"
      ? { title: 0, pages: 1, qty: 2, paper: 3, material: 4, group: 5, machine: -1, binding: -1 }
      : type === "mixed"
        ? { title: 0, pages: 1, qty: 2, material: 3, binding: 4, paper: 5, machine: 6, group: 7 }
        : { title: 0, pages: 1, qty: 2, material: 3, binding: 4, group: 5, machine: -1, paper: -1 };
    if (!header || !header.length) return defaults;

    const norm = header.map((h) => String(h || "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim());
    const find = (patterns) => norm.findIndex((h) => patterns.some((p) => h === p || h.includes(p)));

    const mapped = {
      group: find(["faculty", "group", "department", "dept", "category", "section", "separation"]),
      title: find(["book title", "title", "book name", "book", "subject", "name"]),
      pages: find(["final pg", "pages", "page", "pg"]),
      qty: find(["quantity", "qty", "copies", "count"]),
      paper: (type === "cost" || type === "mixed") ? find(["paper size", "paper", "size"]) : -1,
      material: find(["material", "mat"]),
      binding: (type === "production" || type === "mixed") ? find(["binding", "bind"]) : -1,
      machine: type === "mixed" ? find(["machine", "press", "method", "print method", "print type"]) : -1
    };

    if (mapped.pages >= 0 && mapped.qty >= 0) {
      return mapped;
    }
    return defaults;
  },

  /**
   * Detect a section-header row in an Excel/CSV sheet (e.g. "1. Faculty of Business Administration")
   * where a single text label is present and Pages / Qty cells are blank.
   */
  extractSectionHeader(row, cols) {
    const nonEmpty = row.map((c) => String(c ?? "").trim()).filter(Boolean);
    if (nonEmpty.length === 0) return null;
    const pagesRaw = cols.pages >= 0 ? String(row[cols.pages] ?? "").trim() : "";
    const qtyRaw = cols.qty >= 0 ? String(row[cols.qty] ?? "").trim() : "";
    if (!pagesRaw && !qtyRaw && nonEmpty.length <= 2) {
      const label = nonEmpty.find((v) => isNaN(Number(v))) || nonEmpty[0];
      return sanitize(label);
    }
    return null;
  },

  /**
   * Validate rows for Cost Calculator import
   * Expected columns: Title, Pages, Qty, Paper(A4/A3), Material(WF/MT), Faculty/Group(optional)
   * Also supports header-based mapping and section-header rows (e.g. "1. Faculty of Business Administration").
   */
  validateCost(rows) {
    const { header, dataRows } = this.detectHeader(rows);
    const cols = this.mapColumns(header, "cost");
    const valid = [], errors = [], warnings = [];
    const validPapers = ["A4", "A3"];
    const validMaterials = ["WF", "MT"];

    if (dataRows.length === 0) {
      errors.push("No data rows found in file");
      return { valid, errors, warnings, header };
    }

    let currentGroup = "";
    dataRows.forEach((row, i) => {
      const lineNum = i + (header ? 2 : 1);
      const sectionLabel = this.extractSectionHeader(row, cols);
      if (sectionLabel) {
        currentGroup = sectionLabel;
        return;
      }
      if (row.length < 3) {
        errors.push(`Row ${lineNum}: Need at least 3 columns (Title, Pages, Qty). Found ${row.length}`);
        return;
      }

      const explicitGroup = cols.group >= 0 ? sanitize(row[cols.group]) : "";
      const group = explicitGroup || currentGroup;
      const title = (cols.title >= 0 ? sanitize(row[cols.title]) : "") || `Book ${i + 1}`;
      const pagesRaw = cols.pages >= 0 ? row[cols.pages] : "";
      const qtyRaw = cols.qty >= 0 ? row[cols.qty] : "";
      const pages = parseInt(pagesRaw);
      const qty = parseInt(qtyRaw);
      const paperRaw = cols.paper >= 0 ? row[cols.paper] : "";
      const matRaw = cols.material >= 0 ? row[cols.material] : "";
      const paper = paperRaw ? String(paperRaw).toUpperCase().trim() : "A4";
      const material = normalizeMaterial(matRaw);

      if (!isPositiveInt(pages)) { errors.push(`Row ${lineNum}: Pages "${pagesRaw}" must be a positive number`); return; }
      if (!isPositiveInt(qty)) { errors.push(`Row ${lineNum}: Qty "${qtyRaw}" must be a positive number`); return; }
      if (!validPapers.includes(paper)) { errors.push(`Row ${lineNum}: Paper "${paperRaw}" must be A4 or A3`); return; }
      if (pages > 5000) { warnings.push(`Row ${lineNum}: High page count (${pages})`); }
      if (qty > 1000000) { warnings.push(`Row ${lineNum}: High quantity (${qty})`); }

      valid.push({ group, title, pages, qty, paper, material });
    });

    return { valid, errors, warnings, header };
  },

  /**
   * Validate rows for Production Calculator import
   * Expected columns: Title, Pages, Qty, Material(WF/MT/GL), Binding(Perfect/Staple), Faculty/Group(optional)
   * Also supports header-based mapping and section-header rows (e.g. "1. Faculty of Business Administration").
   */
  validateProduction(rows) {
    const { header, dataRows } = this.detectHeader(rows);
    const cols = this.mapColumns(header, "production");
    const valid = [], errors = [], warnings = [];
    const validMaterials = ["WF", "MT", "GL"];
    const validBindings = ["PERFECT", "STAPLE"];

    if (dataRows.length === 0) {
      errors.push("No data rows found in file");
      return { valid, errors, warnings, header };
    }

    let currentGroup = "";
    dataRows.forEach((row, i) => {
      const lineNum = i + (header ? 2 : 1);
      const sectionLabel = this.extractSectionHeader(row, cols);
      if (sectionLabel) {
        currentGroup = sectionLabel;
        return;
      }
      if (row.length < 3) {
        errors.push(`Row ${lineNum}: Need at least 3 columns (Title, Pages, Qty). Found ${row.length}`);
        return;
      }

      const explicitGroup = cols.group >= 0 ? sanitize(row[cols.group]) : "";
      const group = explicitGroup || currentGroup;
      const title = (cols.title >= 0 ? sanitize(row[cols.title]) : "") || `Book ${i + 1}`;
      const pagesRaw = cols.pages >= 0 ? row[cols.pages] : "";
      const qtyRaw = cols.qty >= 0 ? row[cols.qty] : "";
      const pages = parseInt(pagesRaw);
      const qty = parseInt(qtyRaw);
      const matRaw = cols.material >= 0 ? row[cols.material] : "";
      const bindRaw = cols.binding >= 0 ? row[cols.binding] : "";
      const material = normalizeMaterial(matRaw);
      const binding = bindRaw ? String(bindRaw).toUpperCase().trim() : "PERFECT";

      if (!isPositiveInt(pages)) { errors.push(`Row ${lineNum}: Pages "${pagesRaw}" must be a positive number`); return; }
      if (pages < 4) { errors.push(`Row ${lineNum}: Pages must be at least 4`); return; }
      if (!isPositiveInt(qty)) { errors.push(`Row ${lineNum}: Qty "${qtyRaw}" must be a positive number`); return; }
      if (!validBindings.includes(binding)) { errors.push(`Row ${lineNum}: Binding "${bindRaw}" must be Perfect or Staple`); return; }

      // Binding page validation - auto-round (add blank pages)
      if (binding === "PERFECT" && pages % 8 !== 0) {
        const fixed = Math.ceil(pages / 8) * 8;
        warnings.push(`Row ${lineNum}: "${title}" - ${pages}pg → ${fixed}pg (+${fixed - pages} blank for Perfect Binding)`);
        valid.push({ group, title, pages: fixed, qty, material, binding: binding.charAt(0) + binding.slice(1).toLowerCase() });
        return;
      }
      if (binding === "STAPLE" && pages % 4 !== 0) {
        const fixed = Math.ceil(pages / 4) * 4;
        warnings.push(`Row ${lineNum}: "${title}" - ${pages}pg → ${fixed}pg (+${fixed - pages} blank for Staple Binding)`);
        valid.push({ group, title, pages: fixed, qty, material, binding: binding.charAt(0) + binding.slice(1).toLowerCase() });
        return;
      }

      valid.push({ group, title, pages, qty, material, binding: binding.charAt(0) + binding.slice(1).toLowerCase() });
    });

    return { valid, errors, warnings, header };
  },

  /**
   * Validate rows for Mixed (Digital + Offset) import
   * Auto-assigns Offset if qty >= threshold, otherwise Digital (unless Machine column specifies Offset/Digital).
   */
  validateMixed(rows, threshold = 200) {
    const { header, dataRows } = this.detectHeader(rows);
    const cols = this.mapColumns(header, "mixed");
    const valid = [], errors = [], warnings = [];
    const validPapers = ["A4", "A3"];
    const validMaterials = ["WF", "MT", "GL"];
    const validBindings = ["PERFECT", "STAPLE"];

    if (dataRows.length === 0) {
      errors.push("No data rows found in file");
      return { valid, errors, warnings, header };
    }

    let currentGroup = "";
    dataRows.forEach((row, i) => {
      const lineNum = i + (header ? 2 : 1);
      const sectionLabel = this.extractSectionHeader(row, cols);
      if (sectionLabel) {
        currentGroup = sectionLabel;
        return;
      }
      if (row.length < 3) {
        errors.push(`Row ${lineNum}: Need at least 3 columns (Title, Pages, Qty). Found ${row.length}`);
        return;
      }

      const explicitGroup = cols.group >= 0 ? sanitize(row[cols.group]) : "";
      const group = explicitGroup || currentGroup;
      const title = (cols.title >= 0 ? sanitize(row[cols.title]) : "") || `Book ${i + 1}`;
      const pagesRaw = cols.pages >= 0 ? row[cols.pages] : "";
      const qtyRaw = cols.qty >= 0 ? row[cols.qty] : "";
      const pages = parseInt(pagesRaw);
      const qty = parseInt(qtyRaw);
      const matRaw = cols.material >= 0 ? row[cols.material] : "";
      const bindRaw = cols.binding >= 0 ? row[cols.binding] : "";
      const paperRaw = cols.paper >= 0 ? row[cols.paper] : "";
      const machRaw = cols.machine >= 0 ? String(row[cols.machine] || "").trim().toUpperCase() : "";

      const material = normalizeMaterial(matRaw);
      const binding = bindRaw ? String(bindRaw).toUpperCase().trim() : "PERFECT";
      const paper = paperRaw ? String(paperRaw).toUpperCase().trim() : "A4";
      let machine = qty >= threshold ? "Offset" : "Digital";
      if (machRaw.startsWith("OFF")) machine = "Offset";
      else if (machRaw.startsWith("DIG")) machine = "Digital";

      if (!isPositiveInt(pages)) { errors.push(`Row ${lineNum}: Pages "${pagesRaw}" must be a positive number`); return; }
      if (machine === "Offset" && pages < 4) { errors.push(`Row ${lineNum}: Offset pages must be at least 4`); return; }
      if (!isPositiveInt(qty)) { errors.push(`Row ${lineNum}: Qty "${qtyRaw}" must be a positive number`); return; }
      if (!validBindings.includes(binding)) { errors.push(`Row ${lineNum}: Binding "${bindRaw}" must be Perfect or Staple`); return; }
      if (!validPapers.includes(paper)) { errors.push(`Row ${lineNum}: Paper "${paperRaw}" must be A4 or A3`); return; }

      valid.push({
        group,
        title,
        pages,
        qty,
        machine,
        paper,
        material,
        binding: binding.charAt(0) + binding.slice(1).toLowerCase()
      });
    });

    return { valid, errors, warnings, header };
  }
};

// ====================================================
// IMPORT UI & PREVIEW
// ====================================================
let pendingImport = { type: null, data: [] };

function showImportHelp(type) {
  let html = "";
  if (type === "cost") {
    html = `
      <h6>Cost Calculator Import Format</h6>
      <p class="small">Accepts <b>.csv</b>, <b>.txt</b>, <b>.xlsx</b>, <b>.xls</b></p>
      <table class="table table-sm table-bordered small">
        <thead class="table-light"><tr><th>Column</th><th>Description</th><th>Required</th></tr></thead>
        <tbody>
          <tr><td>A</td><td>Title (book name)</td><td>Yes</td></tr>
          <tr><td>B</td><td>Pages per book</td><td>Yes</td></tr>
          <tr><td>C</td><td>Quantity</td><td>Yes</td></tr>
          <tr><td>D</td><td>Paper (A4 or A3)</td><td>No, default: A4</td></tr>
          <tr><td>E</td><td>Material (WF or MT)</td><td>No, default: WF</td></tr>
          <tr><td>F</td><td>Faculty / Group (e.g. Faculty of IT)</td><td>No, optional</td></tr>
        </tbody>
      </table>
      <p class="small text-muted">Tip: If your file has a header row (e.g. <code>Faculty, Title, Pages, Qty</code>), columns are matched automatically in any order.<br>Example: <code>Math Grade 7, 120, 500, A4, WF, Faculty of Science</code></p>`;
  } else if (type === "mixed") {
    html = `
      <h6>Mixed (Digital + Offset) Import Format</h6>
      <p class="small">Accepts <b>.csv</b>, <b>.txt</b>, <b>.xlsx</b>, <b>.xls</b></p>
      <table class="table table-sm table-bordered small">
        <thead class="table-light"><tr><th>Column</th><th>Description</th><th>Required</th></tr></thead>
        <tbody>
          <tr><td>Title</td><td>Book Title</td><td>Yes</td></tr>
          <tr><td>Pages</td><td>Pages per book</td><td>Yes</td></tr>
          <tr><td>Qty</td><td>Quantity</td><td>Yes</td></tr>
          <tr><td>Material</td><td>WF / MT / GL (default: WF)</td><td>No</td></tr>
          <tr><td>Binding</td><td>Perfect / Staple (default: Perfect)</td><td>No</td></tr>
          <tr><td>Paper</td><td>A4 / A3 for Digital (default: A4)</td><td>No</td></tr>
          <tr><td>Machine</td><td>Offset / Digital (auto-assigned by Qty threshold if omitted)</td><td>No</td></tr>
          <tr><td>Faculty</td><td>Faculty / Group column OR section-header rows</td><td>No</td></tr>
        </tbody>
      </table>
      <p class="small text-muted">Tip: Books without a Machine column are auto-assigned using your <b>Offset if Qty ≥</b> threshold (editable per book after import).</p>`;
  } else {
    html = `
      <h6>Production Calculator Import Format</h6>
      <p class="small">Accepts <b>.csv</b>, <b>.txt</b>, <b>.xlsx</b>, <b>.xls</b></p>
      <table class="table table-sm table-bordered small">
        <thead class="table-light"><tr><th>Column</th><th>Description</th><th>Required</th></tr></thead>
        <tbody>
          <tr><td>A</td><td>Book Title</td><td>Yes</td></tr>
          <tr><td>B</td><td>Pages</td><td>Yes</td></tr>
          <tr><td>C</td><td>Quantity</td><td>Yes</td></tr>
          <tr><td>D</td><td>Material (WF/MT/GL)</td><td>No, default: WF</td></tr>
          <tr><td>E</td><td>Binding (Perfect/Staple)</td><td>No, default: Perfect</td></tr>
          <tr><td>F</td><td>Faculty / Group (e.g. Faculty of Law)</td><td>No, optional</td></tr>
        </tbody>
      </table>
      <p class="small text-muted">Tip: If your file has a header row (e.g. <code>Faculty, Title, Pages, Qty, Material, Binding</code>), columns are matched automatically in any order.<br>
      Perfect Binding: pages auto-adjusted to multiple of 8<br>
      Staple: pages auto-adjusted to multiple of 4</p>`;
  }

  Swal.fire({ html, icon: "info", confirmButtonText: "Got it", customClass: { popup: "text-start" } });
}

function showImportPreview(validData, errors, warnings, type, headers) {
  const errEl = document.getElementById("importErrors");
  const warnEl = document.getElementById("importWarnings");
  const headEl = document.getElementById("importPreviewHead");
  const bodyEl = document.getElementById("importPreviewBody");
  const summaryEl = document.getElementById("importSummary");

  // Show errors
  if (errors.length > 0) {
    errEl.classList.remove("d-none");
    errEl.innerHTML = `<b>${errors.length} Error(s):</b><br>` + errors.slice(0, 10).map((e) => `• ${e}`).join("<br>") +
      (errors.length > 10 ? `<br><i>... and ${errors.length - 10} more</i>` : "");
  } else {
    errEl.classList.add("d-none");
  }

  // Show warnings
  if (warnings.length > 0) {
    warnEl.classList.remove("d-none");
    warnEl.innerHTML = `<b>${warnings.length} Warning(s):</b><br>` + warnings.slice(0, 5).map((w) => `• ${w}`).join("<br>");
  } else {
    warnEl.classList.add("d-none");
  }

  // Build preview table
  let headHtml = "<tr>";
  let bodyHtml = "";

  if (type === "cost") {
    headHtml += "<th>#</th><th class='text-start'>Faculty / Group</th><th class='text-start'>Title</th><th>Pages</th><th>Qty</th><th>Paper</th><th>Material</th></tr>";
    validData.forEach((d, i) => {
      bodyHtml += `<tr><td>${i + 1}</td><td class="text-start">${renderGroupBadge(d.group)}</td><td class="text-start">${d.title}</td><td>${d.pages}</td><td>${fmtInt(d.qty)}</td><td>${d.paper}</td><td>${d.material}</td></tr>`;
    });
  } else if (type === "mixed") {
    headHtml += "<th>#</th><th class='text-start'>Faculty / Group</th><th class='text-start'>Title</th><th>Pages</th><th>Qty</th><th>Machine</th><th>Mat</th><th>Bind</th></tr>";
    validData.forEach((d, i) => {
      const mBadge = d.machine === "Offset" ? '<span class="badge bg-primary">Offset</span>' : '<span class="badge bg-success">Digital</span>';
      bodyHtml += `<tr><td>${i + 1}</td><td class="text-start">${renderGroupBadge(d.group)}</td><td class="text-start">${d.title}</td><td>${d.pages}</td><td>${fmtInt(d.qty)}</td><td>${mBadge}</td><td>${d.material}</td><td>${d.binding}</td></tr>`;
    });
  } else {
    headHtml += "<th>#</th><th class='text-start'>Faculty / Group</th><th class='text-start'>Title</th><th>Pages</th><th>Qty</th><th>Material</th><th>Binding</th></tr>";
    validData.forEach((d, i) => {
      bodyHtml += `<tr><td>${i + 1}</td><td class="text-start">${renderGroupBadge(d.group)}</td><td class="text-start">${d.title}</td><td>${d.pages}</td><td>${fmtInt(d.qty)}</td><td>${d.material}</td><td>${d.binding}</td></tr>`;
    });
  }

  headEl.innerHTML = headHtml;
  bodyEl.innerHTML = bodyHtml || '<tr><td colspan="7" class="text-muted">No valid rows</td></tr>';
  summaryEl.textContent = `${validData.length} valid row(s) ready to import`;

  // Store pending import
  pendingImport = { type, data: validData };

  // Enable/disable confirm button
  const btn = document.getElementById("confirmImportBtn");
  btn.disabled = validData.length === 0;

  new bootstrap.Modal("#importPreviewModal").show();
}

// Confirm import button handler
document.getElementById("confirmImportBtn").addEventListener("click", function () {
  const { type, data } = pendingImport;
  if (data.length === 0) return;

  if (type === "cost") {
    executeCostImport(data);
  } else if (type === "production") {
    executeProductionImport(data);
  } else if (type === "mixed") {
    executeMixedImport(data);
  }

  bootstrap.Modal.getInstance(document.getElementById("importPreviewModal")).hide();
  pendingImport = { type: null, data: [] };
});

// ===== Import Handlers =====
async function handleCostImport(input) {
  const file = input.files[0];
  if (!file) return;
  input.value = "";

  const parsed = await FileImporter.parseFile(file);
  if (parsed.errors.length > 0 && parsed.rows.length === 0) {
    Swal.fire("Import Error", parsed.errors.join("<br>"), "error");
    return;
  }

  const { valid, errors, warnings } = FileImporter.validateCost(parsed.rows);
  showImportPreview(valid, errors, warnings, "cost");
}

async function handleProdImport(input) {
  const file = input.files[0];
  if (!file) return;
  input.value = "";

  const parsed = await FileImporter.parseFile(file);
  if (parsed.errors.length > 0 && parsed.rows.length === 0) {
    Swal.fire("Import Error", parsed.errors.join("<br>"), "error");
    return;
  }

  const { valid, errors, warnings } = FileImporter.validateProduction(parsed.rows);
  showImportPreview(valid, errors, warnings, "production");
}

// ===== Execute Import Actions =====
function executeCostImport(data) {
  $("#numBooks").val(data.length);
  createBookTable(data.length);

  data.forEach((item, i) => {
    $(`#costGroup${i + 1}`).val(item.group || "");
    $(`#costTitle${i + 1}`).val(item.title || "");
    $(`#costPages${i + 1}`).val(item.pages);
    $(`#costQty${i + 1}`).val(item.qty);
    $(`#costPaper${i + 1}`).val(item.paper);
    $(`#costMaterial${i + 1}`).val(item.material);
    $(`#costBinding${i + 1}`).val(item.paper === "A3" ? "Staple" : "Perfect");
  });

  calculateCostBooks(false);
  Swal.fire("Success", `${data.length} book(s) loaded into Cost Calculator`, "success");
}

function executeProductionImport(data) {
  const container = document.getElementById("bookContainer");
  container.innerHTML = "";

  data.forEach((item) => {
    const row = createProdRow();
    row.querySelector(".prod-group").value = item.group || "";
    row.querySelector(".prod-title").value = item.title;
    row.querySelector(".prod-pages").value = item.pages;
    row.querySelector(".prod-qty").value = item.qty;
    row.querySelector(".prod-material").value = item.material;
    row.querySelector(".prod-binding").value = item.binding;
    container.appendChild(row);
  });

  Swal.fire("Success", `${data.length} book(s) loaded into Production Calculator`, "success");
  runProductionCalc();
}

function createProdRow() {
  const div = document.createElement("div");
  div.className = "book-row row align-items-center g-1 g-md-2";
  div.innerHTML = `
    <div class="col-12 col-sm-6 col-lg-2 mb-1">
      <input class="form-control form-control-sm prod-group" list="prodGroupList" placeholder="Faculty / Group" aria-label="Faculty or Group">
    </div>
    <div class="col-12 col-sm-6 col-lg-3 mb-1">
      <input class="form-control form-control-sm prod-title" placeholder="Book Title" aria-label="Book Title">
    </div>
    <div class="col-6 col-sm-3 col-lg-1 mb-1">
      <input class="form-control form-control-sm prod-pages" type="number" placeholder="Pages" min="4" inputmode="numeric" aria-label="Pages">
    </div>
    <div class="col-6 col-sm-3 col-lg-2 mb-1">
      <input class="form-control form-control-sm prod-qty" type="number" placeholder="Qty" min="1" inputmode="numeric" aria-label="Quantity">
    </div>
    <div class="col-5 col-sm-2 col-lg-1 mb-1">
      <input class="form-control form-control-sm prod-material" list="matOptions" value="WF 80g" placeholder="WF 80g" aria-label="Material">
    </div>
    <div class="col-5 col-sm-3 col-lg-2 mb-1">
      <select class="form-select form-select-sm prod-binding" aria-label="Binding">
        <option value="Perfect">Perfect</option><option value="Staple">Staple</option>
      </select>
    </div>
    <div class="col-2 col-sm-1 col-lg-1 mb-1 text-end">
      <button class="btn btn-outline-danger btn-sm removeRow" title="Remove" aria-label="Remove book"><i class="fa fa-trash"></i></button>
    </div>
  `;
  return div;
}

// ====================================================
// TAB 1: PAPER PACKAGE & COST CALCULATOR
// ====================================================
const COST = {
  TONER_PER_SHEET: 962 / 90000,
  INSIDE_A4: 31 / 4000,
  INSIDE_A3: 31 / 2000,
  COVER: 18 / 400,
  LAMINATE: 8 / 400,
  BINDING: 150 / 10000,
  STAPLE: (17 / 20 / 1000) * 2,
  PACK_WF_A4: 500 * 8,
  PACK_MT_A4: 250 * 8,
  PACK_A3: 500 * 4,
  COVER_PACK: 400
};

function readHistory(key) {
  try {
    const value = JSON.parse(localStorage.getItem(key) || "[]");
    return Array.isArray(value) ? value : [];
  } catch (error) {
    return [];
  }
}
let costHistory = readHistory("paperHistory");
let prodHistory = readHistory("offsetHistory");

function getCostCapacity() {
  return parseInt($("#costDailyCapacity").val()) || 50000;
}

function costPricingVisible() {
  return $("#showCostPricing").length ? $("#showCostPricing").is(":checked") : true;
}

$("#showCostPricing").prop("checked", localStorage.getItem("showCostPricing") !== "false");
$("#showCostPricing").on("change", function () {
  localStorage.setItem("showCostPricing", String(this.checked));
  if (window._costBookRows) calculateCostBooks(false);
});

function costBookRow(i) {
  return `<div class="book-row row align-items-center g-1 g-md-2" id="costCard${i}">
    <div class="col-12 col-sm-6 col-lg-2 mb-1"><input id="costGroup${i}" class="form-control form-control-sm calc-input cost-group" list="costGroupList" placeholder="Faculty / Group" aria-label="Faculty or Group"></div>
    <div class="col-12 col-sm-6 col-lg-2 mb-1"><input id="costTitle${i}" class="form-control form-control-sm calc-input" placeholder="Book Title" aria-label="Book Title"></div>
    <div class="col-6 col-sm-3 col-lg-1 mb-1"><input id="costPages${i}" class="form-control form-control-sm calc-input" type="number" min="1" step="1" placeholder="Pages" aria-label="Pages" inputmode="numeric"></div>
    <div class="col-6 col-sm-3 col-lg-2 mb-1"><input id="costQty${i}" class="form-control form-control-sm calc-input" type="number" min="1" step="1" placeholder="Qty" aria-label="Quantity" inputmode="numeric"></div>
    <div class="col-4 col-sm-2 col-lg-1 mb-1"><select id="costPaper${i}" class="form-select form-select-sm calc-input" aria-label="Paper Size"><option>A4</option><option>A3</option></select></div>
    <div class="col-3 col-sm-2 col-lg-1 mb-1"><input id="costMaterial${i}" class="form-control form-control-sm calc-input" list="matOptions" value="WF 80g" placeholder="WF 80g" aria-label="Material"></div>
    <div class="col-3 col-sm-1 col-lg-2 mb-1"><select id="costBinding${i}" class="form-select form-select-sm calc-input" aria-label="Binding"><option>Perfect</option><option>Staple</option></select></div>
    <div class="col-2 col-sm-1 col-lg-1 mb-1 text-end"><button class="btn btn-outline-danger btn-sm removeCostRow" title="Remove" aria-label="Remove book"><i class="fa fa-trash"></i></button></div>
  </div>`;
}

function createBookTable(n) {
  n = Math.max(1, parseInt(n) || 1);
  $("#numBooks").val(n);
  $("#bookTableContainer").html(Array.from({length:n}, (_, i) => costBookRow(i + 1)).join(""));
}

$("#addCostRow").on("click", function () {
  const n = document.querySelectorAll("#bookTableContainer .book-row").length + 1;
  $("#bookTableContainer").append(costBookRow(n));
  $("#numBooks").val(n);
});
$("#bookTableContainer").on("click", ".removeCostRow", function () {
  const rows = document.querySelectorAll("#bookTableContainer .book-row");
  if (rows.length === 1) {
    Swal.fire("Info", "At least one book row is required", "info");
    return;
  }
  $(this).closest(".book-row").remove();
  document.querySelectorAll("#bookTableContainer .book-row").forEach((row, i) => {
    row.id = `costCard${i + 1}`;
    row.querySelectorAll("input, select").forEach(input => { input.id = input.id.replace(/\d+$/, String(i + 1)); });
  });
  $("#numBooks").val(rows.length - 1);
  calculateCostBooks(false);
});
createBookTable(1);

function calculateCostBooks(saveHistory = false) {
  const extraInput = document.getElementById("costExtraDays");
  const extraDays = Number(extraInput.value || 0);
  const validExtra = Number.isFinite(extraDays) && extraDays >= 0 && Number.isInteger(extraDays * 2);
  extraInput.setCustomValidity(validExtra ? "" : "Use half-day steps: 0, 0.5, 1, 1.5...");
  if (!validExtra) { extraInput.reportValidity(); $("#costPrint, #btnExportExcel, #resultArea").hide(); window._costData = null; return; }
  const n = parseInt($("#numBooks").val());
  if (!n || n < 1) { $("#resultArea").hide(); $("#btnExportExcel").hide(); return; }

  $("#resultBody,#packBody,#summaryCards").html("");

  let totalBooksQty = 0, totalCost = 0, totalCoverSheets = 0, totalDigitalSheets = 0;
  let sheetsWF = 0, sheetsMT = 0, sheetsA3 = 0;
  let bookRows = [];
  const enteredGroups = [];

  for (let i = 1; i <= n; i++) {
    const group = sanitize($(`#costGroup${i}`).val());
    if (group) enteredGroups.push(group);
    const title = $(`#costTitle${i}`).val() || `Book ${i}`;
    const pages = parseInt($(`#costPages${i}`).val()) || 0;
    const qty = parseInt($(`#costQty${i}`).val()) || 0;
    const paper = $(`#costPaper${i}`).val();
    const material = normalizeMaterial($(`#costMaterial${i}`).val());
    const baseMat = getBaseMaterial(material);
    const binding = $(`#costBinding${i}`).val() || (paper === "A4" ? "Perfect" : "Staple");

    if (pages <= 0 || qty <= 0) continue;

    const sheetsPerBook = Math.ceil(pages / 2);
    const totalSheetsBook = sheetsPerBook * qty;
    const tonerSheets = paper === "A4" ? sheetsPerBook + 4 : sheetsPerBook * 2 + 4;
    const tonerCost = tonerSheets * COST.TONER_PER_SHEET;
    const insideCost = paper === "A4" ? sheetsPerBook * COST.INSIDE_A4 : sheetsPerBook * COST.INSIDE_A3;
    const pricePerBook = tonerCost + insideCost + COST.COVER + COST.LAMINATE +
      (binding === "Perfect" ? COST.BINDING : COST.STAPLE);

    totalBooksQty += qty;
    totalCost += pricePerBook * qty;
    totalCoverSheets += qty;
    totalDigitalSheets += totalSheetsBook; // Count physical sheets for either paper size.

    if (paper === "A4" && baseMat === "WF") sheetsWF += totalSheetsBook;
    if (paper === "A4" && baseMat !== "WF") sheetsMT += totalSheetsBook;
    if (paper === "A3") sheetsA3 += totalSheetsBook;

    bookRows.push({ group, title, pages, qty, paper, material, binding, pricePerBook, sheets: totalSheetsBook, idx: i });
  }
  updateGroupDatalist("costGroupList", enteredGroups);

  const costColCount = costPricingVisible() ? 10 : 9;
  const costSections = groupBooksByFaculty(bookRows);
  costSections.forEach((section) => {
    if (section.label) {
      const sectionQty = section.books.reduce((s, b) => s + b.qty, 0);
      const sectionSheets = section.books.reduce((s, b) => s + b.sheets, 0);
      const sectionDays = roundUpHalfDay(sectionSheets / getCostCapacity());
      $("#resultBody").append(renderFacultySectionRow(section.label, costColCount, section.books.length, sectionQty, sectionDays));
    }
    section.books.forEach((b, i) => {
      $(`#costCard${b.idx}`).toggleClass("expensive", b.pricePerBook > 50);
      $("#resultBody").append(`<tr>
        <td>${i + 1}</td><td class="text-start"><strong>${sanitize(b.title)}</strong></td><td>${fmtInt(b.pages)}</td><td style="color:#2563eb;font-weight:700">${fmtInt(b.qty)}</td>
        <td><span class="badge mat-pill">${b.paper}</span></td><td><span class="badge mat-pill">${b.material}</span></td><td><span class="badge ${b.binding === "Perfect" ? "bg-primary" : "bg-info"}">${b.binding}</span></td>
        <td style="color:#16a34a;font-weight:700">${fmtInt(b.sheets)}</td>${costPricingVisible() ? `<td>${fmtPrice(b.pricePerBook)}</td>` : ""}<td style="background:#f0fdf4;color:#15803d;font-weight:700">${roundUpHalfDay(b.sheets / getCostCapacity())}</td>
      </tr>`);
    });
  });

  const packsWF = sheetsWF > 0 ? Math.ceil(sheetsWF / COST.PACK_WF_A4) : 0;
  const packsMT = sheetsMT > 0 ? Math.ceil(sheetsMT / COST.PACK_MT_A4) : 0;
  const packsA3 = sheetsA3 > 0 ? Math.ceil(sheetsA3 / COST.PACK_A3) : 0;
  const coverPacks = totalCoverSheets > 0 ? Math.ceil(totalCoverSheets / COST.COVER_PACK) : 0;

  const capacity = getCostCapacity();
  const totalDays = totalDigitalSheets > 0 && capacity > 0 ? roundUpHalfDay(totalDigitalSheets / capacity) + extraDays : 0;
  $("#costTotalDays").text(totalDays);

  const paperGroups = digitalPaperGroups(bookRows);
  $("#packBody").html(paperGroups.filter(g => g.sheets > 0).map(g => `<tr><td>${g.label}</td><td>${fmtInt(g.sheets)}</td><td>${fmtInt(g.packs)}</td></tr>`).join(""));

  // Use the same summary boxes as offset production.
  const cards = [
    { title: "Books", value: bookRows.length, bg: "#f0f0f0", color: "#7f8c8d" },
    { title: "Total Qty", value: fmtInt(totalBooksQty), bg: "#eaf6ff", color: "#2980b9" },
    { title: "Inside Sheets", value: fmtInt(totalDigitalSheets), bg: "#e8fdf5", color: "#27ae60" },
    { title: "Inside Packs", value: fmtInt(paperGroups.filter(g => g.label !== "Cover").reduce((n,g) => n + g.packs, 0)), bg: "#fef9e7", color: "#f39c12" },
    { title: "Days", value: fmtInt(totalDays), bg: "#f5eef8", color: "#8e44ad" },
    ...(costPricingVisible() ? [{ title: "Total Cost", value: fmtPrice(totalCost), bg: "#fdedec", color: "#e74c3c" }] : []),
    { title: "Cover Packs", value: fmtInt(coverPacks), bg: "#fef9e7", color: "#f39c12" }
  ];
  $("#summaryCards").html(cards.map(c => `<div class="col-4 col-md-3 col-lg"><div class="summary-box" style="background:${c.bg}; border:2px solid ${c.color};"><div class="tiny-label text-uppercase">${c.title}</div><h5 class="mb-0 fw-bold" style="color:${c.color};">${c.value}</h5></div></div>`).join(""));

  const startDate = document.getElementById("costStartDate").value;
  const holidays = document.getElementById("costHolidays").value.split(/[,\s]+/).filter(Boolean);
  const workSunday = Boolean(document.getElementById("costWorkSunday")?.checked);
  const schedule = calcFinishDate(totalDays, startDate, holidays, workSunday);
  window._costData = {books: bookRows, capacity, extraDays, startDate, holidays, workSunday, totalDays, finishDate: schedule.finishDate};
  $("#costSpeedBadge").text(`${fmtInt(capacity)} Sheets/Day`);
  $("#costFinishDate").text(`${startDate} → ${schedule.finishDate}`);
  $("#costMaterialBreakdown").html(digitalPaperBadges(bookRows));
  $("#costDetailFoot").html(`<tr class="total-row"><td colspan="3" class="text-end">TOTAL</td><td>${fmtInt(totalBooksQty)}</td><td>—</td><td>—</td><td>—</td><td>${fmtInt(totalDigitalSheets)}</td>${costPricingVisible() ? `<td>${fmtPrice(totalCost)}</td>` : ""}<td class="total-days-digital">${totalDays}</td></tr>`);
  $(".cost-pricing-column").toggle(costPricingVisible());
  $("#resultArea").show();
  $("#btnExportExcel, #costPrint").toggle(bookRows.length > 0);

  // Store bookRows globally for export
  window._costBookRows = bookRows;
  window._costTotalCost = totalCost;

  if (saveHistory) saveCostHistory(n, totalBooksQty, totalCost, totalDays, bookRows);
}

function saveCostHistory(n, totalBooksQty, totalCost, totalDays, bookRows) {
  if (!bookRows.length) return;
  const entry = {
    timestamp: new Date().toLocaleString("en-US"),
    books: bookRows.length,
    totalBooksQty,
    totalCost,
    totalDays,
    settings: {
      ...Object.fromEntries(["costDailyCapacity", "costExtraDays", "costStartDate", "costHolidays"].map(id => [id, document.getElementById(id).value])),
      costWorkSunday: Boolean(document.getElementById("costWorkSunday")?.checked)
    },
    bookRows: bookRows.map((b) => ({ group: b.group || "", title: b.title, pages: b.pages, qty: b.qty, paper: b.paper, material: b.material, binding: b.binding }))
  };
  const signature = JSON.stringify({settings: entry.settings, bookRows: entry.bookRows});
  if (costHistory[0]?.signature === signature) return;
  entry.signature = signature;
  costHistory.unshift(entry);
  if (costHistory.length > 50) costHistory.pop();
  try { localStorage.setItem("paperHistory", JSON.stringify(costHistory)); } catch (error) { console.warn("Could not save Digital history", error); }
  updateCostHistoryUI();
}

function updateCostHistoryUI() {
  const html = costHistory.map((h, i) => `
    <div class="history-card p-2 mb-1 rounded border small" data-index="${i}" role="button">
      <b>${h.timestamp}</b> | ${h.books} books | ${fmtPrice(h.totalCost)} | ${h.totalDays}d
    </div>
  `).join("") || '<div class="text-muted small p-2">No saved Digital jobs yet. Calculate a job to save it here.</div>';
  $("#historyCards").html(html);
}

// --- Cost Calculator Events ---
$("#numBooks").on("input", function () {
  createBookTable(parseInt($(this).val()));
  calculateCostBooks(false);
});

$("#btnCalculate").on("click", () => calculateCostBooks(true));
$("#toggleHistory").on("click", () => $("#historyArea").toggle());
$("#hideHistoryBtn").on("click", () => $("#historyArea").hide());
$("#clearHistoryBtn").on("click", function () {
  costHistory = [];
  localStorage.removeItem("paperHistory");
  updateCostHistoryUI();
});

$("#historyCards").on("click", ".history-card", function () {
  const h = costHistory[$(this).data("index")];
  if (!h) return;
  $("#numBooks").val(h.books);
  createBookTable(h.books);
  h.bookRows.forEach((b, i) => {
    $(`#costGroup${i + 1}`).val(b.group || "");
    $(`#costTitle${i + 1}`).val(b.title || "");
    $(`#costPages${i + 1}`).val(b.pages);
    $(`#costQty${i + 1}`).val(b.qty);
    $(`#costPaper${i + 1}`).val(b.paper);
    $(`#costMaterial${i + 1}`).val(b.material);
    $(`#costBinding${i + 1}`).val(b.binding || (b.paper === "A3" ? "Staple" : "Perfect"));
  });
  if (h.settings) Object.entries(h.settings).forEach(([id, value]) => {
    const el = document.getElementById(id);
    if (!el) return;
    if (el.type === "checkbox") el.checked = Boolean(value);
    else $(`#${id}`).val(value);
  });
  calculateCostBooks(false);
  $("#historyArea").hide();
});

$(document).on("input change", ".calc-input, #costDailyCapacity, #costDailySlider, #costExtraDays, #costStartDate, #costHolidays, #costWorkSunday", function () {
  if (this.id === "costDailyCapacity") $("#costDailySlider").val($(this).val());
  if (this.id === "costDailySlider") $("#costDailyCapacity").val($(this).val());
  calculateCostBooks(false);
});

updateCostHistoryUI();

// --- Export Excel ---
$("#btnExportExcel").on("click", function () {
  const bookRows = window._costBookRows;
  const totalCost = window._costTotalCost;
  if (!bookRows || !bookRows.length) {
    Swal.fire("Info", "No data to export. Please calculate first.", "info");
    return;
  }

  const data = [];
  data.push(["Print Job Calculation"]);
  data.push(["Generated:", new Date().toLocaleString("en-US")]);
  data.push([]);
  data.push(["Work Days", window._costData.totalDays]);
  data.push(["Start Date", window._costData.startDate]);
  data.push(["Finish Date", window._costData.finishDate]);
  const showPrice = costPricingVisible();
  const colCount = showPrice ? 10 : 9;
  const merges = [];
  data.push(showPrice
    ? ["#", "Title", "Pages", "Qty", "Paper", "Material", "Binding", "Sheets", "Price/Book", "Days"]
    : ["#", "Title", "Pages", "Qty", "Paper", "Material", "Binding", "Sheets", "Days"]);
  groupBooksByFaculty(bookRows).forEach((section) => {
    if (section.label) {
      const rowIdx = data.length;
      const sectionSheets = section.books.reduce((s, b) => s + b.sheets, 0);
      const sectionDays = roundUpHalfDay(sectionSheets / window._costData.capacity);
      data.push([`${section.label}  (${section.books.length} books · ${sectionDays} Days)`]);
      merges.push({ s: { r: rowIdx, c: 0 }, e: { r: rowIdx, c: colCount - 1 } });
    }
    section.books.forEach((b, i) => {
      const days = roundUpHalfDay(b.sheets / window._costData.capacity);
      data.push(showPrice
        ? [i + 1, b.title, b.pages, b.qty, b.paper, b.material, b.binding, b.sheets, Number(b.pricePerBook.toFixed(2)), days]
        : [i + 1, b.title, b.pages, b.qty, b.paper, b.material, b.binding, b.sheets, days]);
    });
  });
  const totalQtyExport = bookRows.reduce((s, b) => s + b.qty, 0);
  const totalSheetsExport = bookRows.reduce((s, b) => s + b.sheets, 0);
  data.push(showPrice
    ? ["", "TOTAL", "", totalQtyExport, "", "", "", totalSheetsExport, Number(totalCost.toFixed(2)), window._costData.totalDays]
    : ["", "TOTAL", "", totalQtyExport, "", "", "", totalSheetsExport, window._costData.totalDays]);

  const ws = XLSX.utils.aoa_to_sheet(data);
  if (merges.length) ws["!merges"] = merges;
  ws["!cols"] = [{ wch: 5 }, { wch: 28 }, { wch: 8 }, { wch: 10 }, { wch: 7 }, { wch: 8 }, { wch: 10 }, { wch: 10 }, { wch: 11 }, { wch: 8 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Calculation");
  XLSX.writeFile(wb, "print_job_" + new Date().toISOString().split("T")[0] + ".xlsx");
});

// ====================================================
// TAB 3: OFFSET PRODUCTION CALCULATOR
// ====================================================

// --- Add/Remove Book Rows ---
$("#addRow").on("click", function () {
  const container = document.getElementById("bookContainer");
  container.appendChild(createProdRow());
});

$("#bookContainer").on("click", ".removeRow", function () {
  const rows = document.querySelectorAll("#bookContainer .book-row");
  if (rows.length > 1) {
    $(this).closest(".book-row").remove();
  } else {
    Swal.fire("Info", "At least one book row is required", "info");
  }
});

// --- Print ---
// (moved to bottom with custom print logic)

// --- Schedule: Holidays ---
let prodHolidays = [];

// Set default start date to today
document.getElementById("prodStartDate").value = new Date().toISOString().split("T")[0];

// Add holidays when user types and presses Enter or comma
$("#prodHolidays").on("keydown", function (e) {
  if (e.key === "Enter" || e.key === ",") {
    e.preventDefault();
    addHolidays($(this).val());
    $(this).val("");
  }
}).on("blur", function () {
  if ($(this).val().trim()) {
    addHolidays($(this).val());
    $(this).val("");
  }
});

function addHolidays(text) {
  const dates = text.split(",").map((d) => d.trim()).filter((d) => d);
  dates.forEach((d) => {
    // Validate date format
    const parsed = new Date(d);
    if (isNaN(parsed.getTime())) return;
    const dateStr = parsed.toISOString().split("T")[0];
    if (!prodHolidays.includes(dateStr)) {
      prodHolidays.push(dateStr);
    }
  });
  renderHolidayTags();
}

function renderHolidayTags() {
  const html = prodHolidays.map((d, i) => `
    <span class="badge bg-danger d-inline-flex align-items-center gap-1" style="font-size:0.7rem;">
      ${d} <i class="fa fa-xmark" style="cursor:pointer;" onclick="removeHoliday(${i})"></i>
    </span>
  `).join("");
  $("#holidayTags").html(html);
}

function removeHoliday(index) {
  prodHolidays.splice(index, 1);
  renderHolidayTags();
}

/**
 * Calculate finish date: skip Sundays and holidays
 * @param {number} workDays - number of working days needed
 * @returns {{ finishDate: string, calendarDays: number }}
 */
function calcFinishDate(workDays, startStr = document.getElementById("prodStartDate").value, holidays = prodHolidays, workSunday = Boolean(document.getElementById("prodWorkSunday")?.checked)) {
  const start = startStr ? new Date(startStr) : new Date();
  let current = new Date(start);
  let counted = 0;

  while (counted < workDays) {
    current.setDate(current.getDate() + 1);
    const day = current.getDay(); // 0=Sunday
    const dateStr = current.toISOString().split("T")[0];
    // Skip Sunday (unless Sunday OT is enabled) and holidays
    if (day === 0 && !workSunday) continue;
    if (holidays.includes(dateStr)) continue;
    counted++;
  }

  return {
    finishDate: current.toISOString().split("T")[0],
    calendarDays: Math.round((current - start) / 86400000)
  };
}

// --- Production Calculate ---
function runProductionCalc(saveHistory = false) {
  const extraDaysInput = document.getElementById("prodExtraDays");
  const extraDays = extraDaysInput.value === "" ? 0 : Number(extraDaysInput.value);
  if (!Number.isFinite(extraDays) || extraDays < 0 || !Number.isInteger(extraDays * 2)) {
    extraDaysInput.setCustomValidity("Use half-day steps: 0, 0.5, 1, 1.5, 2, 2.5...");
    extraDaysInput.reportValidity();
    $("#prodPrint, #prodExportExcel").hide();
    window._prodData = null;
    return;
  }
  extraDaysInput.setCustomValidity("");
  const waste = getVal("prodWaste", 0) / 100;
  const formsPerDay = getVal("prodFormsPerDay", 10); // forms that can be printed per day (both sides)
  const inkCap = getVal("prodInkCap", 33000);
  const aluCap = getVal("prodAluCap", 15000);
  const powderCap = getVal("prodPowderCap", 22000);
  const blanketLife = getVal("prodBlanketLife", 500000);
  const glueCap = getVal("prodGlueCap", 10000);
  const laminateCap = getVal("prodLamCap", 4000);
  const stapleCap = getVal("prodStapleCap", 10000);
  const wfPackCap = getVal("prodWfPack", 500);
  const mtPackCap = getVal("prodMtPack", 250);
  const glPackCap = getVal("prodGlPack", 100);
  const coverPack = getVal("prodCoverPack", 100);

  let totalInsideA2 = 0, totalCoverA3 = 0;
  let totalPerfectQty = 0, totalStapleQty = 0;
  let totalCTP = 0;
  let totalForms = 0, totalImpressions = 0, totalDaysAll = 0;
  let totalQty = 0;
  let materialSheets = { WF: 0, MT: 0, GL: 0 };
  let hasError = false;
  const errorMessages = [];
  const notices = [];

  const detailTable = document.getElementById("prodDetailTable");
  detailTable.innerHTML = "";

  const rows = document.querySelectorAll("#bookContainer .book-row");
  let processedCount = 0;
  const enteredGroups = [];
  const processedBooks = [];

  rows.forEach((row, index) => {
    row.classList.remove("error-row");

    const groupEl = row.querySelector(".prod-group");
    const group = sanitize(groupEl ? groupEl.value : "");
    if (group) enteredGroups.push(group);
    const titleInput = row.querySelector(".prod-title").value;
    const title = sanitize(titleInput) || "Book " + (index + 1);
    const pagesInput = row.querySelector(".prod-pages");
    let pages = parseInt(pagesInput.value) || 0;
    const originalPages = pages;
    const qty = parseInt(row.querySelector(".prod-qty").value) || 0;
    const material = normalizeMaterial(row.querySelector(".prod-material") ? row.querySelector(".prod-material").value : "WF 80g");
    const baseMat = getBaseMaterial(material);
    const binding = row.querySelector(".prod-binding").value;

    if (pages === 0 && qty === 0) return; // Skip empty rows

    // Validation
    if (pages < 4 && pages > 0) {
      errorMessages.push(`[${title}]: Pages must be at least 4`);
      row.classList.add("error-row");
      hasError = true;
      return;
    }
    if (pages === 0 || qty === 0) {
      errorMessages.push(`[${title}]: Both pages and quantity are required`);
      row.classList.add("error-row");
      hasError = true;
      return;
    }

    // Auto-round pages to fit binding requirement (add blank pages)
    if (binding === "Perfect" && pages % 8 !== 0) {
      const adjusted = Math.ceil(pages / 8) * 8;
      notices.push(`[${title}]: ${pages}pg → ${adjusted}pg (+${adjusted - pages} blank pages for Perfect Binding)`);
      pages = adjusted;

    }
    if (binding === "Staple" && pages % 4 !== 0) {
      const adjusted = Math.ceil(pages / 4) * 4;
      notices.push(`[${title}]: ${pages}pg → ${adjusted}pg (+${adjusted - pages} blank pages for Staple Binding)`);
      pages = adjusted;

    }

    // ===== OFFSET PRINTING CALCULATION =====
    // 1 Form = 8 pages (BOTH sides)
    // 1 A2 sheet = 2 forms = 16 pages
    // Forms = Math.ceil(pages / 8)
    // Formula to Calculate Paper Inside: (forms(A2)/2)*QTY OR ((PAGE/16)*QTY)
    // With waste: insideA2 = Math.ceil(((forms / 2) * qty) * (1 + waste))

    const forms = Math.ceil(pages / 8);
    const netInsideA2 = (forms / 2) * qty;
    const insideA2 = Math.ceil(netInsideA2 * (1 + waste));

    // CTP Plates: 1 Child = 8 plates (4/4 both sides A2)
    const plateCount = forms * 8;

    totalInsideA2 += insideA2;
    materialSheets[baseMat] = (materialSheets[baseMat] || 0) + insideA2;
    totalCTP += plateCount;

    if (binding === "Perfect") {
      totalPerfectQty += qty;
    } else {
      totalStapleQty += qty;
    }

    // Every book needs 1 cover (A3)
    totalCoverA3 += qty;

    // Days calculation
    const daysForBook = roundUpHalfDay(forms / formsPerDay);

    totalForms += forms;
    totalQty += qty;

    processedCount++;
    processedBooks.push({
      group,
      title,
      pages: pages.toLocaleString("en-US"),
      originalPages,
      finalPages: pages,
      addedPages: pages - originalPages,
      qty: qty.toLocaleString("en-US"),
      material,
      binding,
      forms: forms.toLocaleString("en-US"),
      a2: insideA2.toLocaleString("en-US"),
      plates: plateCount.toLocaleString("en-US"),
      days: daysForBook.toLocaleString("en-US"),
      rawQty: qty,
      rawForms: forms,
      rawA2: insideA2,
      rawPlates: plateCount,
      rawDays: daysForBook
    });
  });
  updateGroupDatalist("prodGroupList", enteredGroups);

  if (hasError) {
    Swal.fire("Validation Errors", errorMessages.join("<br>"), "error");
    window._prodData = null;
    $("#prodPrint, #prodExportExcel").hide();
    return;
  }

  $("#prodPageAdjustments").html(notices.length
    ? `<strong>Blank pages added for binding:</strong><br>${notices.join("<br>")}<br><small>Original page inputs are kept. Final pages and added blanks appear on the printed job ticket.</small>`
    : "").toggle(notices.length > 0);

  if (processedCount === 0) {
    detailTable.innerHTML = '<tr><td colspan="9" class="text-muted">Please enter book data above</td></tr>';
    window._prodData = null;
    $("#prodPrint, #prodExportExcel").hide();
    $("#prodDetailFoot").hide();
    return;
  }

  // Render Job Breakdown grouped by Faculty / Group with full-width section headers
  const prodSections = groupBooksByFaculty(processedBooks);
  const orderedBooks = [];
  prodSections.forEach((section) => {
    if (section.label) {
      const sectionQty = section.books.reduce((s, b) => s + b.rawQty, 0);
      const sectionForms = section.books.reduce((s, b) => s + b.rawForms, 0);
      const sectionDays = roundUpHalfDay(sectionForms / formsPerDay);
      const headerTr = document.createElement("tr");
      headerTr.className = "faculty-section-row";
      headerTr.innerHTML = `<td colspan="9" class="text-start"><div class="d-flex justify-content-between align-items-center flex-wrap gap-2"><span>${sanitize(section.label)}</span><span class="faculty-section-meta">${section.books.length} book${section.books.length > 1 ? "s" : ""} · Qty ${fmtInt(sectionQty)} · <span class="faculty-days-pill">${sectionDays} Day${sectionDays === 1 ? "" : "s"}</span></span></div></td>`;
      detailTable.appendChild(headerTr);
    }
    section.books.forEach((b, idxInGroup) => {
      b.num = String(idxInGroup + 1);
      orderedBooks.push(b);
      const tr = document.createElement("tr");
      tr.dataset.group = b.group;
      tr.dataset.originalPages = b.originalPages;
      tr.dataset.finalPages = b.finalPages;
      tr.dataset.addedPages = b.addedPages;
      tr.innerHTML = `
        <td>${idxInGroup + 1}</td>
        <td class="text-start text-truncate" style="max-width:260px"><strong>${b.title}</strong></td>
        <td>${b.pages}${b.addedPages > 0 ? `<div class="blank-pg-note">+${b.addedPages} blank</div>` : ""}</td>
        <td style="color:#2563eb; font-weight:700;">${b.qty}</td>
        <td><span class="badge mat-pill">${b.material}</span></td>
        <td><span class="badge ${b.binding === "Perfect" ? "bg-primary" : "bg-info"}">${b.binding}</span></td>
        <td style="color:#7e22ce; font-weight:700;">${b.forms}</td>
        <td style="color:#dc2626;">${b.plates}</td>
        <td style="background:#eff6ff; color:#1d4ed8; font-weight:700;">${b.days}</td>
      `;
      detailTable.appendChild(tr);
    });
  });

  // Show footer totals
  totalDaysAll = roundUpHalfDay(totalForms / formsPerDay);
  
  // Add extra days (buffer/maintenance/other)
  totalDaysAll += extraDays;
  
  // Calculate finish date (skip Sundays unless Sunday OT + holidays)
  const workSunday = Boolean(document.getElementById("prodWorkSunday")?.checked);
  const schedule = calcFinishDate(totalDaysAll, undefined, prodHolidays, workSunday);
  
  $("#prodDetailFoot").show();
  $("#prodTotalQty2").text(totalQty.toLocaleString("en-US"));
  $("#prodTotalForms").text(totalForms.toLocaleString("en-US"));
  $("#prodTotalA2").text(totalInsideA2.toLocaleString("en-US"));
  $("#prodTotalPlates").text(totalCTP.toLocaleString("en-US"));
  $("#prodTotalDaysCol").text(totalDaysAll.toLocaleString("en-US"));

  // Final material calculations
  // Inside paper packs per material:
  // WF: wfSheets / prodWfPack (default 500)
  // MT: mtSheets / prodMtPack (default 250)
  // GL: glSheets / prodGlPack (default 100)
  const wfPacks = Math.ceil((materialSheets["WF"] || 0) / wfPackCap);
  const mtPacks = Math.ceil((materialSheets["MT"] || 0) / mtPackCap);
  const glPacks = Math.ceil((materialSheets["GL"] || 0) / glPackCap);
  const insidePack = wfPacks + mtPacks + glPacks;
  
  // Cover paper: each book = 1 cover (A3 size) with waste
  // 1 A1 = 4 A3 (A1 → 2 A2 → 4 A3)
  const coverA3WithWaste = Math.ceil(totalCoverA3 * (1 + waste));
  const coverA1 = Math.ceil(coverA3WithWaste / 4);
  const coverPackNeed = Math.ceil(coverA1 / coverPack);

  const ink = Math.ceil(totalInsideA2 / inkCap);
  const alu = Math.ceil(totalInsideA2 / aluCap);
  const powder = Math.ceil(totalInsideA2 / powderCap);
  const blanket = Math.ceil(totalInsideA2 / blanketLife);
  const totalGlue = Math.ceil(totalPerfectQty / glueCap);
  const totalLaminate = Math.ceil(totalQty / laminateCap);
  const totalStaple = Math.ceil(totalStapleQty / stapleCap);

  // Update UI
  $("#prodTotalBooks").text(processedCount.toLocaleString("en-US"));
  $("#prodTotalQty").text(totalQty.toLocaleString("en-US"));
  $("#prodTotalFormsSummary").text(totalForms.toLocaleString("en-US"));
  $("#prodInsideSheets").text(totalInsideA2.toLocaleString("en-US"));
  $("#prodInsidePack").text(insidePack.toLocaleString("en-US"));
  $("#prodCoverPackNeed").text(coverPackNeed.toLocaleString("en-US"));
  $("#prodCtpResult").text(totalCTP.toLocaleString("en-US"));
  $("#prodSpeedBadge").html(`<i class="fa-solid fa-gauge-high"></i> ${formsPerDay.toLocaleString("en-US")} Child/Day`);
  $("#prodDays").text(totalDaysAll.toLocaleString("en-US") + " Work Days");
  const startDate = document.getElementById("prodStartDate").value || new Date().toISOString().split("T")[0];
  $("#prodFinishDate").text(startDate + " → " + schedule.finishDate);

  // Material breakdown badges
  $("#prodWfPackBadge").html(`<i class="fa-solid fa-layer-group"></i> WF: ${(materialSheets["WF"] || 0).toLocaleString("en-US")} sh (${wfPacks.toLocaleString("en-US")} pk @${wfPackCap})`);
  $("#prodMtPackBadge").html(`<i class="fa-solid fa-layer-group"></i> MT: ${(materialSheets["MT"] || 0).toLocaleString("en-US")} sh (${mtPacks.toLocaleString("en-US")} pk @${mtPackCap})`);
  $("#prodGlPackBadge").html(`<i class="fa-solid fa-layer-group"></i> GL: ${(materialSheets["GL"] || 0).toLocaleString("en-US")} sh (${glPacks.toLocaleString("en-US")} pk @${glPackCap})`);
  $("#prodCoverBadge").html(`<i class="fa-solid fa-box"></i> Cover: ${coverA3WithWaste.toLocaleString("en-US")} A3 (${coverPackNeed.toLocaleString("en-US")} pk @${coverPack})`);

  $("#prodInk").text(ink.toLocaleString("en-US"));
  $("#prodAlu").text(alu.toLocaleString("en-US"));
  $("#prodPowder").text(powder.toLocaleString("en-US"));
  $("#prodBlanket").text(blanket.toLocaleString("en-US"));
  $("#prodGlue").text(totalGlue.toLocaleString("en-US"));
  $("#prodLam").text(totalLaminate.toLocaleString("en-US"));
  $("#prodStaple").text(totalStaple.toLocaleString("en-US"));

  // Store for export/print
  window._prodData = {
    books: orderedBooks,
    totalBooks: processedCount, totalQty,
    totalForms, totalInsideA2, totalCTP, totalDaysAll,
    insidePack, coverPackNeed, ink, alu, powder, blanket,
    totalGlue, totalLaminate, totalStaple,
    materialSheets, wfPacks, mtPacks, glPacks,
    wfPackCap, mtPackCap, glPackCap, coverPack,
    formsPerDay, extraDays,
    wfSheets: materialSheets.WF, mtSheets: materialSheets.MT, glSheets: materialSheets.GL,
    wfPackSize: wfPackCap, mtPackSize: mtPackCap, glPackSize: glPackCap,
    coverSheetsA3: coverA3WithWaste, coverPackSize: coverPack,
    startDate,
    finishDate: schedule.finishDate, calendarDays: schedule.calendarDays,
    holidays: prodHolidays.length,
    workSunday
  };

  $("#prodPrint").show();
  $("#prodExportExcel").show();
  if (saveHistory) saveProductionHistory(window._prodData);
}

const productionSettingIds = ["prodFormsPerDay", "prodWaste", "prodBlanketLife", "prodWfPack", "prodMtPack", "prodGlPack", "prodCoverPack", "prodInkCap", "prodAluCap", "prodPowderCap", "prodGlueCap", "prodLamCap", "prodStapleCap", "prodExtraDays", "prodStartDate"];

function saveProductionHistory(data) {
  const entry = {
    timestamp: new Date().toLocaleString(),
    settings: {
      ...Object.fromEntries(productionSettingIds.map(id => [id, document.getElementById(id).value])),
      prodWorkSunday: Boolean(document.getElementById("prodWorkSunday")?.checked)
    },
    holidays: [...prodHolidays],
    books: data.books.map(book => ({
      group: book.group || "",
      title: book.title,
      pages: book.originalPages,
      qty: book.rawQty,
      material: book.material,
      binding: book.binding
    }))
  };
  const signature = JSON.stringify({settings: entry.settings, holidays: entry.holidays, books: entry.books});
  if (prodHistory[0]?.signature === signature) return;
  entry.signature = signature;
  prodHistory.unshift(entry);
  if (prodHistory.length > 50) prodHistory.pop();
  try { localStorage.setItem("offsetHistory", JSON.stringify(prodHistory)); } catch (error) { console.warn("Could not save Offset history", error); }
  updateProductionHistoryUI();
}

function updateProductionHistoryUI() {
  const html = prodHistory.map((entry, index) => {
    const qty = entry.books.reduce((sum, book) => sum + (Number(book.qty) || 0), 0);
    const firstTitle = entry.books[0]?.title || "Offset job";
    return `<div class="history-card p-2 mb-1 rounded border small" data-index="${index}" role="button"><b>${sanitize(entry.timestamp)}</b> | ${sanitize(firstTitle)}${entry.books.length > 1 ? ` +${entry.books.length - 1} books` : ""} | Qty ${fmtInt(qty)}</div>`;
  }).join("") || '<div class="text-muted small p-2">No saved Offset jobs yet. Calculate a job to save it here.</div>';
  $("#prodHistoryCards").html(html);
}

$("#toggleProdHistory").on("click", () => $("#prodHistoryArea").toggle());
$("#clearProdHistory").on("click", function () {
  prodHistory = [];
  localStorage.removeItem("offsetHistory");
  updateProductionHistoryUI();
});
$("#prodHistoryCards").on("click", ".history-card", function () {
  const entry = prodHistory[$(this).data("index")];
  if (!entry) return;
  productionSettingIds.forEach(id => { if (entry.settings?.[id] !== undefined) $(`#${id}`).val(entry.settings[id]); });
  if (document.getElementById("prodWorkSunday")) document.getElementById("prodWorkSunday").checked = Boolean(entry.settings?.prodWorkSunday);
  prodHolidays = Array.isArray(entry.holidays) ? [...entry.holidays] : [];
  renderHolidayTags();
  const container = document.getElementById("bookContainer");
  container.innerHTML = "";
  (entry.books || []).forEach(book => {
    const row = createProdRow();
    row.querySelector(".prod-group").value = book.group || "";
    row.querySelector(".prod-title").value = book.title || "";
    row.querySelector(".prod-pages").value = book.pages;
    row.querySelector(".prod-qty").value = book.qty;
    row.querySelector(".prod-material").value = book.material || "WF";
    row.querySelector(".prod-binding").value = book.binding || "Perfect";
    container.appendChild(row);
  });
  if (!container.children.length) container.appendChild(createProdRow());
  $("#prodHistoryArea").hide();
  runProductionCalc(false);
});
updateProductionHistoryUI();

// Function to update speed badge dynamically in real time
function updateSpeedBadge() {
  const speed = getVal("prodFormsPerDay", 10);
  $("#prodSpeedBadge").html(`<i class="fa-solid fa-gauge-high"></i> ${speed.toLocaleString("en-US")} Child/Day`);
}

// Initial speed badge setup
updateSpeedBadge();

// --- Button click + auto-calculate on input change ---
$("#prodCalculate").on("click", () => runProductionCalc(true));

// Auto-calculate & update speed badge dynamically whenever any input changes
$(document).on("input change keyup", "#bookContainer input, #bookContainer select, #prodSettings input, #prodFormsPerDay, #prodWaste, #prodBlanketLife, #prodWfPack, #prodMtPack, #prodGlPack, #prodCoverPack, #prodInkCap, #prodAluCap, #prodPowderCap, #prodGlueCap, #prodLamCap, #prodStapleCap, #prodExtraDays, #prodStartDate, #prodWorkSunday", function () {
  updateSpeedBadge();
  clearTimeout(window._prodCalcTimer);
  window._prodCalcTimer = setTimeout(function () {
    const hasData = $("#bookContainer .prod-pages").toArray().some((el) => el.value > 0);
    if (hasData) runProductionCalc();
  }, 300);
});

// ====================================================
// PRODUCTION: EXPORT EXCEL
// ====================================================
$("#prodExportExcel").on("click", function () {
  const d = window._prodData;
  if (!d || !d.books.length) {
    Swal.fire("Info", "No data. Calculate first.", "info");
    return;
  }

  const data = [];
  data.push(["Production Job Calculation"]);
  data.push(["Generated:", new Date().toLocaleString("en-US")]);
  data.push([]);

  // Summary
  data.push(["SUMMARY"]);
  data.push(["Total Books", d.totalBooks]);
  data.push(["Total Qty", d.totalQty]);
  data.push(["Total Children", d.totalForms]);
  data.push(["Producing Speed", `${d.formsPerDay || 10} Child/Day`]);
  data.push(["A2 Sheets (Total)", d.totalInsideA2]);
  data.push(["Inside Packs (Total)", d.insidePack]);
  data.push(["WF Sheets / Packs", `${d.materialSheets.WF || 0} sheets / ${d.wfPacks || 0} packs (@${d.wfPackCap} sh/pk)`]);
  data.push(["MT Sheets / Packs", `${d.materialSheets.MT || 0} sheets / ${d.mtPacks || 0} packs (@${d.mtPackCap} sh/pk)`]);
  data.push(["GL Sheets / Packs", `${d.materialSheets.GL || 0} sheets / ${d.glPacks || 0} packs (@${d.glPackCap} sh/pk)`]);
  data.push(["Cover Packs", d.coverPackNeed]);
  data.push(["CTP Plates", d.totalCTP]);
  data.push(["Total Days (Work)", d.totalDaysAll]);
  data.push(["Finish Date", d.finishDate]);
  data.push(["Holidays Excluded", d.holidays]);
  data.push([]);

  // Job Breakdown
  const merges = [];
  data.push(["JOB BREAKDOWN"]);
  data.push(["#", "Title", "Pages", "Qty", "Material", "Binding", "Child", "A2 Sheets", "Plates", "Days", "Original Pages", "Blank Pages Added"]);
  groupBooksByFaculty(d.books).forEach((section) => {
    if (section.label) {
      const rowIdx = data.length;
      const sectionForms = section.books.reduce((s, b) => s + (b.rawForms || 0), 0);
      const sectionDays = roundUpHalfDay(sectionForms / (d.formsPerDay || 10));
      data.push([`${section.label}  (${section.books.length} books · ${sectionDays} Days)`]);
      merges.push({ s: { r: rowIdx, c: 0 }, e: { r: rowIdx, c: 11 } });
    }
    section.books.forEach((b, idxInGroup) => {
      data.push([idxInGroup + 1, b.title, b.pages, b.qty, b.material, b.binding, b.forms, b.a2, b.plates, b.days, b.originalPages, b.addedPages]);
    });
  });
  data.push(["", "TOTAL", "", d.totalQty, "", "", d.totalForms, d.totalInsideA2, d.totalCTP, d.totalDaysAll]);
  data.push([]);

  // Consumables
  data.push(["CONSUMABLES"]);
  data.push(["Ink", "Alu", "Powder", "Blanket", "Glue", "Laminate", "Staples"]);
  data.push([d.ink, d.alu, d.powder, d.blanket, d.totalGlue, d.totalLaminate, d.totalStaple]);

  const ws = XLSX.utils.aoa_to_sheet(data);
  if (merges.length) ws["!merges"] = merges;
  ws["!cols"] = [
    { wch: 5 }, { wch: 28 }, { wch: 10 }, { wch: 10 }, { wch: 8 }, { wch: 10 },
    { wch: 8 }, { wch: 12 }, { wch: 8 }, { wch: 6 }
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Production");
  XLSX.writeFile(wb, "production_" + new Date().toISOString().split("T")[0] + ".xlsx");
});

// ====================================================
// PRODUCTION: CUSTOM PRINT & SELECTION
// ====================================================
$("#prodPrint, #costPrint, #mixedPrint").on("click", function () {
  const digital = this.id === "costPrint";
  const mixed = this.id === "mixedPrint";
  window._printMachine = mixed ? "mixed" : digital ? "digital" : "offset";
  const d = mixed ? window._mixedData : digital ? window._costData : window._prodData;
  $("#optConsumables").closest(".col-6").toggle(!digital);
  $("label[for='optSummary']").text("Summary Cards");
  const allBooks = mixed ? (d ? [...d.offsetBooks, ...d.digitalBooks] : []) : (d?.books || []);
  if (!d || !allBooks.length) {
    if (typeof Swal !== "undefined") {
      Swal.fire({ icon: "warning", title: "No Data", text: "Please calculate production before printing." });
    } else {
      alert("Please calculate production before printing.");
    }
    return;
  }

  // Populate Machine quick filter chips for Mixed mode
  if (mixed) {
    $("#printMachineFilters").html(`
      <span class="small text-muted me-1 align-self-center">Press:</span>
      <button type="button" class="btn btn-outline-dark btn-xs py-0 px-2 print-machine-filter active" data-machine="__ALL__">All (Combined)</button>
      ${d.offsetBooks.length ? `<button type="button" class="btn btn-outline-primary btn-xs py-0 px-2 print-machine-filter" data-machine="Offset">Offset Only (${d.offsetBooks.length})</button>` : ""}
      ${d.digitalBooks.length ? `<button type="button" class="btn btn-outline-success btn-xs py-0 px-2 print-machine-filter" data-machine="Digital">Digital Only (${d.digitalBooks.length})</button>` : ""}
    `).show();
  } else {
    $("#printMachineFilters").html("").hide();
  }

  // Populate Faculty / Group quick filter chips if any book has a group
  const uniqueGroups = [...new Set(allBooks.map((b) => sanitize(b.group)).filter(Boolean))];
  const hasUngrouped = allBooks.some((b) => !sanitize(b.group));
  if (uniqueGroups.length > 0) {
    let chipHtml = '<span class="small text-muted me-1 align-self-center">By Faculty:</span>';
    chipHtml += '<button type="button" class="btn btn-outline-primary btn-xs py-0 px-2 print-group-filter active" data-group="__ALL__">All</button>';
    uniqueGroups.forEach((g) => {
      chipHtml += `<button type="button" class="btn btn-outline-primary btn-xs py-0 px-2 print-group-filter" data-group="${g}">${g}</button>`;
    });
    if (hasUngrouped) {
      chipHtml += '<button type="button" class="btn btn-outline-secondary btn-xs py-0 px-2 print-group-filter" data-group="">No Group</button>';
    }
    $("#printGroupFilters").html(chipHtml).show();
  } else {
    $("#printGroupFilters").html("").hide();
  }

  // Populate book checkboxes
  let bookHtml = "";
  allBooks.forEach((b, i) => {
    const grp = sanitize(b.group);
    const grpTag = grp ? `<span class="badge group-badge me-1">${grp}</span>` : "";
    const mTag = mixed ? `<span class="badge ${b.machine === "Offset" ? "bg-primary" : "bg-success"} me-1">${b.machine}</span>` : "";
    const metric = (digital || b.machine === "Digital") ? fmtInt(b.sheets) + " Sheets" : b.forms + " Child";
    bookHtml += `
      <div class="form-check form-check-inline mb-1">
        <input class="form-check-input print-book-opt" type="checkbox" id="printBook_${i}" value="${i}" data-group="${grp}" data-machine="${b.machine || ""}" checked>
        <label class="form-check-label small" for="printBook_${i}">${i + 1}. ${mTag}${grpTag}${sanitize(b.title) || "Book " + (i + 1)} <span class="badge bg-light text-dark border ms-1">${metric}</span></label>
      </div>`;
  });
  $("#printBookCheckboxes").html(bookHtml);

  // Auto-select sensible print density based on job count
  const bookCount = allBooks.length;
  const autoScale = bookCount <= 5 ? "xl" : bookCount <= 10 ? "large" : bookCount <= 16 ? "medium" : "compact";
  $("#printScaleSelect").val(autoScale);

  buildPrintPreview();
  const modalEl = document.getElementById("printPreviewModal");
  if (modalEl) {
    const modal = bootstrap.Modal.getOrCreateInstance(modalEl);
    modal.show();
  }
});

// Rebuild preview when section checkboxes or print scale change
$(document).on("change", ".print-opt, .print-book-opt, #printScaleSelect", function () {
  buildPrintPreview();
});

// Select / Deselect all sections
$(document).on("click", "#selectAllPrintOpts", function () {
  $(".print-opt").prop("checked", true);
  buildPrintPreview();
});

$(document).on("click", "#clearAllPrintOpts", function () {
  $(".print-opt").prop("checked", false);
  buildPrintPreview();
});

function applyPrintChipFilters() {
  const activeMachine = $(".print-machine-filter.active").attr("data-machine") || "__ALL__";
  const activeGroup = $(".print-group-filter.active").attr("data-group");
  const filterGroup = activeGroup !== undefined ? activeGroup : "__ALL__";
  $(".print-book-opt").each(function () {
    const itemGroup = $(this).attr("data-group") || "";
    const itemMachine = $(this).attr("data-machine") || "";
    const matchMachine = activeMachine === "__ALL__" || itemMachine === activeMachine;
    const matchGroup = filterGroup === "__ALL__" || itemGroup === filterGroup;
    $(this).prop("checked", matchMachine && matchGroup);
  });
  buildPrintPreview();
}

// Select / Deselect all books
$(document).on("click", "#selectAllPrintBooks", function (e) {
  e.preventDefault();
  $(".print-book-opt").prop("checked", true);
  $(".print-group-filter").removeClass("active").filter('[data-group="__ALL__"]').addClass("active");
  $(".print-machine-filter").removeClass("active").filter('[data-machine="__ALL__"]').addClass("active");
  buildPrintPreview();
});

$(document).on("click", "#clearAllPrintBooks", function (e) {
  e.preventDefault();
  $(".print-book-opt").prop("checked", false);
  $(".print-group-filter, .print-machine-filter").removeClass("active");
  buildPrintPreview();
});

// Quick filter books by Faculty / Group or Press Machine
$(document).on("click", ".print-group-filter", function () {
  $(".print-group-filter").removeClass("active");
  $(this).addClass("active");
  applyPrintChipFilters();
});

$(document).on("click", ".print-machine-filter", function () {
  $(".print-machine-filter").removeClass("active");
  $(this).addClass("active");
  applyPrintChipFilters();
});

function buildPrintPreview() {
  if (window._printMachine === "mixed") { buildMixedPrintPreview(); return; }
  if (window._printMachine === "digital") { buildDigitalPrintPreview(); return; }
  const d = window._prodData;
  if (!d) return;

  const scale = $("#printScaleSelect").val() || "xl";
  const showHeader = $("#optHeader").is(":checked");
  const showSummary = $("#optSummary").is(":checked");
  const showMaterials = $("#optMaterials").is(":checked");
  const showBreakdown = $("#optBreakdown").is(":checked");
  const showConsumables = $("#optConsumables").is(":checked");
  const showSignatures = $("#optSignatures").is(":checked");

  // Selected books
  const selectedBookIndices = [];
  $(".print-book-opt:checked").each(function () {
    selectedBookIndices.push(parseInt($(this).val(), 10));
  });

  const allBooksCount = d.books.length;
  const isSubset = selectedBookIndices.length > 0 && selectedBookIndices.length < allBooksCount;
  const booksToDisplay = d.books.filter((_, idx) => selectedBookIndices.includes(idx));

  // Compute stats for displayed books if subset, otherwise full project
  let dispBooks = booksToDisplay.length;
  let dispQty = 0;
  let dispForms = 0;
  let dispA2 = 0;
  let dispPlates = 0;
  let dispDays = 0;

  if (isSubset) {
    booksToDisplay.forEach(b => {
      dispQty += b.rawQty || 0;
      dispForms += b.rawForms || 0;
      dispA2 += b.rawA2 || 0;
      dispPlates += b.rawPlates || 0;
      dispDays += b.rawDays || 0;
    });
  } else {
    dispBooks = d.totalBooks;
    dispQty = d.totalQty;
    dispForms = d.totalForms;
    dispA2 = d.totalInsideA2;
    dispPlates = d.totalCTP;
    dispDays = d.totalDaysAll;
  }

  let html = `<div class="print-container print-scale-${scale}">`;

  // 1. Header
  if (showHeader) {
    html += `
      <div class="print-header mb-3 pb-2 border-bottom">
        <div class="d-flex justify-content-between align-items-center mb-1">
          <div class="text-start">
            <h4 class="fw-bold mb-1 text-dark"><i class="fa-solid fa-industry text-primary me-1"></i> Production Job Ticket</h4>
            <div class="d-flex gap-2 mt-1">
              <span class="badge bg-dark px-3 py-1">${dispBooks} Job${dispBooks > 1 ? "s" : ""}</span>
              <span class="badge bg-primary px-3 py-1">${dispQty.toLocaleString("en-US")} Total Qty</span>
              <span class="badge bg-purple px-3 py-1" style="background:#8e44ad; color:#fff;">${dispForms.toLocaleString("en-US")} Children</span>
            </div>
          </div>
          <div class="text-end" style="font-size: 13.5px; color:#475569;">
            <div><b>Start Date:</b> <span class="badge bg-primary px-2 py-1" style="font-size: 13px;">${d.startDate || document.getElementById("prodStartDate")?.value || new Date().toISOString().split("T")[0]}</span></div>
            <div class="mt-1"><b>Target Finish:</b> <span class="badge bg-success px-2 py-1" style="font-size: 13px;">${d.finishDate}</span></div>
          </div>
        </div>
        <div class="meta-bar d-flex justify-content-center gap-4 text-muted flex-wrap mt-2 pt-2 border-top" style="font-size: 13px;">
          <span><i class="fa-solid fa-gauge-high text-primary"></i> <b>Speed:</b> ${d.formsPerDay || 10} Child/Day</span>
          <span><i class="fa-solid fa-calendar-day text-secondary"></i> <b>Work Days:</b> ${dispDays} Days</span>
          <span><i class="fa-solid fa-play text-primary"></i> <b>Start:</b> ${d.startDate || document.getElementById("prodStartDate")?.value || new Date().toISOString().split("T")[0]}</span>
          <span><i class="fa-solid fa-flag-checkered text-success"></i> <b>Finish:</b> ${d.finishDate}</span>
          ${d.workSunday ? '<span class="badge bg-warning text-dark">Sunday OT</span>' : ""}
        </div>
      </div>`;
  }

  // 2. 7 Summary Cards
  if (showSummary) {
    html += `
      <div class="prod-summary-grid mb-3">
        <div class="summary-box" style="background:#f8fafc; border:2.5px solid #64748b;">
          <div class="tiny-label" style="font-weight:800; color:#475569;">BOOKS</div>
          <h5 class="mb-0 fw-bold" style="color:#1e293b;">${dispBooks.toLocaleString("en-US")}</h5>
        </div>
        <div class="summary-box" style="background:#eff6ff; border:2.5px solid #3b82f6;">
          <div class="tiny-label" style="font-weight:800; color:#1d4ed8;">TOTAL QTY</div>
          <h5 class="mb-0 fw-bold" style="color:#1e40af;">${dispQty.toLocaleString("en-US")}</h5>
        </div>
        <div class="summary-box" style="background:#faf5ff; border:2.5px solid #a855f7;">
          <div class="tiny-label" style="font-weight:800; color:#7e22ce;">TOTAL CHILDREN</div>
          <h5 class="mb-0 fw-bold" style="color:#6b21a8;">${dispForms.toLocaleString("en-US")}</h5>
        </div>
        <div class="summary-box" style="background:#f0fdf4; border:2.5px solid #22c55e;">
          <div class="tiny-label" style="font-weight:800; color:#15803d;">A2 SHEETS</div>
          <h5 class="mb-0 fw-bold" style="color:#166534;">${dispA2.toLocaleString("en-US")}</h5>
        </div>
        <div class="summary-box" style="background:#fffbeb; border:2.5px solid #f59e0b;">
          <div class="tiny-label" style="font-weight:800; color:#b45309;">INSIDE PACKS</div>
          <h5 class="mb-0 fw-bold" style="color:#92400e;">${d.insidePack.toLocaleString("en-US")}</h5>
        </div>
        <div class="summary-box" style="background:#fef2f2; border:2.5px solid #ef4444;">
          <div class="tiny-label" style="font-weight:800; color:#b91c1c;">COVER PACKS</div>
          <h5 class="mb-0 fw-bold" style="color:#991b1b;">${d.coverPackNeed.toLocaleString("en-US")}</h5>
        </div>
        <div class="summary-box" style="background:#f0fdfa; border:2.5px solid #14b8a6;">
          <div class="tiny-label" style="font-weight:800; color:#0f766e;">CTP PLATES</div>
          <h5 class="mb-0 fw-bold" style="color:#115e59;">${dispPlates.toLocaleString("en-US")}</h5>
        </div>
      </div>`;
  }

  // 3. Paper Pack Badges
  if (showMaterials) {
    html += `
      <div class="material-badges-row mb-3">
        <span class="badge" style="background:#2563eb !important; color:#fff;"><i class="fa-solid fa-layer-group"></i> WF: ${(d.wfSheets || 0).toLocaleString("en-US")} sh (${(d.wfPacks || 0).toLocaleString("en-US")} pk @${d.wfPackSize || 500})</span>
        <span class="badge" style="background:#64748b !important; color:#fff;"><i class="fa-solid fa-layer-group"></i> MT: ${(d.mtSheets || 0).toLocaleString("en-US")} sh (${(d.mtPacks || 0).toLocaleString("en-US")} pk @${d.mtPackSize || 250})</span>
        <span class="badge" style="background:#334155 !important; color:#fff;"><i class="fa-solid fa-layer-group"></i> GL: ${(d.glSheets || 0).toLocaleString("en-US")} sh (${(d.glPacks || 0).toLocaleString("en-US")} pk @${d.glPackSize || 100})</span>
        <span class="badge" style="background:#dc2626 !important; color:#fff;"><i class="fa-solid fa-box"></i> Cover: ${(d.coverSheetsA3 || 0).toLocaleString("en-US")} A3 (${(d.coverPackNeed || 0).toLocaleString("en-US")} pk @${d.coverPackSize || 100})</span>
      </div>`;
  }

  // 4. Job Breakdown Table
  if (showBreakdown) {
    html += `
      <div class="card print-flow-card p-3 mb-3 border">
        <div class="d-flex justify-content-between align-items-center mb-2 flex-wrap gap-2">
          <h6 class="fw-bold mb-0"><i class="fa-solid fa-list-check text-primary me-1"></i> Job Breakdown <span class="text-muted fw-normal" style="font-size:12px;">(1 Child = 8pg BOTH sides)</span></h6>
          <div class="d-flex gap-2 align-items-center">
            <span class="badge bg-primary">${d.formsPerDay || 10} Child/Day</span>
            <span class="badge bg-secondary">${dispDays} Work Days</span>
            <span class="badge bg-success">${d.startDate || document.getElementById("prodStartDate")?.value || ""} → ${d.finishDate}</span>
          </div>
        </div>
        <div class="table-responsive" style="overflow:visible;">
          <table class="table table-bordered text-center align-middle mb-0">
            <thead>
              <tr style="background:#f1f5f9; color:#1e293b;">
                <th style="width:40px;">#</th>
                <th class="text-start">Title</th>
                <th>Final Pg</th>
                <th style="color:#2563eb;">Qty</th>
                <th>Mat</th>
                <th>Bind</th>
                <th style="color:#7e22ce;">Child</th>
                <th style="color:#dc2626;">Plates</th>
                <th style="background:#2563eb; color:#fff;">Days</th>
              </tr>
            </thead>`;
    if (booksToDisplay.length === 0) {
      html += `<tbody><tr><td colspan="9" class="text-muted py-2">No books selected</td></tr></tbody>`;
    } else {
      groupBooksByFaculty(booksToDisplay).forEach((section) => {
        html += `<tbody class="faculty-group-tbody">`;
        if (section.label) {
          const sectionQty = section.books.reduce((s, b) => s + (b.rawQty || 0), 0);
          const sectionForms = section.books.reduce((s, b) => s + (b.rawForms || 0), 0);
          const sectionDays = roundUpHalfDay(sectionForms / (d.formsPerDay || 10));
          html += renderFacultySectionRow(section.label, 9, section.books.length, sectionQty, sectionDays);
        }
        section.books.forEach((b, idxInGroup) => {
          html += `
            <tr>
              <td>${idxInGroup + 1}</td>
              <td class="text-start fw-semibold">${b.title}</td>
              <td>${b.pages}${b.addedPages ? `<div class="blank-pg-note">+${b.addedPages} blank</div>` : ""}</td>
              <td style="color:#2563eb; font-weight:700;">${b.qty}</td>
              <td><span class="badge bg-light text-dark border">${b.material}</span></td>
              <td><span class="badge ${b.binding === 'Perfect' ? 'bg-primary' : 'bg-info'}">${b.binding}</span></td>
              <td style="color:#7e22ce; font-weight:700;">${b.forms}</td>
              <td style="color:#dc2626;">${b.plates}</td>
              <td style="background:#eff6ff; font-weight:700; color:#2563eb;">${b.days}</td>
            </tr>`;
        });
        html += `</tbody>`;
      });
    }
    html += `
            <tfoot>
              <tr class="total-row">
                <td colspan="2" class="text-end">TOTAL</td>
                <td>—</td>
                <td>${dispQty.toLocaleString("en-US")}</td>
                <td>—</td>
                <td>—</td>
                <td>${dispForms.toLocaleString("en-US")}</td>
                <td>${dispPlates.toLocaleString("en-US")}</td>
                <td class="total-days-offset">${dispDays.toLocaleString("en-US")}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>`;
  }

  const adjustedBooks = booksToDisplay.filter(b => b.addedPages > 0);
  if (adjustedBooks.length) {
    html += `<div class="card print-flow-card p-3 mb-3 border"><h6 class="fw-bold">Blank Pages Added for Binding</h6><p class="small">Final pages include blank pages required by the selected binding. Confirm their placement in the artwork before printing.</p><table class="table table-bordered small"><thead><tr><th>Faculty / Group</th><th>Book</th><th>Original</th><th>Added blanks</th><th>Final</th></tr></thead><tbody>${adjustedBooks.map(b => `<tr><td>${renderGroupBadge(b.group)}</td><td>${b.title}</td><td>${b.originalPages}</td><td>+${b.addedPages}</td><td>${b.finalPages}</td></tr>`).join("")}</tbody></table></div>`;
  }

  // 5. Consumables
  if (showConsumables) {
    html += `
      <div class="card p-3 mb-3 border">
        <h6 class="fw-bold mb-2"><i class="fa-solid fa-toolbox text-primary me-1"></i> Consumables Requirement</h6>
        <div class="table-responsive" style="overflow:visible;">
          <table class="table table-bordered text-center align-middle mb-0 consumables-table">
            <thead>
              <tr style="background:#f1f5f9; color:#1e293b;">
                <th style="color:#dc2626;">Ink (CMYK)</th>
                <th style="color:#7e22ce;">Alu (bottle)</th>
                <th style="color:#2563eb;">Powder</th>
                <th style="color:#16a34a;">Blanket</th>
                <th style="color:#ea580c;">Glue</th>
                <th style="color:#d97706;">Lam</th>
                <th style="color:#0d9488;">Staple</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td class="fw-bold" style="color:#dc2626;">${(d.ink || 0).toLocaleString("en-US")}</td>
                <td class="fw-bold" style="color:#7e22ce;">${(d.alu || 0).toLocaleString("en-US")}</td>
                <td class="fw-bold" style="color:#2563eb;">${(d.powder || 0).toLocaleString("en-US")}</td>
                <td class="fw-bold" style="color:#16a34a;">${(d.blanket || 0).toLocaleString("en-US")}</td>
                <td class="fw-bold" style="color:#ea580c;">${(d.totalGlue || 0).toLocaleString("en-US")}</td>
                <td class="fw-bold" style="color:#d97706;">${(d.totalLaminate || 0).toLocaleString("en-US")}</td>
                <td class="fw-bold" style="color:#0d9488;">${(d.totalStaple || 0).toLocaleString("en-US")}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>`;
  }

  // 6. Signatures
  if (showSignatures) {
    html += `
      <div class="print-signature-block">
        <div class="print-signature-box">Prepared By</div>
        <div class="print-signature-box">Production Mgr</div>
        <div class="print-signature-box">Press Operator</div>
        <div class="print-signature-box">QA / Delivery</div>
      </div>`;
  }

  html += `</div>`; // end print-container

  $("#printArea").html(html);
}

// Print customized ticket
$("#doPrint").on("click", function () {
  const content = document.getElementById("printArea").innerHTML;
  const scale = $("#printScaleSelect").val() || "xl";
  const win = window.open("", "_blank");
  win.document.write(`<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <title>Production Job Ticket</title>
  <link href="https://fonts.googleapis.com/css2?family=Kantumruy+Pro:wght@300;400;500;600;700&family=Poppins:wght@300;400;500;600;700;800&display=swap" rel="stylesheet">
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
  <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.2/css/all.min.css" rel="stylesheet">
  <style>
    @page {
      size: A4 portrait;
      margin: 6mm 7mm 6mm 7mm;
    }
    * {
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
      color-adjust: exact !important;
      box-sizing: border-box;
    }
    body {
      font-family: 'Poppins', 'Kantumruy Pro', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
      background: #fff;
      color: #0f172a;
      margin: 0;
      padding: 4mm 5mm;
      font-size: 13.5px;
      line-height: 1.45;
    }
    .print-header {
      margin-bottom: 16px !important;
      padding-bottom: 10px !important;
      border-bottom: 2px solid #e2e8f0 !important;
    }
    .print-header h4 {
      font-size: 26px !important;
      font-weight: 800 !important;
      margin: 0 0 6px 0 !important;
      color: #0f172a !important;
    }
    .print-header .badge {
      font-size: 13px !important;
      padding: 5px 12px !important;
      font-weight: 600 !important;
    }
    .print-header .meta-bar {
      font-size: 13px !important;
      padding: 8px 16px !important;
      background: #f8fafc !important;
      border: 1px solid #e2e8f0 !important;
      border-radius: 6px !important;
      margin-top: 8px !important;
    }
    .prod-summary-grid {
      display: flex !important;
      flex-direction: row !important;
      flex-wrap: nowrap !important;
      gap: 8px !important;
      width: 100% !important;
      margin-bottom: 16px !important;
    }
    .prod-summary-grid > .summary-box {
      flex: 1 1 0 !important;
      width: 0 !important;
      min-width: 0 !important;
      padding: 10px 4px !important;
      border-radius: 8px !important;
      text-align: center !important;
      display: flex !important;
      flex-direction: column !important;
      justify-content: center !important;
      align-items: center !important;
      min-height: 84px !important;
      box-shadow: none !important;
    }
    .prod-summary-grid .tiny-label {
      font-size: 10.5px !important;
      font-weight: 800 !important;
      letter-spacing: 0.2px !important;
      margin-bottom: 4px !important;
      text-transform: uppercase !important;
      white-space: normal !important;
      word-break: normal !important;
      overflow: visible !important;
      text-overflow: clip !important;
      max-width: 100% !important;
      line-height: 1.15 !important;
      min-height: 26px !important;
      display: flex !important;
      align-items: center !important;
      justify-content: center !important;
      text-align: center !important;
    }
    .prod-summary-grid h5 {
      font-size: 24px !important;
      font-weight: 800 !important;
      margin: 0 !important;
      line-height: 1.1 !important;
    }
    .material-badges-row {
      display: flex !important;
      flex-direction: row !important;
      flex-wrap: nowrap !important;
      justify-content: space-between !important;
      gap: 8px !important;
      width: 100% !important;
      margin-bottom: 16px !important;
    }
    .material-badges-row .badge {
      flex: 1 1 0 !important;
      font-size: 12.5px !important;
      padding: 9px 12px !important;
      text-align: center !important;
      border-radius: 8px !important;
      white-space: nowrap !important;
      font-weight: 600 !important;
      border: 1px solid rgba(0,0,0,0.08) !important;
    }
    .card {
      border: 1.5px solid #cbd5e1 !important;
      border-radius: 8px !important;
      padding: 10px 12px !important;
      margin-bottom: 12px !important;
      box-shadow: none !important;
      page-break-inside: avoid !important;
      break-inside: avoid !important;
    }
    .card.print-flow-card {
      border: none !important;
      border-radius: 0 !important;
      padding: 0 !important;
      page-break-inside: auto !important;
      break-inside: auto !important;
    }
    .table-responsive {
      overflow: visible !important;
    }
    .table thead {
      display: table-header-group !important;
    }
    .table tfoot {
      display: table-row-group !important;
    }
    .table tr {
      page-break-inside: avoid !important;
      break-inside: avoid !important;
    }
    .faculty-section-row {
      page-break-after: avoid !important;
      break-after: avoid !important;
    }
    tbody.faculty-group-tbody {
      page-break-inside: avoid !important;
      break-inside: avoid !important;
    }
    .print-page-break-before {
      page-break-before: always !important;
      break-before: page !important;
    }
    .card h6 {
      font-size: 15px !important;
      font-weight: 700 !important;
      margin: 0 !important;
      color: #0f172a !important;
    }
    .card .badge {
      font-size: 12px !important;
      padding: 4px 10px !important;
      font-weight: 600 !important;
    }
    .table {
      width: 100% !important;
      border-collapse: collapse !important;
      margin-bottom: 0 !important;
      font-size: 13.5px !important;
    }
    .table th {
      padding: 11px 8px !important;
      font-size: 13px !important;
      font-weight: 700 !important;
      vertical-align: middle !important;
      background-color: #f1f5f9 !important;
      border-color: #cbd5e1 !important;
      color: #1e293b !important;
      line-height: 1.2 !important;
    }
    .table td {
      padding: 11px 8px !important;
      font-size: 13.5px !important;
      vertical-align: middle !important;
      border-color: #cbd5e1 !important;
      color: #0f172a !important;
      line-height: 1.35 !important;
    }
    .table td .badge {
      font-size: 12px !important;
      padding: 4px 10px !important;
    }
    .mat-pill {
      background: #f8fafc !important;
      color: #334155 !important;
      border: 1px solid #cbd5e1 !important;
      font-weight: 600 !important;
    }
    .group-badge {
      background: #eef2ff !important;
      color: #3730a3 !important;
      border: 1px solid #c7d2fe !important;
      font-weight: 600 !important;
      white-space: normal !important;
      text-align: left !important;
    }
    .faculty-section-row td {
      background-color: #dce6f7 !important;
      color: #0f172a !important;
      font-weight: 700 !important;
      font-size: 13.5px !important;
      line-height: 1.6 !important;
      padding: 9px 12px !important;
      border-top: 2px solid #94a3b8 !important;
      border-bottom: 1.5px solid #cbd5e1 !important;
    }
    .faculty-section-meta {
      font-size: 11.5px !important;
      font-weight: 600 !important;
      color: #334155 !important;
    }
    .faculty-days-pill {
      color: #1d4ed8 !important;
      font-weight: 800 !important;
    }
    .blank-pg-note {
      font-size: 9px !important;
      font-weight: 400 !important;
      color: #94a3b8 !important;
      line-height: 1.1 !important;
      margin-top: 1px !important;
    }
    .table tfoot tr.total-row td {
      background: #f1f5f9 !important;
      color: #0f172a !important;
      font-weight: 800 !important;
      border-top: 2px solid #94a3b8 !important;
    }
    .table tfoot tr.total-row td.total-days-offset {
      background: #dbeafe !important;
      color: #1d4ed8 !important;
      font-weight: 800 !important;
    }
    .table tfoot tr.total-row td.total-days-digital {
      background: #dcfce7 !important;
      color: #15803d !important;
      font-weight: 800 !important;
    }
    .table tfoot tr td {
      font-size: 14px !important;
      padding: 11px 8px !important;
      font-weight: 800 !important;
    }
    .consumables-table th {
      font-size: 13px !important;
      padding: 10px 8px !important;
    }
    .consumables-table td {
      font-size: 22px !important;
      padding: 14px 8px !important;
      font-weight: 800 !important;
    }
    .print-signature-block {
      display: flex !important;
      flex-direction: row !important;
      justify-content: space-between !important;
      gap: 20px !important;
      margin-top: 35px !important;
      padding-top: 16px !important;
      border-top: 2px dashed #94a3b8 !important;
      font-size: 13.5px !important;
      page-break-inside: avoid !important;
      break-inside: avoid !important;
    }
    .print-signature-box {
      flex: 1 1 0 !important;
      text-align: center !important;
      border-top: 2px solid #1e293b !important;
      margin-top: 75px !important;
      padding-top: 8px !important;
      font-weight: 700 !important;
      color: #0f172a !important;
      font-size: 13.5px !important;
    }

    /* Scaling modifiers */
    body.print-scale-large { font-size: 12.5px; }
    .print-scale-large .print-header h4 { font-size: 22px !important; }
    .print-scale-large .prod-summary-grid > .summary-box { min-height: 74px !important; padding: 8px 4px !important; }
    .print-scale-large .prod-summary-grid .tiny-label { font-size: 9.5px !important; min-height: 23px !important; }
    .print-scale-large .prod-summary-grid h5 { font-size: 20px !important; }
    .print-scale-large .material-badges-row .badge { font-size: 11.5px !important; padding: 7px 10px !important; }
    .print-scale-large .table { font-size: 12px !important; }
    .print-scale-large .table th, .print-scale-large .table td { padding: 8px 6px !important; }
    .print-scale-large .consumables-table td { font-size: 18px !important; padding: 10px 6px !important; }
    .print-scale-large .print-signature-box { margin-top: 55px !important; font-size: 12px !important; }

    body.print-scale-medium { font-size: 11px; }
    .print-scale-medium .print-header h4 { font-size: 18px !important; }
    .print-scale-medium .prod-summary-grid > .summary-box { min-height: 64px !important; padding: 6px 3px !important; }
    .print-scale-medium .prod-summary-grid .tiny-label { font-size: 8.5px !important; min-height: 21px !important; }
    .print-scale-medium .prod-summary-grid h5 { font-size: 17px !important; }
    .print-scale-medium .material-badges-row .badge { font-size: 10.5px !important; padding: 6px 8px !important; }
    .print-scale-medium .table { font-size: 11px !important; }
    .print-scale-medium .table th, .print-scale-medium .table td { padding: 6px 5px !important; }
    .print-scale-medium .consumables-table td { font-size: 15px !important; padding: 8px 5px !important; }
    .print-scale-medium .print-signature-box { margin-top: 40px !important; font-size: 11px !important; }

    body.print-scale-compact { font-size: 9.5px; }
    .print-scale-compact .print-header h4 { font-size: 15px !important; }
    .print-scale-compact .prod-summary-grid > .summary-box { min-height: 52px !important; padding: 4px 2px !important; }
    .print-scale-compact .prod-summary-grid .tiny-label { font-size: 7.5px !important; min-height: 18px !important; }
    .print-scale-compact .prod-summary-grid h5 { font-size: 14px !important; }
    .print-scale-compact .material-badges-row .badge { font-size: 9.5px !important; padding: 4px 6px !important; }
    .print-scale-compact .table { font-size: 9.5px !important; }
    .print-scale-compact .table th, .print-scale-compact .table td { padding: 4px 3px !important; }
    .print-scale-compact .consumables-table td { font-size: 13px !important; padding: 5px 3px !important; }
    .print-scale-compact .print-signature-box { margin-top: 25px !important; font-size: 9.5px !important; }

    @media print {
      body { padding: 0 !important; margin: 0 !important; }
    }
  </style>
</head>
<body class="print-scale-${scale === "fit1" ? "compact" : scale}">
  ${content}
  <script>
    function autoFitPrintPages() {
      const container = document.querySelector(".print-container");
      if (!container) return;
      // Measure exact A4 printable height (297mm minus 6mm top + 6mm bottom margin = 285mm)
      const ruler = document.createElement("div");
      ruler.style.cssText = "position:absolute;visibility:hidden;height:285mm;width:1px;";
      document.body.appendChild(ruler);
      const pageH = ruler.offsetHeight || 1077;
      ruler.remove();

      const h = container.scrollHeight;
      const mode = "${scale}";
      if (mode === "fit1") {
        if (h > pageH) {
          document.body.style.zoom = Math.max(0.45, (pageH / h) * 0.985).toFixed(4);
        }
        return;
      }
      // Skip spillover auto-zoom when explicit machine page breaks are present
      if (document.querySelector(".print-page-break-before")) return;
      // If only a small spillover (<= 30% of a page) lands on a new page, shrink slightly to pull it back cleanly
      const pages = h / pageH;
      const whole = Math.floor(pages);
      const spillover = pages - whole;
      if (whole >= 1 && spillover > 0.01 && spillover <= 0.30) {
        const targetZoom = ((whole * pageH) / h) * 0.985;
        if (targetZoom >= 0.76) {
          document.body.style.zoom = targetZoom.toFixed(4);
        }
      }
    }
    window.addEventListener("load", function () {
      setTimeout(function () {
        autoFitPrintPages();
        window.focus();
        window.print();
      }, 350);
    });
  </script>
</body>
</html>`);
  win.document.close();
});

// Digital and offset share the print selection dialog and ticket styling.
function digitalPaperGroups(books) {
  const groups = new Map();
  books.forEach(b => {
    const base = getBaseMaterial(b.material);
    const key = `${b.paper}-${b.material}`;
    const g = groups.get(key) || {label: key, sheets: 0, pack: b.paper === "A3" ? COST.PACK_A3 : base === "WF" ? COST.PACK_WF_A4 : COST.PACK_MT_A4};
    g.sheets += b.sheets;
    groups.set(key, g);
  });
  groups.set("Cover", {label:"Cover", sheets:books.reduce((n,b)=>n+b.qty,0), pack:COST.COVER_PACK});
  return [...groups.values()].map(g=>({...g, packs:Math.ceil(g.sheets/g.pack)}));
}
function digitalPaperBadges(books) {
  return digitalPaperGroups(books).map((g, i) => {
    const icon = g.label === "Cover" ? "fa-box" : "fa-layer-group";
    const bg = g.label === "Cover" ? "#dc2626" : ["#2563eb", "#64748b", "#334155", "#059669"][i % 4];
    return `<span class="badge px-2 py-1" style="background:${bg} !important; color:#fff;"><i class="fa-solid ${icon}"></i> ${g.label}: ${fmtInt(g.sheets)} sh (${fmtInt(g.packs)} pk @${fmtInt(g.pack)})</span>`;
  }).join("");
}
function buildDigitalPrintPreview() {
  const d = window._costData;
  if (!d) return;
  const indices = [];
  $(".print-book-opt:checked").each(function(){indices.push(Number($(this).val()));});
  const books = d.books.filter((_,i)=>indices.includes(i));
  const qty = books.reduce((n,b)=>n+b.qty,0);
  const sheets = books.reduce((n,b)=>n+b.sheets,0);
  const cost = books.reduce((n,b)=>n+b.pricePerBook*b.qty,0);
  const days = books.length ? roundUpHalfDay(sheets/d.capacity)+d.extraDays : 0;
  const schedule = calcFinishDate(days, d.startDate, d.holidays, Boolean(d.workSunday));
  const groups = digitalPaperGroups(books);
  const cards = [
    ["Books",books.length,"#64748b"], ["Total Qty",fmtInt(qty),"#2563eb"],
    ["Inside Sheets",fmtInt(sheets),"#16a34a"], ["Work Days",days,"#8e44ad"],
    ["Inside Packs",fmtInt(groups.filter(g=>g.label!=="Cover").reduce((n,g)=>n+g.packs,0)),"#d68910"],
    ["Cover Packs",Math.ceil(qty/COST.COVER_PACK),"#dc2626"], ...(costPricingVisible() ? [["Total Cost",fmtPrice(cost),"#16a085"]] : [])
  ];
  const scale = $("#printScaleSelect").val() || "xl";
  let html = `<div class="print-container print-scale-${scale === "fit1" ? "compact" : scale}">`;
  if ($("#optHeader").is(":checked")) html += `
    <div class="print-header mb-3 pb-2 border-bottom">
      <div class="d-flex justify-content-between align-items-center mb-1">
        <div class="text-start">
          <h4 class="fw-bold mb-1 text-dark"><i class="fa-solid fa-print text-success me-1"></i> Digital Production Job Ticket</h4>
          <div class="d-flex gap-2 mt-1 flex-wrap">
            <span class="badge bg-dark px-3 py-1">${books.length} Job${books.length > 1 ? "s" : ""}</span>
            <span class="badge bg-primary px-3 py-1">${fmtInt(qty)} Total Qty</span>
            <span class="badge bg-success px-3 py-1">${fmtInt(sheets)} Inside Sheets</span>
          </div>
        </div>
        <div class="text-end" style="font-size: 13.5px; color:#475569;">
          <div><b>Start Date:</b> <span class="badge bg-primary px-2 py-1">${d.startDate}</span></div>
          <div class="mt-1"><b>Target Finish:</b> <span class="badge bg-success px-2 py-1">${schedule.finishDate}</span></div>
        </div>
      </div>
      <div class="meta-bar d-flex justify-content-center gap-4 text-muted flex-wrap mt-2 pt-2 border-top" style="font-size: 13px;">
        <span><i class="fa-solid fa-gauge-high text-success"></i> <b>Speed:</b> ${fmtInt(d.capacity)} Sheets/Day</span>
        <span><i class="fa-solid fa-calendar-day text-secondary"></i> <b>Work Days:</b> ${days} Days</span>
        <span><i class="fa-solid fa-play text-primary"></i> <b>Start:</b> ${d.startDate}</span>
        <span><i class="fa-solid fa-flag-checkered text-success"></i> <b>Finish:</b> ${schedule.finishDate}</span>
        ${d.workSunday ? '<span class="badge bg-warning text-dark">Sunday OT</span>' : ""}
      </div>
    </div>`;
  if ($("#optSummary").is(":checked")) html += `<div class="prod-summary-grid mb-3">${cards.map(([label,value,color])=>`<div class="summary-box" style="background:#f8fafc;border:2px solid ${color}"><div class="tiny-label" style="color:${color}">${label}</div><h5 style="color:${color}" class="mb-0 fw-bold">${value}</h5></div>`).join("")}</div>`;
  if ($("#optMaterials").is(":checked")) html += `<div class="material-badges-row mb-3">${digitalPaperBadges(books)}</div>`;
  if ($("#optBreakdown").is(":checked")) {
    const digCols = costPricingVisible() ? 10 : 9;
    let digBodies = "";
    if (!books.length) {
      digBodies = `<tbody><tr><td colspan="${digCols}">No books selected</td></tr></tbody>`;
    } else {
      groupBooksByFaculty(books).forEach((section) => {
        digBodies += `<tbody class="faculty-group-tbody">`;
        if (section.label) {
          const sectionQty = section.books.reduce((s, b) => s + b.qty, 0);
          const sectionSheets = section.books.reduce((s, b) => s + b.sheets, 0);
          const sectionDays = roundUpHalfDay(sectionSheets / d.capacity);
          digBodies += renderFacultySectionRow(section.label, digCols, section.books.length, sectionQty, sectionDays);
        }
        section.books.forEach((b, i) => {
          digBodies += `<tr><td>${i + 1}</td><td class="text-start fw-semibold">${sanitize(b.title)}</td><td>${b.pages}</td><td style="color:#2563eb;font-weight:700">${fmtInt(b.qty)}</td><td><span class="badge mat-pill">${b.paper}</span></td><td><span class="badge mat-pill">${b.material}</span></td><td><span class="badge ${b.binding === "Perfect" ? "bg-primary" : "bg-info"}">${b.binding}</span></td><td style="color:#16a34a;font-weight:700">${fmtInt(b.sheets)}</td>${costPricingVisible() ? `<td>${fmtPrice(b.pricePerBook)}</td>` : ""}<td style="background:#f0fdf4;color:#15803d;font-weight:700">${roundUpHalfDay(b.sheets / d.capacity)}</td></tr>`;
        });
        digBodies += `</tbody>`;
      });
    }
    html += `<div class="card print-flow-card p-3 mb-3 border"><div class="d-flex justify-content-between align-items-center mb-2"><h6 class="fw-bold mb-0"><i class="fa-solid fa-list-check text-success me-1"></i> Job Breakdown</h6><div class="d-flex gap-2 align-items-center"><span class="badge bg-success">${fmtInt(d.capacity)} Sheets/Day</span><span class="badge bg-secondary">${days} Work Days</span><span class="badge bg-success">${d.startDate} → ${schedule.finishDate}</span></div></div><div class="table-responsive" style="overflow:visible;"><table class="table table-bordered text-center align-middle mb-0"><thead><tr style="background:#f0fdf4; color:#1e293b;"><th style="width:40px;">#</th><th class="text-start">Title</th><th>Pg</th><th style="color:#2563eb;">Qty</th><th>Paper</th><th>Mat</th><th>Bind</th><th style="color:#16a34a;">Sheets</th>${costPricingVisible() ? "<th>Price/Book</th>" : ""}<th style="background:#059669; color:#fff;">Days</th></tr></thead>${digBodies}<tfoot><tr class="total-row"><td colspan="3" class="text-end">TOTAL</td><td>${fmtInt(qty)}</td><td>—</td><td>—</td><td>—</td><td>${fmtInt(sheets)}</td>${costPricingVisible() ? `<td>${fmtPrice(cost)}</td>` : ""}<td class="total-days-digital">${days}</td></tr></tfoot></table></div></div>`;
  }
  if ($("#optSignatures").is(":checked")) html += `<div class="print-signature-block"><div class="print-signature-box">Prepared By</div><div class="print-signature-box">Production Mgr</div><div class="print-signature-box">Press Operator</div><div class="print-signature-box">QA / Delivery</div></div>`;
  $("#printArea").html(html + "</div>");
}
document.getElementById("costStartDate").value = document.getElementById("prodStartDate").value;

// ====================================================
// TAB 4: MIXED (DIGITAL + OFFSET) PRODUCTION CALCULATOR
// ====================================================
let mixedHistory = readHistory("mixedHistory");

function createMixedRow(item = {}) {
  const machine = item.machine || "Offset";
  const div = document.createElement("div");
  div.className = "book-row row align-items-center g-1 g-md-2";
  div.innerHTML = `
    <div class="col-12 col-sm-6 col-lg-2 mb-1">
      <input class="form-control form-control-sm mixed-group" list="mixedGroupList" placeholder="Faculty / Group" aria-label="Faculty or Group" value="${sanitize(item.group || "")}">
    </div>
    <div class="col-12 col-sm-6 col-lg-2 mb-1">
      <input class="form-control form-control-sm mixed-title" placeholder="Book Title" aria-label="Book Title" value="${sanitize(item.title || "")}">
    </div>
    <div class="col-4 col-sm-3 col-lg-1 mb-1">
      <input class="form-control form-control-sm mixed-pages" type="number" placeholder="Pages" min="1" inputmode="numeric" aria-label="Pages" value="${item.pages || ""}">
    </div>
    <div class="col-4 col-sm-3 col-lg-1 mb-1">
      <input class="form-control form-control-sm mixed-qty" type="number" placeholder="Qty" min="1" inputmode="numeric" aria-label="Quantity" value="${item.qty || ""}">
    </div>
    <div class="col-4 col-sm-3 col-lg-1 mb-1">
      <select class="form-select form-select-sm mixed-machine fw-semibold" aria-label="Print Machine">
        <option value="Offset" ${machine === "Offset" ? "selected" : ""}>Offset</option>
        <option value="Digital" ${machine === "Digital" ? "selected" : ""}>Digital</option>
      </select>
    </div>
    <div class="col-3 col-sm-3 col-lg-1 mb-1">
      <select class="form-select form-select-sm mixed-paper" aria-label="Digital Paper Size" ${machine === "Offset" ? "disabled" : ""} title="Paper size for Digital press">
        <option value="A4" ${(item.paper || "A4") === "A4" ? "selected" : ""}>A4</option>
        <option value="A3" ${item.paper === "A3" ? "selected" : ""}>A3</option>
      </select>
    </div>
    <div class="col-3 col-sm-4 col-lg-1 mb-1">
      <input class="form-control form-control-sm mixed-material" list="matOptions" value="${normalizeMaterial(item.material)}" placeholder="WF 80g" aria-label="Material">
    </div>
    <div class="col-4 col-sm-5 col-lg-2 mb-1">
      <select class="form-select form-select-sm mixed-binding" aria-label="Binding">
        <option value="Perfect" ${(item.binding || "Perfect") === "Perfect" ? "selected" : ""}>Perfect</option>
        <option value="Staple" ${item.binding === "Staple" ? "selected" : ""}>Staple</option>
      </select>
    </div>
    <div class="col-2 col-sm-3 col-lg-1 mb-1 text-end">
      <button class="btn btn-outline-danger btn-sm removeMixedRow" title="Remove" aria-label="Remove book"><i class="fa fa-trash"></i></button>
    </div>
  `;
  return div;
}

if (document.getElementById("mixedBookContainer")) {
  document.getElementById("mixedBookContainer").appendChild(createMixedRow());
  document.getElementById("mixedStartDate").value = document.getElementById("prodStartDate").value;
}

async function handleMixedImport(input) {
  const file = input.files[0];
  if (!file) return;
  input.value = "";

  const parsed = await FileImporter.parseFile(file);
  if (parsed.errors.length > 0 && parsed.rows.length === 0) {
    Swal.fire("Import Error", parsed.errors.join("<br>"), "error");
    return;
  }

  const threshold = getVal("mixedThreshold", 200);
  const { valid, errors, warnings } = FileImporter.validateMixed(parsed.rows, threshold);
  showImportPreview(valid, errors, warnings, "mixed");
}

function executeMixedImport(data) {
  const container = document.getElementById("mixedBookContainer");
  container.innerHTML = "";
  data.forEach((item) => container.appendChild(createMixedRow(item)));
  Swal.fire("Success", `${data.length} book(s) loaded into Mixed Calculator`, "success");
  runMixedCalc(false);
}

$("#addMixedRow").on("click", function () {
  document.getElementById("mixedBookContainer").appendChild(createMixedRow());
});

$("#mixedBookContainer").on("click", ".removeMixedRow", function () {
  const rows = document.querySelectorAll("#mixedBookContainer .book-row");
  if (rows.length > 1) {
    $(this).closest(".book-row").remove();
    runMixedCalc(false);
  } else {
    Swal.fire("Info", "At least one book row is required", "info");
  }
});

$("#mixedBookContainer").on("change", ".mixed-machine", function () {
  const isOffset = $(this).val() === "Offset";
  $(this).closest(".book-row").find(".mixed-paper").prop("disabled", isOffset);
});

$("#mixedAutoAssign").on("click", function () {
  const threshold = getVal("mixedThreshold", 200);
  let offCount = 0, digCount = 0;
  document.querySelectorAll("#mixedBookContainer .book-row").forEach((row) => {
    const qty = parseInt(row.querySelector(".mixed-qty").value) || 0;
    if (qty <= 0) return;
    const machine = qty >= threshold ? "Offset" : "Digital";
    row.querySelector(".mixed-machine").value = machine;
    row.querySelector(".mixed-paper").disabled = machine === "Offset";
    if (machine === "Offset") offCount++; else digCount++;
  });
  runMixedCalc(false);
  if (offCount + digCount > 0) {
    Swal.fire("Auto-Assigned", `${offCount} Offset (Qty ≥ ${fmtInt(threshold)}) · ${digCount} Digital (Qty < ${fmtInt(threshold)})`, "success");
  }
});

function mixedPricingVisible() {
  return $("#mixedShowPricing").length ? $("#mixedShowPricing").is(":checked") : true;
}

function runMixedCalc(saveHistory = false) {
  const extraInput = document.getElementById("mixedExtraDays");
  const extraDays = extraInput.value === "" ? 0 : Number(extraInput.value);
  if (!Number.isFinite(extraDays) || extraDays < 0 || !Number.isInteger(extraDays * 2)) {
    extraInput.setCustomValidity("Use half-day steps: 0, 0.5, 1, 1.5, 2...");
    extraInput.reportValidity();
    $("#mixedResultArea, #mixedPrint, #mixedExportExcel").hide();
    window._mixedData = null;
    return;
  }
  extraInput.setCustomValidity("");

  const formsPerDay = getVal("mixedFormsPerDay", 10);
  const waste = getVal("mixedWaste", 5) / 100;
  const wfPackCap = getVal("mixedWfPack", 500);
  const mtPackCap = getVal("mixedMtPack", 250);
  const glPackCap = getVal("mixedGlPack", 100);
  const coverPackCap = getVal("mixedCoverPack", 100);
  const digitalCap = getVal("mixedDigitalCap", 50000);
  const scheduleMode = document.getElementById("mixedScheduleMode").value || "parallel";
  const startDate = document.getElementById("mixedStartDate").value || new Date().toISOString().split("T")[0];
  const holidays = (document.getElementById("mixedHolidays").value || "").split(/[,\s]+/).filter(Boolean);
  const workSunday = Boolean(document.getElementById("mixedWorkSunday")?.checked);

  const inkCap = getVal("prodInkCap", 33000);
  const aluCap = getVal("prodAluCap", 15000);
  const powderCap = getVal("prodPowderCap", 22000);
  const blanketLife = getVal("prodBlanketLife", 500000);
  const glueCap = getVal("prodGlueCap", 10000);
  const laminateCap = getVal("prodLamCap", 4000);
  const stapleCap = getVal("prodStapleCap", 10000);

  const rows = document.querySelectorAll("#mixedBookContainer .book-row");
  const offsetBooks = [], digitalBooks = [];
  const enteredGroups = [], errorMessages = [], notices = [];
  let hasError = false;

  // Offset accumulators
  let offQty = 0, offForms = 0, offA2 = 0, offPlates = 0, offPerfectQty = 0, offStapleQty = 0;
  const offMatSheets = { WF: 0, MT: 0, GL: 0 };

  // Digital accumulators
  let digQty = 0, digSheets = 0, digCost = 0;

  rows.forEach((row, index) => {
    row.classList.remove("error-row");
    const group = sanitize(row.querySelector(".mixed-group")?.value || "");
    if (group) enteredGroups.push(group);
    const title = sanitize(row.querySelector(".mixed-title").value) || `Book ${index + 1}`;
    const originalPages = parseInt(row.querySelector(".mixed-pages").value) || 0;
    const qty = parseInt(row.querySelector(".mixed-qty").value) || 0;
    const machine = row.querySelector(".mixed-machine").value || "Offset";
    const paper = row.querySelector(".mixed-paper").value || "A4";
    const material = normalizeMaterial(row.querySelector(".mixed-material").value);
    const baseMat = getBaseMaterial(material);
    const binding = row.querySelector(".mixed-binding").value || "Perfect";

    if (originalPages === 0 && qty === 0) return;
    if (originalPages === 0 || qty === 0) {
      errorMessages.push(`[${title}]: Both pages and quantity are required`);
      row.classList.add("error-row");
      hasError = true;
      return;
    }

    if (machine === "Offset") {
      if (originalPages < 4) {
        errorMessages.push(`[${title}]: Offset pages must be at least 4`);
        row.classList.add("error-row");
        hasError = true;
        return;
      }
      let pages = originalPages;
      if (binding === "Perfect" && pages % 8 !== 0) {
        pages = Math.ceil(pages / 8) * 8;
        notices.push(`[Offset · ${title}]: ${originalPages}pg → ${pages}pg (+${pages - originalPages} blank for Perfect Binding)`);
      } else if (binding === "Staple" && pages % 4 !== 0) {
        pages = Math.ceil(pages / 4) * 4;
        notices.push(`[Offset · ${title}]: ${originalPages}pg → ${pages}pg (+${pages - originalPages} blank for Staple Binding)`);
      }
      const forms = Math.ceil(pages / 8);
      const insideA2 = Math.ceil(((forms / 2) * qty) * (1 + waste));
      const plateCount = forms * 8;
      const daysForBook = roundUpHalfDay(forms / formsPerDay);

      offQty += qty;
      offForms += forms;
      offA2 += insideA2;
      offPlates += plateCount;
      offMatSheets[baseMat] = (offMatSheets[baseMat] || 0) + insideA2;
      if (binding === "Perfect") offPerfectQty += qty; else offStapleQty += qty;

      offsetBooks.push({
        machine: "Offset", group, title,
        pages: fmtInt(pages), originalPages, finalPages: pages, addedPages: pages - originalPages,
        qty: fmtInt(qty), material, binding,
        forms: fmtInt(forms), a2: fmtInt(insideA2), plates: fmtInt(plateCount), days: fmtInt(daysForBook),
        rawQty: qty, rawForms: forms, rawA2: insideA2, rawPlates: plateCount, rawDays: daysForBook
      });
    } else {
      const sheetsPerBook = Math.ceil(originalPages / 2);
      const totalSheetsBook = sheetsPerBook * qty;
      const tonerSheets = paper === "A4" ? sheetsPerBook + 4 : sheetsPerBook * 2 + 4;
      const tonerCost = tonerSheets * COST.TONER_PER_SHEET;
      const insideCost = paper === "A4" ? sheetsPerBook * COST.INSIDE_A4 : sheetsPerBook * COST.INSIDE_A3;
      const pricePerBook = tonerCost + insideCost + COST.COVER + COST.LAMINATE +
        (binding === "Perfect" ? COST.BINDING : COST.STAPLE);
      const daysForBook = roundUpHalfDay(totalSheetsBook / digitalCap);

      digQty += qty;
      digSheets += totalSheetsBook;
      digCost += pricePerBook * qty;

      digitalBooks.push({
        machine: "Digital", group, title,
        pages: originalPages, qty, paper, material, rawMaterial: material,
        binding, sheets: totalSheetsBook, pricePerBook, days: daysForBook
      });
    }
  });

  updateGroupDatalist("mixedGroupList", enteredGroups);

  if (hasError) {
    Swal.fire("Validation Errors", errorMessages.join("<br>"), "error");
    window._mixedData = null;
    $("#mixedResultArea, #mixedPrint, #mixedExportExcel").hide();
    return;
  }

  $("#mixedPageAdjustments").html(notices.length
    ? `<strong>Blank pages added for Offset binding:</strong><br>${notices.join("<br>")}`
    : "").toggle(notices.length > 0);

  if (!offsetBooks.length && !digitalBooks.length) {
    window._mixedData = null;
    $("#mixedResultArea, #mixedPrint, #mixedExportExcel").hide();
    return;
  }

  // Offset packs & consumables
  const wfPacks = Math.ceil((offMatSheets.WF || 0) / wfPackCap);
  const mtPacks = Math.ceil((offMatSheets.MT || 0) / mtPackCap);
  const glPacks = Math.ceil((offMatSheets.GL || 0) / glPackCap);
  const offInsidePacks = wfPacks + mtPacks + glPacks;
  const offCoverA3 = Math.ceil(offQty * (1 + waste));
  const offCoverPacks = offQty > 0 ? Math.ceil(Math.ceil(offCoverA3 / 4) / coverPackCap) : 0;
  const consumables = {
    ink: Math.ceil(offA2 / inkCap),
    alu: Math.ceil(offA2 / aluCap),
    powder: Math.ceil(offA2 / powderCap),
    blanket: Math.ceil(offA2 / blanketLife),
    glue: Math.ceil(offPerfectQty / glueCap),
    lam: Math.ceil(offQty / laminateCap),
    staple: Math.ceil(offStapleQty / stapleCap)
  };

  // Digital packs
  const digGroups = digitalBooks.length ? digitalPaperGroups(digitalBooks) : [];
  const digInsidePacks = digGroups.filter((g) => g.label !== "Cover").reduce((s, g) => s + g.packs, 0);
  const digCoverPacks = digQty > 0 ? Math.ceil(digQty / COST.COVER_PACK) : 0;

  // Schedules
  const offsetDays = offsetBooks.length ? roundUpHalfDay(offForms / formsPerDay) : 0;
  const digitalDays = digitalBooks.length ? roundUpHalfDay(digSheets / digitalCap) : 0;
  const baseDays = scheduleMode === "parallel" ? Math.max(offsetDays, digitalDays) : (offsetDays + digitalDays);
  const overallDays = baseDays + extraDays;
  const offsetSchedule = calcFinishDate(offsetDays, startDate, holidays, workSunday);
  const digitalSchedule = calcFinishDate(digitalDays, startDate, holidays, workSunday);
  const overallSchedule = calcFinishDate(overallDays, startDate, holidays, workSunday);

  // Combined KPI Summary Cards
  const totalBooks = offsetBooks.length + digitalBooks.length;
  const totalQty = offQty + digQty;
  const summaryCards = [
    { title: `Books (${offsetBooks.length} Off · ${digitalBooks.length} Dig)`, value: fmtInt(totalBooks), bg: "#f0f0f0", color: "#475569" },
    { title: "Total Qty", value: fmtInt(totalQty), bg: "#eaf6ff", color: "#2980b9" },
    { title: "Offset Days", value: offsetBooks.length ? `${offsetDays}d` : "—", bg: "#f5eef8", color: "#7c3aed" },
    { title: "Digital Days", value: digitalBooks.length ? `${digitalDays}d` : "—", bg: "#e8fdf5", color: "#059669" },
    { title: `Overall (${scheduleMode === "parallel" ? "Parallel" : "Seq"})`, value: `${overallDays}d`, bg: "#fef9e7", color: "#d97706" },
    { title: "Finish Date", value: overallSchedule.finishDate, bg: "#e8f4f8", color: "#0d9488" },
    ...(mixedPricingVisible() && digitalBooks.length ? [{ title: "Digital Cost", value: fmtPrice(digCost), bg: "#fdedec", color: "#e11d48" }] : [])
  ];
  $("#mixedSummaryCards").html(summaryCards.map((c) => `
    <div class="col-6 col-md-4 col-lg"><div class="summary-box" style="background:${c.bg}; border:2px solid ${c.color};">
      <div class="tiny-label text-uppercase">${c.title}</div>
      <h5 class="mb-0 fw-bold" style="color:${c.color};font-size:${c.title === "Finish Date" ? "1.05rem" : "1.25rem"};">${c.value}</h5>
    </div></div>
  `).join(""));

  // Render Offset Section
  if (offsetBooks.length) {
    $("#mixedOffsetHeaderBadges").html(`
      <span class="badge bg-primary">${fmtInt(formsPerDay)} Child/Day</span>
      <span class="badge bg-secondary">${offsetDays} Work Days</span>
      <span class="badge bg-success">${startDate} → ${offsetSchedule.finishDate}</span>
    `);
    $("#mixedOffsetBadges").html(`
      <span class="badge bg-primary px-2 py-1">WF: ${fmtInt(offMatSheets.WF)} sh (${fmtInt(wfPacks)} pk @${wfPackCap})</span>
      <span class="badge bg-secondary px-2 py-1">MT: ${fmtInt(offMatSheets.MT)} sh (${fmtInt(mtPacks)} pk @${mtPackCap})</span>
      <span class="badge bg-dark px-2 py-1">GL: ${fmtInt(offMatSheets.GL)} sh (${fmtInt(glPacks)} pk @${glPackCap})</span>
      <span class="badge bg-danger px-2 py-1">Cover: ${fmtInt(offCoverA3)} A3 (${fmtInt(offCoverPacks)} pk @${coverPackCap})</span>
      <span class="badge bg-info text-dark px-2 py-1">CTP Plates: ${fmtInt(offPlates)}</span>
    `);
    let offHtml = "";
    groupBooksByFaculty(offsetBooks).forEach((section) => {
      if (section.label) {
        const sQty = section.books.reduce((s, b) => s + b.rawQty, 0);
        const sForms = section.books.reduce((s, b) => s + b.rawForms, 0);
        const sDays = roundUpHalfDay(sForms / formsPerDay);
        offHtml += renderFacultySectionRow(section.label, 9, section.books.length, sQty, sDays);
      }
      section.books.forEach((b, i) => {
        offHtml += `<tr>
          <td>${i + 1}</td>
          <td class="text-start"><strong>${b.title}</strong></td>
          <td>${b.pages}${b.addedPages ? `<div class="blank-pg-note">+${b.addedPages} blank</div>` : ""}</td>
          <td style="color:#2563eb;font-weight:700">${b.qty}</td>
          <td><span class="badge mat-pill">${b.material}</span></td>
          <td><span class="badge ${b.binding === "Perfect" ? "bg-primary" : "bg-info"}">${b.binding}</span></td>
          <td style="color:#7e22ce;font-weight:700">${b.forms}</td>
          <td style="color:#dc2626">${b.plates}</td>
          <td style="background:#eff6ff;color:#1d4ed8;font-weight:700">${b.days}</td>
        </tr>`;
      });
    });
    $("#mixedOffsetBody").html(offHtml);
    $("#mixedOffsetFoot").html(`<tr class="total-row">
      <td colspan="2" class="text-end">OFFSET TOTAL</td><td>—</td><td>${fmtInt(offQty)}</td><td>—</td><td>—</td>
      <td>${fmtInt(offForms)}</td><td>${fmtInt(offPlates)}</td>
      <td class="total-days-offset">${offsetDays}</td>
    </tr>`);
    $("#mixedConsumablesBody").html(`<tr>
      <td>${fmtInt(consumables.ink)}</td><td>${fmtInt(consumables.alu)}</td><td>${fmtInt(consumables.powder)}</td>
      <td>${fmtInt(consumables.blanket)}</td><td>${fmtInt(consumables.glue)}</td><td>${fmtInt(consumables.lam)}</td>
      <td>${fmtInt(consumables.staple)}</td>
    </tr>`);
    $("#mixedOffsetSection").show();
  } else {
    $("#mixedOffsetSection").hide();
  }

  // Render Digital Section
  const showPrice = mixedPricingVisible();
  $(".mixed-pricing-column").toggle(showPrice);
  if (digitalBooks.length) {
    $("#mixedDigitalHeaderBadges").html(`
      <span class="badge bg-success">${fmtInt(digitalCap)} Sheets/Day</span>
      <span class="badge bg-secondary">${digitalDays} Work Days</span>
      <span class="badge bg-success">${startDate} → ${digitalSchedule.finishDate}</span>
    `);
    $("#mixedDigitalBadges").html(digitalPaperBadges(digitalBooks));
    const digColCount = showPrice ? 10 : 9;
    let digHtml = "";
    groupBooksByFaculty(digitalBooks).forEach((section) => {
      if (section.label) {
        const sQty = section.books.reduce((s, b) => s + b.qty, 0);
        const sSheets = section.books.reduce((s, b) => s + b.sheets, 0);
        const sDays = roundUpHalfDay(sSheets / digitalCap);
        digHtml += renderFacultySectionRow(section.label, digColCount, section.books.length, sQty, sDays);
      }
      section.books.forEach((b, i) => {
        digHtml += `<tr>
          <td>${i + 1}</td>
          <td class="text-start"><strong>${sanitize(b.title)}</strong></td>
          <td>${fmtInt(b.pages)}</td>
          <td style="color:#2563eb;font-weight:700">${fmtInt(b.qty)}</td>
          <td><span class="badge mat-pill">${b.paper}</span></td>
          <td><span class="badge mat-pill">${b.rawMaterial}</span></td>
          <td><span class="badge ${b.binding === "Perfect" ? "bg-primary" : "bg-info"}">${b.binding}</span></td>
          <td style="color:#16a34a;font-weight:700">${fmtInt(b.sheets)}</td>
          ${showPrice ? `<td>${fmtPrice(b.pricePerBook)}</td>` : ""}
          <td style="background:#f0fdf4;color:#15803d;font-weight:700">${b.days}</td>
        </tr>`;
      });
    });
    $("#mixedDigitalBody").html(digHtml);
    $("#mixedDigitalFoot").html(`<tr class="total-row">
      <td colspan="3" class="text-end">DIGITAL TOTAL</td><td>${fmtInt(digQty)}</td><td>—</td><td>—</td><td>—</td>
      <td>${fmtInt(digSheets)}</td>${showPrice ? `<td>${fmtPrice(digCost)}</td>` : ""}<td class="total-days-digital">${digitalDays}</td>
    </tr>`);
    $("#mixedDigitalSection").show();
  } else {
    $("#mixedDigitalSection").hide();
  }

  window._mixedData = {
    offsetBooks, digitalBooks,
    totalBooks, totalQty,
    offQty, offForms, offA2, offPlates, offInsidePacks, offCoverPacks, offCoverA3,
    offMatSheets, wfPacks, mtPacks, glPacks, wfPackCap, mtPackCap, glPackCap, coverPackCap,
    consumables, formsPerDay,
    digQty, digSheets, digCost, digInsidePacks, digCoverPacks, digGroups, digitalCap,
    offsetDays, digitalDays, overallDays, extraDays, scheduleMode, startDate, holidays, workSunday,
    offsetFinish: offsetSchedule.finishDate,
    digitalFinish: digitalSchedule.finishDate,
    overallFinish: overallSchedule.finishDate
  };

  $("#mixedResultArea, #mixedPrint, #mixedExportExcel").show();
  if (saveHistory) saveMixedHistory(window._mixedData);
}

const mixedSettingIds = ["mixedThreshold", "mixedFormsPerDay", "mixedWaste", "mixedWfPack", "mixedMtPack", "mixedGlPack", "mixedCoverPack", "mixedDigitalCap", "mixedStartDate", "mixedExtraDays", "mixedScheduleMode", "mixedHolidays"];

function saveMixedHistory(data) {
  const books = [
    ...data.offsetBooks.map((b) => ({ group: b.group || "", title: b.title, pages: b.originalPages, qty: b.rawQty, machine: "Offset", paper: "A4", material: b.material, binding: b.binding })),
    ...data.digitalBooks.map((b) => ({ group: b.group || "", title: b.title, pages: b.pages, qty: b.qty, machine: "Digital", paper: b.paper, material: b.rawMaterial, binding: b.binding }))
  ];
  const entry = {
    timestamp: new Date().toLocaleString("en-US"),
    settings: {
      ...Object.fromEntries(mixedSettingIds.map((id) => [id, document.getElementById(id).value])),
      mixedWorkSunday: Boolean(document.getElementById("mixedWorkSunday")?.checked)
    },
    books
  };
  const sig = JSON.stringify({ settings: entry.settings, books: entry.books });
  if (mixedHistory[0]?.signature === sig) return;
  entry.signature = sig;
  mixedHistory.unshift(entry);
  if (mixedHistory.length > 50) mixedHistory.pop();
  try { localStorage.setItem("mixedHistory", JSON.stringify(mixedHistory)); } catch (e) { console.warn("Could not save Mixed history", e); }
  updateMixedHistoryUI();
}

function updateMixedHistoryUI() {
  const html = mixedHistory.map((h, i) => {
    const off = h.books.filter((b) => b.machine === "Offset").length;
    const dig = h.books.filter((b) => b.machine === "Digital").length;
    const qty = h.books.reduce((s, b) => s + (Number(b.qty) || 0), 0);
    return `<div class="history-card p-2 mb-1 rounded border small" data-index="${i}" role="button"><b>${sanitize(h.timestamp)}</b> | ${off} Offset · ${dig} Digital | Qty ${fmtInt(qty)}</div>`;
  }).join("") || '<div class="text-muted small p-2">No saved Mixed jobs yet. Calculate a job to save it here.</div>';
  $("#mixedHistoryCards").html(html);
}

$("#toggleMixedHistory").on("click", () => $("#mixedHistoryArea").toggle());
$("#clearMixedHistory").on("click", function () {
  mixedHistory = [];
  localStorage.removeItem("mixedHistory");
  updateMixedHistoryUI();
});
$("#mixedHistoryCards").on("click", ".history-card", function () {
  const entry = mixedHistory[$(this).data("index")];
  if (!entry) return;
  mixedSettingIds.forEach((id) => { if (entry.settings?.[id] !== undefined) $(`#${id}`).val(entry.settings[id]); });
  if (document.getElementById("mixedWorkSunday")) document.getElementById("mixedWorkSunday").checked = Boolean(entry.settings?.mixedWorkSunday);
  const container = document.getElementById("mixedBookContainer");
  container.innerHTML = "";
  (entry.books || []).forEach((b) => container.appendChild(createMixedRow(b)));
  if (!container.children.length) container.appendChild(createMixedRow());
  $("#mixedHistoryArea").hide();
  runMixedCalc(false);
});
updateMixedHistoryUI();

$("#mixedCalculate").on("click", () => runMixedCalc(true));
$("#mixedShowPricing, #mixedWorkSunday, #mixedScheduleMode").on("change", () => { if (window._mixedData) runMixedCalc(false); });

// --- Mixed Export Excel (Multi-sheet: Summary + Offset Production + Digital Production) ---
$("#mixedExportExcel").on("click", function () {
  const d = window._mixedData;
  if (!d) { Swal.fire("Info", "Please calculate first.", "info"); return; }

  const wb = XLSX.utils.book_new();
  const summaryRows = [
    ["Mixed Production Job Calculation (Digital + Offset)"],
    ["Generated:", new Date().toLocaleString("en-US")],
    [],
    ["SUMMARY"],
    ["Total Books", d.totalBooks],
    ["Offset Books", d.offsetBooks.length],
    ["Digital Books", d.digitalBooks.length],
    ["Total Qty", d.totalQty],
    ["Schedule Mode", d.scheduleMode === "parallel" ? "Parallel (Run Together)" : "Sequential"],
    ["Start Date", d.startDate],
    ["Offset Work Days", d.offsetDays],
    ["Digital Work Days", d.digitalDays],
    ["Extra Days", d.extraDays],
    ["Overall Work Days", d.overallDays],
    ["Overall Finish Date", d.overallFinish]
  ];
  if (mixedPricingVisible() && d.digitalBooks.length) {
    summaryRows.push(["Digital Est. Cost", Number(d.digCost.toFixed(2))]);
  }
  const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
  wsSummary["!cols"] = [{ wch: 24 }, { wch: 24 }];
  XLSX.utils.book_append_sheet(wb, wsSummary, "Summary");

  if (d.offsetBooks.length) {
    const rows = [
      ["OFFSET PRODUCTION"],
      ["Speed", `${d.formsPerDay} Child/Day`, "Work Days", d.offsetDays, "Finish", d.offsetFinish],
      [],
      ["#", "Title", "Pages", "Qty", "Material", "Binding", "Child", "A2 Sheets", "Plates", "Days", "Original Pages", "Blank Pages Added"]
    ];
    const merges = [];
    groupBooksByFaculty(d.offsetBooks).forEach((sec) => {
      if (sec.label) {
        const r = rows.length;
        const sForms = sec.books.reduce((s, b) => s + (b.rawForms || 0), 0);
        const sDays = roundUpHalfDay(sForms / d.formsPerDay);
        rows.push([`${sec.label}  (${sec.books.length} books · ${sDays} Days)`]);
        merges.push({ s: { r, c: 0 }, e: { r, c: 11 } });
      }
      sec.books.forEach((b, i) => rows.push([i + 1, b.title, b.pages, b.qty, b.material, b.binding, b.forms, b.a2, b.plates, b.days, b.originalPages, b.addedPages]));
    });
    rows.push(["", "OFFSET TOTAL", "", d.offQty, "", "", d.offForms, d.offA2, d.offPlates, d.offsetDays]);
    rows.push([], ["CONSUMABLES"], ["Ink", "Alu", "Powder", "Blanket", "Glue", "Laminate", "Staples"],
      [d.consumables.ink, d.consumables.alu, d.consumables.powder, d.consumables.blanket, d.consumables.glue, d.consumables.lam, d.consumables.staple]);
    const wsOff = XLSX.utils.aoa_to_sheet(rows);
    if (merges.length) wsOff["!merges"] = merges;
    wsOff["!cols"] = [{ wch: 5 }, { wch: 28 }, { wch: 10 }, { wch: 10 }, { wch: 8 }, { wch: 10 }, { wch: 8 }, { wch: 12 }, { wch: 8 }, { wch: 6 }];
    XLSX.utils.book_append_sheet(wb, wsOff, "Offset Production");
  }

  if (d.digitalBooks.length) {
    const showPrice = mixedPricingVisible();
    const colCount = showPrice ? 10 : 9;
    const rows = [
      ["DIGITAL PRODUCTION"],
      ["Speed", `${fmtInt(d.digitalCap)} Sheets/Day`, "Work Days", d.digitalDays, "Finish", d.digitalFinish],
      [],
      showPrice
        ? ["#", "Title", "Pages", "Qty", "Paper", "Material", "Binding", "Sheets", "Price/Book", "Days"]
        : ["#", "Title", "Pages", "Qty", "Paper", "Material", "Binding", "Sheets", "Days"]
    ];
    const merges = [];
    groupBooksByFaculty(d.digitalBooks).forEach((sec) => {
      if (sec.label) {
        const r = rows.length;
        const sSheets = sec.books.reduce((s, b) => s + b.sheets, 0);
        const sDays = roundUpHalfDay(sSheets / d.digitalCap);
        rows.push([`${sec.label}  (${sec.books.length} books · ${sDays} Days)`]);
        merges.push({ s: { r, c: 0 }, e: { r, c: colCount - 1 } });
      }
      sec.books.forEach((b, i) => rows.push(showPrice
        ? [i + 1, b.title, b.pages, b.qty, b.paper, b.rawMaterial, b.binding, b.sheets, Number(b.pricePerBook.toFixed(2)), b.days]
        : [i + 1, b.title, b.pages, b.qty, b.paper, b.rawMaterial, b.binding, b.sheets, b.days]));
    });
    rows.push(showPrice
      ? ["", "DIGITAL TOTAL", "", d.digQty, "", "", "", d.digSheets, Number(d.digCost.toFixed(2)), d.digitalDays]
      : ["", "DIGITAL TOTAL", "", d.digQty, "", "", "", d.digSheets, d.digitalDays]);
    const wsDig = XLSX.utils.aoa_to_sheet(rows);
    if (merges.length) wsDig["!merges"] = merges;
    wsDig["!cols"] = [{ wch: 5 }, { wch: 28 }, { wch: 8 }, { wch: 10 }, { wch: 7 }, { wch: 8 }, { wch: 10 }, { wch: 10 }, { wch: 11 }, { wch: 8 }];
    XLSX.utils.book_append_sheet(wb, wsDig, "Digital Production");
  }

  XLSX.writeFile(wb, "mixed_production_" + new Date().toISOString().split("T")[0] + ".xlsx");
});

// --- Mixed Print Preview (Unified or Offset-Only or Digital-Only) ---
function buildMixedPrintPreview() {
  const d = window._mixedData;
  if (!d) return;

  const scale = $("#printScaleSelect").val() || "compact";
  const showHeader = $("#optHeader").is(":checked");
  const showSummary = $("#optSummary").is(":checked");
  const showMaterials = $("#optMaterials").is(":checked");
  const showBreakdown = $("#optBreakdown").is(":checked");
  const showConsumables = $("#optConsumables").is(":checked");
  const showSignatures = $("#optSignatures").is(":checked");
  const showPrice = mixedPricingVisible();

  const allBooks = [...d.offsetBooks, ...d.digitalBooks];
  const selectedIndices = [];
  $(".print-book-opt:checked").each(function () { selectedIndices.push(parseInt($(this).val(), 10)); });
  const selected = allBooks.filter((_, i) => selectedIndices.includes(i));
  const selOffset = selected.filter((b) => b.machine === "Offset");
  const selDigital = selected.filter((b) => b.machine === "Digital");

  const offQty = selOffset.reduce((s, b) => s + b.rawQty, 0);
  const offForms = selOffset.reduce((s, b) => s + b.rawForms, 0);
  const offA2 = selOffset.reduce((s, b) => s + b.rawA2, 0);
  const offPlates = selOffset.reduce((s, b) => s + b.rawPlates, 0);
  const offDays = selOffset.length ? roundUpHalfDay(offForms / d.formsPerDay) : 0;

  const digQty = selDigital.reduce((s, b) => s + b.qty, 0);
  const digSheets = selDigital.reduce((s, b) => s + b.sheets, 0);
  const digCost = selDigital.reduce((s, b) => s + b.pricePerBook * b.qty, 0);
  const digDays = selDigital.length ? roundUpHalfDay(digSheets / d.digitalCap) : 0;

  const baseDays = d.scheduleMode === "parallel" ? Math.max(offDays, digDays) : (offDays + digDays);
  const overallDays = selected.length ? baseDays + d.extraDays : 0;
  const finish = calcFinishDate(overallDays, d.startDate, d.holidays, Boolean(d.workSunday)).finishDate;
  const ticketTitle = selOffset.length && selDigital.length
    ? "Mixed Production Job Ticket (Offset + Digital)"
    : selOffset.length ? "Offset Production Job Ticket" : "Digital Production Job Ticket";

  let html = `<div class="print-container print-scale-${scale === "fit1" ? "compact" : scale}">`;

  if (showHeader) {
    html += `
      <div class="print-header mb-3 pb-2 border-bottom">
        <div class="d-flex justify-content-between align-items-center mb-1">
          <div class="text-start">
            <h4 class="fw-bold mb-1 text-dark"><i class="fa-solid fa-layer-group text-primary me-1"></i> ${ticketTitle}</h4>
            <div class="d-flex gap-2 mt-1 flex-wrap">
              <span class="badge bg-dark px-3 py-1">${selected.length} Job${selected.length > 1 ? "s" : ""}</span>
              ${selOffset.length ? `<span class="badge bg-primary px-3 py-1">${selOffset.length} Offset (${fmtInt(offQty)} qty)</span>` : ""}
              ${selDigital.length ? `<span class="badge bg-success px-3 py-1">${selDigital.length} Digital (${fmtInt(digQty)} qty)</span>` : ""}
            </div>
          </div>
          <div class="text-end" style="font-size: 13.5px; color:#475569;">
            <div><b>Start Date:</b> <span class="badge bg-primary px-2 py-1">${d.startDate}</span></div>
            <div class="mt-1"><b>Target Finish:</b> <span class="badge bg-success px-2 py-1">${finish}</span></div>
          </div>
        </div>
        <div class="meta-bar d-flex justify-content-center gap-4 text-muted flex-wrap mt-2 pt-2 border-top" style="font-size: 13px;">
          <span><b>Mode:</b> ${d.scheduleMode === "parallel" ? "Parallel" : "Sequential"}</span>
          ${selOffset.length ? `<span><b>Offset:</b> ${offDays}d (${d.formsPerDay} Child/Day)</span>` : ""}
          ${selDigital.length ? `<span><b>Digital:</b> ${digDays}d (${fmtInt(d.digitalCap)} sh/Day)</span>` : ""}
          <span><b>Overall:</b> ${overallDays} Work Days</span>
          ${d.workSunday ? '<span class="badge bg-warning text-dark">Sunday OT</span>' : ""}
        </div>
      </div>`;
  }

  if (showSummary) {
    const cards = [
      ["BOOKS", fmtInt(selected.length), "#475569"],
      ["TOTAL QTY", fmtInt(offQty + digQty), "#2563eb"],
      ...(selOffset.length ? [["OFFSET CHILD", fmtInt(offForms), "#7e22ce"], ["A2 SHEETS", fmtInt(offA2), "#16a34a"], ["CTP PLATES", fmtInt(offPlates), "#0f766e"]] : []),
      ...(selDigital.length ? [["DIGITAL SH", fmtInt(digSheets), "#059669"]] : []),
      ["WORK DAYS", `${overallDays}d`, "#d97706"]
    ];
    html += `<div class="prod-summary-grid mb-3">${cards.map(([l, v, c]) => `<div class="summary-box" style="background:#f8fafc;border:2px solid ${c}"><div class="tiny-label" style="color:${c}">${l}</div><h5 class="mb-0 fw-bold" style="color:${c}">${v}</h5></div>`).join("")}</div>`;
  }

  if (showMaterials && selOffset.length) {
    html += `<div class="material-badges-row mb-2">
      <span class="badge" style="background:#2563eb !important; color:#fff;">Offset WF: ${fmtInt(d.offMatSheets.WF)} sh (${fmtInt(d.wfPacks)} pk)</span>
      <span class="badge" style="background:#64748b !important; color:#fff;">Offset MT: ${fmtInt(d.offMatSheets.MT)} sh (${fmtInt(d.mtPacks)} pk)</span>
      <span class="badge" style="background:#334155 !important; color:#fff;">Offset GL: ${fmtInt(d.offMatSheets.GL)} sh (${fmtInt(d.glPacks)} pk)</span>
      <span class="badge" style="background:#dc2626 !important; color:#fff;">Offset Cover: ${fmtInt(d.offCoverA3)} A3 (${fmtInt(d.offCoverPacks)} pk)</span>
    </div>`;
  }

  if (showBreakdown && selOffset.length) {
    let offBodies = "";
    groupBooksByFaculty(selOffset).forEach((sec) => {
      offBodies += `<tbody class="faculty-group-tbody">`;
      if (sec.label) {
        const sQty = sec.books.reduce((s, b) => s + b.rawQty, 0);
        const sForms = sec.books.reduce((s, b) => s + b.rawForms, 0);
        const sDays = roundUpHalfDay(sForms / d.formsPerDay);
        offBodies += renderFacultySectionRow(sec.label, 9, sec.books.length, sQty, sDays);
      }
      sec.books.forEach((b, i) => {
        offBodies += `<tr>
          <td>${i + 1}</td><td class="text-start fw-semibold">${b.title}</td>
          <td>${b.pages}${b.addedPages ? `<div class="blank-pg-note">+${b.addedPages} blank</div>` : ""}</td>
          <td style="color:#2563eb;font-weight:700">${b.qty}</td><td><span class="badge mat-pill">${b.material}</span></td>
          <td><span class="badge ${b.binding === "Perfect" ? "bg-primary" : "bg-info"}">${b.binding}</span></td>
          <td style="color:#7e22ce;font-weight:700">${b.forms}</td>
          <td style="color:#dc2626">${b.plates}</td><td style="background:#eff6ff;font-weight:700;color:#2563eb">${b.days}</td>
        </tr>`;
      });
      offBodies += `</tbody>`;
    });
    html += `<div class="card print-flow-card p-3 mb-3 border">
      <div class="d-flex justify-content-between align-items-center mb-2">
        <h6 class="fw-bold mb-0"><i class="fa-solid fa-industry text-primary me-1"></i> Offset Production Breakdown</h6>
        <span class="badge bg-primary">${offDays} Work Days</span>
      </div>
      <div class="table-responsive" style="overflow:visible;"><table class="table table-bordered text-center align-middle mb-0">
        <thead><tr style="background:#f1f5f9"><th>#</th><th class="text-start">Title</th><th>Final Pg</th><th>Qty</th><th>Mat</th><th>Bind</th><th>Child</th><th>Plates</th><th style="background:#2563eb;color:#fff">Days</th></tr></thead>
        ${offBodies}
        <tfoot><tr class="total-row"><td colspan="2" class="text-end">OFFSET TOTAL</td><td>—</td><td>${fmtInt(offQty)}</td><td>—</td><td>—</td><td>${fmtInt(offForms)}</td><td>${fmtInt(offPlates)}</td><td class="total-days-offset">${offDays}</td></tr></tfoot>
      </table></div>
    </div>`;
  }

  if (showConsumables && selOffset.length) {
    html += `<div class="card p-3 mb-3 border">
      <h6 class="fw-bold mb-2"><i class="fa-solid fa-toolbox text-primary me-1"></i> Offset Consumables</h6>
      <table class="table table-bordered text-center align-middle mb-0 consumables-table">
        <thead><tr style="background:#f1f5f9"><th>Ink</th><th>Alu</th><th>Powder</th><th>Blanket</th><th>Glue</th><th>Lam</th><th>Staple</th></tr></thead>
        <tbody><tr><td>${fmtInt(d.consumables.ink)}</td><td>${fmtInt(d.consumables.alu)}</td><td>${fmtInt(d.consumables.powder)}</td><td>${fmtInt(d.consumables.blanket)}</td><td>${fmtInt(d.consumables.glue)}</td><td>${fmtInt(d.consumables.lam)}</td><td>${fmtInt(d.consumables.staple)}</td></tr></tbody>
      </table>
    </div>`;
  }

  if (selDigital.length && (showMaterials || showBreakdown)) {
    const digPageBreakClass = selOffset.length ? "print-page-break-before" : "";
    html += `<div class="${digPageBreakClass}">`;
    if (showMaterials) {
      html += `<div class="material-badges-row mb-3">${digitalPaperBadges(selDigital)}</div>`;
    }
    if (showBreakdown) {
      const digCols = showPrice ? 10 : 9;
      let digBodies = "";
      groupBooksByFaculty(selDigital).forEach((sec) => {
        digBodies += `<tbody class="faculty-group-tbody">`;
        if (sec.label) {
          const sQty = sec.books.reduce((s, b) => s + b.qty, 0);
          const sSheets = sec.books.reduce((s, b) => s + b.sheets, 0);
          const sDays = roundUpHalfDay(sSheets / d.digitalCap);
          digBodies += renderFacultySectionRow(sec.label, digCols, sec.books.length, sQty, sDays);
        }
        sec.books.forEach((b, i) => {
          digBodies += `<tr>
            <td>${i + 1}</td><td class="text-start fw-semibold">${sanitize(b.title)}</td><td>${b.pages}</td><td style="color:#2563eb;font-weight:700">${fmtInt(b.qty)}</td>
            <td><span class="badge mat-pill">${b.paper}</span></td><td><span class="badge mat-pill">${b.rawMaterial}</span></td><td><span class="badge ${b.binding === "Perfect" ? "bg-primary" : "bg-info"}">${b.binding}</span></td>
            <td style="color:#16a34a;font-weight:700">${fmtInt(b.sheets)}</td>${showPrice ? `<td>${fmtPrice(b.pricePerBook)}</td>` : ""}
            <td style="background:#f0fdf4;color:#15803d;font-weight:700">${b.days}</td>
          </tr>`;
        });
        digBodies += `</tbody>`;
      });
      html += `<div class="card print-flow-card p-3 mb-3 border">
        <div class="d-flex justify-content-between align-items-center mb-2">
          <h6 class="fw-bold mb-0"><i class="fa-solid fa-print text-success me-1"></i> Digital Production Breakdown</h6>
          <span class="badge bg-success">${digDays} Work Days</span>
        </div>
        <div class="table-responsive" style="overflow:visible;"><table class="table table-bordered text-center align-middle mb-0">
          <thead><tr style="background:#f0fdf4"><th>#</th><th class="text-start">Title</th><th>Pg</th><th style="color:#2563eb;">Qty</th><th>Paper</th><th>Mat</th><th>Bind</th><th style="color:#16a34a;">Sheets</th>${showPrice ? "<th>Price/Book</th>" : ""}<th style="background:#059669;color:#fff">Days</th></tr></thead>
          ${digBodies}
          <tfoot><tr class="total-row"><td colspan="3" class="text-end">DIGITAL TOTAL</td><td>${fmtInt(digQty)}</td><td>—</td><td>—</td><td>—</td><td>${fmtInt(digSheets)}</td>${showPrice ? `<td>${fmtPrice(digCost)}</td>` : ""}<td class="total-days-digital">${digDays}</td></tr></tfoot>
        </table></div>
      </div>`;
    }
    html += `</div>`;
  }

  if (showSignatures) {
    html += `<div class="print-signature-block"><div class="print-signature-box">Prepared By</div><div class="print-signature-box">Production Mgr</div><div class="print-signature-box">Press Operator</div><div class="print-signature-box">QA / Delivery</div></div>`;
  }

  $("#printArea").html(html + "</div>");
}

